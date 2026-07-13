import os
import html as html_lib
import json
import re
import gradio as gr
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import threading
import urllib.parse
import urllib.request

# 確保 requirements.txt 中有: 
# pdfminer.six, python-docx, beautifulsoup4, deep-translator
from pdfminer.high_level import extract_text
from docx import Document
from bs4 import BeautifulSoup

# --- 翻譯套件引用 (容錯處理) ---
try:
    from deep_translator import GoogleTranslator
    HAS_TRANSLATOR = True
except ImportError:
    HAS_TRANSLATOR = False
    print("Warning: deep-translator not installed. Translation features will be limited.")

# Global lock for file access
data_lock = threading.Lock()

# Config
DATA_FSMM = "fsmm_data.json"
DATA_PROPOSALS = "proposals_data.json"
DATA_QUERIES = "user_queries.json"

# ==========================================
# 核心邏輯區：文字處理與智能分段
# ==========================================

def extract_from_pdf(file_path):
    try:
        text = extract_text(file_path)
        return text
    except Exception as e:
        print(f"Error reading PDF {file_path}: {e}")
        return ""

def extract_from_docx(file_path):
    try:
        doc = Document(file_path)
        return "\n".join([para.text for para in doc.paragraphs])
    except Exception as e:
        print(f"Error reading DOCX {file_path}: {e}")
        return ""

def process_and_segment_text(raw_text):
    """
    針對 PDF/Word 內容進行清洗與智能分段：
    1. 去除多餘頁碼與雜訊
    2. 修復 PDF 斷行 (Un-breaking lines)
    3. 依據 APEC 常見的段落編號 (1., 2., a., i.) 或雙換行進行切分
    """
    if not raw_text: return []

    # 1. 清理基本雜訊
    text = re.sub(r'(?m)^\s*\d+\s*$', '', raw_text) # 去除純數字行(頁碼)
    text = re.sub(r'--- PAGE \d+ ---', '', text)
    
    # 2. 智能合併斷行 (Fix PDF Line Breaks)
    # 邏輯：如果一行結尾不是標點符號 (.!?:;"”’)，通常代表這句還沒講完，應該跟下一行合併
    lines = text.split('\n')
    merged_lines = []
    buffer = ""
    
    for line in lines:
        line = line.strip()
        if not line: 
            # 遇到空行，如果 buffer 有東西就先存起來 (視為一個段落結束)
            if buffer:
                merged_lines.append(buffer)
                buffer = ""
            continue
            
        if not buffer:
            buffer = line
        else:
            # 判斷上一行是否結束了？(檢查結尾字符)
            if buffer.endswith(('.', '!', '?', ':', ';', '"', '”', '’')):
                merged_lines.append(buffer)
                buffer = line
            else:
                # 處理連字號 (Hyphenation)，例如 "co-\noperate" -> "cooperate"
                if buffer.endswith('-'):
                    buffer = buffer[:-1] + line
                else:
                    buffer += " " + line
    
    if buffer: merged_lines.append(buffer)
    
    # 3. 針對 APEC 格式進行結構化切分
    full_text = "\n".join(merged_lines)
    
    # Pattern: 匹配章節標題或編號 (PART, SECTION, 1., (a), I.)
    split_pattern = r'(?m)^((?:PART\s+[A-Z]+|SECTION\s+[A-Z]|[IVX]+\.|(?:\d{1,2}\.)|(?:\([a-z]\)))\s+.*)'
    
    parts = re.split(split_pattern, full_text)
    
    final_segments = []
    if parts[0].strip():
        final_segments.append(parts[0].strip())
        
    for part in parts[1:]:
        s = part.strip()
        if len(s) > 10: # 過濾太短的雜訊
            final_segments.append(s)
            
    # 如果 Regex 切分失敗（段落太少），退回使用雙換行切分
    if len(final_segments) < 3:
        final_segments = [p.strip() for p in full_text.split('\n') if len(p.strip()) > 20]
        
    return final_segments

def parse_fsmm_filename(filename):
    """解析檔名以獲取年份與類型"""
    fn_lower = filename.lower()
    known_docs = {
        "putrajaya vision": (2020, "Leaders' Declaration"),
        "trujillo principles": (2024, "FSMM Principles"),
        "osaka action agenda": (1995, "Action Agenda"),
        "la serena roadmap": (2019, "Roadmap"),
        "food security roadmap towards 2030": (2021, "FSMM Roadmap"),
        "lima roadmap": (2024, "Leaders' Roadmap"),
        "bangkok goals": (2022, "Leaders' Declaration")
    }

    for key, (year, doc_type) in known_docs.items():
        if key in fn_lower:
            return year, doc_type

    match = re.search(r'(\d+)_fsmm_(\w+)', filename)
    if match:
        year_short = match.group(1)
        type_code = match.group(2)
        year = int(year_short) + 2000 if len(year_short) == 2 else int(year_short)
        type_map = {
            'jms': 'Joint Ministerial Statement',
            'stmt': 'Statement',
            'declaration': 'Declaration',
            'roadmap': 'Roadmap'
        }
        type_name = type_map.get(type_code.lower(), type_code.upper())
        return year, type_name
    
    year_match = re.search(r'(20\d{2})|19\d{2}', filename)
    if year_match:
        return int(year_match.group(0)), "Other Document"

    return None, None

def parse_proposal(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            html_content = f.read()
        soup = BeautifulSoup(html_content, 'html.parser')
        data = {'file_id': os.path.basename(file_path).replace('.html', '')}
        rows = soup.find_all('tr')
        for row in rows:
            label_td = row.find('td', class_='ms-formlabel')
            value_td = row.find('td', class_='ms-formbody')
            if label_td and value_td:
                label = label_td.get_text(strip=True).replace(':', '')
                value = value_td.get_text(separator=' ', strip=True)
                value = re.sub(r'\s+', ' ', value)
                data[label] = value
        return data
    except Exception as e:
        print(f"Error parsing proposal {file_path}: {e}")
        return None

# ==========================================
# 資料存取區
# ==========================================

def load_json(filepath):
    with data_lock:
        if not os.path.exists(filepath):
            return []
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            return []

def save_json(filepath, data):
    with data_lock:
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

def log_query(query):
    if not query or not str(query).strip():
        return
    logs = load_json(DATA_QUERIES)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    logs.append({"timestamp": now, "query": str(query).strip()})
    save_json(DATA_QUERIES, logs)

# ==========================================
# 上傳處理區 (應用智能分段)
# ==========================================

def handle_unified_upload(file_objs):
    if not file_objs:
        return "請選擇檔案上傳。"
    
    if not isinstance(file_objs, list):
        file_objs = [file_objs]
        
    results = []
    
    for file_obj in file_objs:
        original_filename = os.path.basename(file_obj.name) if hasattr(file_obj, 'name') else "unknown"
        file_path = file_obj.name if hasattr(file_obj, 'name') else file_obj
        
        # --- 處理提案 (HTML) ---
        if original_filename.startswith('Proposal_') and original_filename.endswith('.html'):
            data = parse_proposal(file_path)
            if not data:
                results.append(f"❌ {original_filename}: 提案解析失敗。")
                continue
            
            proposals = load_json(DATA_PROPOSALS)
            proposals = [p for p in proposals if p.get('file_id') != data.get('file_id')]
            proposals.append(data)
            save_json(DATA_PROPOSALS, proposals)
            results.append(f"✅ {original_filename}: 已加入提案 {data.get('Project Title', original_filename)}")
            
        # --- 處理文件 (PDF/DOCX) ---
        else:
            year, doc_type = parse_fsmm_filename(original_filename)
            if not year:
                results.append(f"⚠️ {original_filename}: 無法辨識年份，已跳過。")
                continue
            
            content = ""
            if original_filename.lower().endswith('.pdf'):
                content = extract_from_pdf(file_path)
            elif original_filename.lower().endswith('.docx'):
                content = extract_from_docx(file_path)
            else:
                results.append(f"❌ {original_filename}: 僅支援 .pdf, .docx, .html")
                continue
            
            if not content:
                results.append(f"❌ {original_filename}: 內容提取失敗。")
                continue
            
            # 使用新的智能分段邏輯
            composed_paras = process_and_segment_text(content)

            new_entries = []
            for idx, para in enumerate(composed_paras):
                if len(para) < 20: continue 
                new_entries.append({
                    'year': year, 
                    'type': doc_type, 
                    'content': para, 
                    'paragraph_index': idx + 1, 
                    'filename': original_filename
                })
            
            fsmm_data = load_json(DATA_FSMM)
            fsmm_data = [item for item in fsmm_data if item['filename'] != original_filename]
            fsmm_data.extend(new_entries)
            save_json(DATA_FSMM, fsmm_data)
            results.append(f"✅ {original_filename} ({year}): 智能切分出 {len(new_entries)} 個段落。")
                
    return "\n".join(results)

# ==========================================
# PDB 線上同步 (pdb.apec.org SharePoint REST API)
# ==========================================

PDB_BASE = "https://pdb.apec.org/_api/web/lists/getbytitle('{}')/items"

def _pdb_fetch_all(list_title, select_fields):
    """分頁抓取整個 SharePoint 清單 (匿名 REST API)"""
    url = PDB_BASE.format(urllib.parse.quote(list_title)) + f"?$select={select_fields}&$top=500"
    items = []
    while url:
        req = urllib.request.Request(url, headers={"Accept": "application/json;odata=nometadata"})
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        items.extend(data.get("value", []))
        url = data.get("odata.nextLink")
    return items

def _strip_html(s):
    if not s: return ""
    return re.sub(r'\s+', ' ', BeautifulSoup(s, 'html.parser').get_text(separator=' ')).strip()

def sync_from_pdb():
    """從 pdb.apec.org 直接同步全部提案，轉成與 HTML 上傳相同的欄位格式"""
    try:
        econ_map = {e['Id']: e['Title'] for e in _pdb_fetch_all('Economies', 'Id,Title')}
        fields = ('Id,Title,ProjectNumber,ProjectYear,ProjectSession,ProjectStatus,'
                  'ProposalStatus,FundAccount,SubFund,ProposingEconomiesId,'
                  'CoSponsoringEconomiesId,ProjectSummary')
        raw = _pdb_fetch_all('Proposals', fields)
    except Exception as e:
        return f"❌ 同步失敗：{e}"

    def econ_names(ids):
        return "; ".join(econ_map.get(i, f"#{i}") for i in (ids or []))

    synced = []
    for it in raw:
        synced.append({
            'file_id': f"PDB_{it['Id']}",
            'Project No.': it.get('ProjectNumber') or '',
            'Project Title': it.get('Title') or '',
            'Project Year': str(it.get('ProjectYear') or '').strip(),
            'Project Session': it.get('ProjectSession') or '',
            'Project Status': it.get('ProjectStatus') or '',
            'Proposal Status': it.get('ProposalStatus') or '',
            'Fund Account': it.get('FundAccount') or '',
            'Sub-fund': it.get('SubFund') or '',
            'Proposing Economy(ies)': econ_names(it.get('ProposingEconomiesId')),
            'Co-sponsoring Economies': econ_names(it.get('CoSponsoringEconomiesId')),
            'Project Summary': _strip_html(it.get('ProjectSummary')),
        })

    # 保留手動上傳的提案 (非 PDB_ 開頭)，PDB 來源整批替換
    manual = [p for p in load_json(DATA_PROPOSALS) if not str(p.get('file_id', '')).startswith('PDB_')]
    save_json(DATA_PROPOSALS, manual + synced)
    return f"✅ 已從 pdb.apec.org 同步 {len(synced)} 筆提案 (另保留手動上傳 {len(manual)} 筆)。"

# ==========================================
# 搜尋與工具邏輯 (多關鍵字支援)
# ==========================================

def perform_translation(text, target_lang='zh-TW'):
    if not text: return "", ""
    encoded_text = urllib.parse.quote(text)
    google_trans_url = f"https://translate.google.com/?sl=auto&tl={target_lang}&text={encoded_text}&op=translate"
    
    trans_result = ""
    if HAS_TRANSLATOR:
        try:
            if len(text) > 4500:
                 trans_result = "⚠️ 文本過長，請使用下方按鈕前往 Google 翻譯。"
            else:
                translator = GoogleTranslator(source='auto', target=target_lang)
                trans_result = translator.translate(text)
        except Exception as e:
            trans_result = f"⚠️ 翻譯服務暫時不可用 ({str(e)})。請使用下方按鈕。"
    else:
        trans_result = "⚠️ 伺服器未安裝 deep-translator 套件。請使用下方按鈕。"
    return trans_result, google_trans_url

def translate_ui_action(text):
    t_text, t_url = perform_translation(text)
    btn_html = f"""<div style="margin-top: 10px;"><a href="{t_url}" target="_blank" style="background-color: #4285F4; color: white; padding: 8px 16px; text-decoration: none; border-radius: 4px; font-weight: bold; display: inline-block;">🌍 在 Google 翻譯中開啟</a></div>"""
    return t_text, btn_html

def highlight_keywords(text, keywords):
    """將文字中的關鍵字標上黃色底色 (忽略大小寫)；同時 escape HTML 防注入"""
    val = html_lib.escape(str(text))
    if not keywords:
        return val
    # 一次合併匹配所有關鍵字，避免第二個關鍵字匹配到已插入的 <span> 標籤內文
    pattern = re.compile("|".join(re.escape(k) for k in keywords), re.IGNORECASE)
    return pattern.sub(
        lambda m: f'<span style="background: #fef08a; font-weight: bold;">{m.group(0)}</span>', val)

def search_proposals(query, year, economy):
    """
    提案搜尋：支援多關鍵字 AND 搜尋
    例如輸入 "Thailand agriculture" -> 找出同時包含 Thailand 和 agriculture 的提案
    """
    log_query(f"Proposals Q:{query}|Y:{year}|E:{economy}")
    data = load_json(DATA_PROPOSALS)
    
    filtered = []
    # 1. 關鍵字預處理
    keywords = query.lower().split() if query else []
    y = str(year) if year else ""
    e = str(economy) if economy else ""

    for item in data:
        # 建立全文字串以供檢查
        full_text_search_content = " ".join([str(v) for v in item.values()]).lower()

        # 2. 關鍵字 AND 邏輯檢查
        if keywords:
            if not all(k in full_text_search_content for k in keywords):
                continue
            
        if y and str(item.get('Project Year', '')).strip() != y:
            continue
            
        if e and str(item.get('Proposing Economy(ies)', '')).strip() != e:
            continue
            
        filtered.append(item)
    
    if not filtered: return "找不到符合的提案。"

    html = ""
    for p in filtered[:20]:
        # 3. 顯示時 Highlight 標題
        title = highlight_keywords(p.get('Project Title', '無標題'), keywords)
        
        # 4. 組裝詳細資訊 HTML (含 Highlight)
        details_html = ""
        for k, v in p.items():
            if k not in ['Project Title', 'Project No.']:
                val_highlighted = highlight_keywords(str(v), keywords)
                details_html += f"<b>{html_lib.escape(k)}:</b> <div>{val_highlighted}</div>"

        html += f"""
        <div style="border: 1px solid #cbd5e1; padding: 15px; border-radius: 8px; margin-bottom: 15px; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
            <div style="font-weight: bold; color: #1e293b; margin-bottom: 8px; font-size: 1.1em;">{title}</div>
            <div style="display: flex; gap: 8px; flex-wrap: wrap; font-size: 0.85em; margin-bottom: 10px;">
                <span style="background: #e2e8f0; padding: 2px 8px; border-radius: 4px;">{html_lib.escape(str(p.get('Project No.', '無編號')))}</span>
                <span style="background: #f1f5f9; padding: 2px 8px; border-radius: 4px;">{html_lib.escape(str(p.get('Proposing Economy(ies)', '未知經濟體')))}</span>
            </div>
            <details style="font-size: 0.9em; color: #475569;">
                <summary style="cursor: pointer; color: #2563eb;">詳細資訊</summary>
                <div style="margin-top: 10px; display: grid; grid-template-columns: 1fr 2fr; gap:5px;">
                    {details_html}
                </div>
            </details>
        </div>
        """
    return html

def search_fsmm(query, year, doc_type, filename_filter):
    """
    文件搜尋：支援多關鍵字 AND 搜尋
    """
    log_query(f"FSMM {query}")
    data = load_json(DATA_FSMM)
    filtered = []
    
    # 1. 關鍵字預處理
    keywords = query.lower().split() if query else []
    
    for item in data:
        content_lower = item['content'].lower()
        
        # 2. AND 邏輯檢查
        if keywords:
            if not all(k in content_lower for k in keywords):
                continue
        
        if year and str(item['year']) != year: continue
        if doc_type and item['type'] != doc_type: continue
        if filename_filter and item['filename'] != filename_filter: continue
        filtered.append(item)
    
    if not filtered: return "找不到符合的宣言段落。"
    
    if filename_filter:
        filtered.sort(key=lambda x: x['paragraph_index'])
    else:
        filtered.sort(key=lambda x: (x['year'], x['type'], x['paragraph_index']), reverse=True)
    
    html = ""
    for item in filtered[:100]:
        # 3. Highlight 內容
        content = highlight_keywords(item['content'], keywords)
        
        html += f"""
        <div style="border: 1px solid #e2e8f0; padding: 15px; border-radius: 8px; margin-bottom: 15px; background: white; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
            <div style="display: flex; gap: 8px; margin-bottom: 8px; flex-wrap: wrap;">
                <span style="background: #e0e7ff; color: #4338ca; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">{item['year']}</span>
                <span style="background: #fef3c7; color: #92400e; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">{item['type']}</span>
                <span style="background: #f1f5f9; color: #475569; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">Para {item['paragraph_index']}</span>
            </div>
            <p style="margin-bottom: 12px; line-height: 1.6;">{content}</p>
            <div style="text-align: right; font-size: 0.85em; color: #64748b; margin-top: 5px;">
                檔案: {html_lib.escape(item['filename'])}
            </div>
        </div>
        """
    return html

def get_fsmm_full_text(filename):
    if not filename: return "請先選擇一個檔案。"
    data = load_json(DATA_FSMM)
    doc_paras = [item for item in data if item['filename'] == filename]
    doc_paras.sort(key=lambda x: x['paragraph_index'])
    
    if not doc_paras: return "找不到該檔案的文件內容。"
    
    full_text = f"<h3>{html_lib.escape(filename)} 全文內容</h3><hr>"
    for p in doc_paras:
        full_text += f"<p style='margin-bottom: 10px; line-height: 1.8;'>[{p['paragraph_index']}] {html_lib.escape(p['content'])}</p>"
    
    return full_text

# ==========================================
# Dashboard & UI Helpers
# ==========================================

def get_dashboard_stats():
    proposals = load_json(DATA_PROPOSALS)
    fsmm = load_json(DATA_FSMM)
    queries = load_json(DATA_QUERIES)
    
    total_proposals = len(proposals)
    unique_fsmm_files = len(set(p['filename'] for p in fsmm))
    total_fsmm_paras = len(fsmm)

    summary_html = f"""
    <div style="display: flex; gap: 20px; justify-content: space-around; margin-bottom: 20px; flex-wrap: wrap;">
        <div style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 20px; border-radius: 12px; flex: 1; min-width: 200px; text-align: center; box-shadow: 0 4px 6px rgba(0,0,0,0.1);">
            <div style="font-size: 0.9em; opacity: 0.9;">總提案數量</div>
            <div style="font-size: 2.5em; font-weight: bold;">{total_proposals}</div>
        </div>
        <div style="background: linear-gradient(135deg, #2af598 0%, #009efd 100%); color: white; padding: 20px; border-radius: 12px; flex: 1; min-width: 200px; text-align: center; box-shadow: 0 4px 6px rgba(0,0,0,0.1);">
            <div style="font-size: 0.9em; opacity: 0.9;">文件庫數量</div>
            <div style="font-size: 2.5em; font-weight: bold;">{unique_fsmm_files}</div>
        </div>
        <div style="background: linear-gradient(135deg, #ff9a9e 0%, #fecfef 100%); color: #4338ca; padding: 20px; border-radius: 12px; flex: 1; min-width: 200px; text-align: center; box-shadow: 0 4px 6px rgba(0,0,0,0.1);">
            <div style="font-size: 0.9em; opacity: 0.9;">總資料段落</div>
            <div style="font-size: 2.5em; font-weight: bold;">{total_fsmm_paras}</div>
        </div>
    </div>
    """

    df_p = pd.DataFrame(proposals)
    fig_p_year = go.Figure()
    if not df_p.empty and 'Project Year' in df_p.columns:
        year_counts = df_p['Project Year'].value_counts().reset_index()
        year_counts.columns = ['年份', '提案數量']
        year_counts['年份'] = year_counts['年份'].astype(str)
        year_counts = year_counts.sort_values('年份')
        fig_p_year = px.bar(year_counts, x='年份', y='提案數量', title="APEC 提案歷年數量分佈", 
                             labels={'提案數量': '數量', '年份': '年份'}, color_discrete_sequence=['#6366f1'])
        fig_p_year.update_layout(template="plotly_white")

    fig_p_econ = go.Figure()
    if not df_p.empty and 'Proposing Economy(ies)' in df_p.columns:
        econ_counts = df_p['Proposing Economy(ies)'].value_counts().reset_index()
        econ_counts.columns = ['經濟體', '提案數量']
        if len(econ_counts) > 10:
            top_10 = econ_counts.head(10)
            others_sum = econ_counts.iloc[10:]['提案數量'].sum()
            others_df = pd.DataFrame([{'經濟體': '其他', '提案數量': others_sum}])
            econ_counts = pd.concat([top_10, others_df])
            
        fig_p_econ = px.pie(econ_counts, values='提案數量', names='經濟體', title="提案主辦經濟體分佈",
                            color_discrete_sequence=px.colors.sequential.RdBu)
        fig_p_econ.update_layout(template="plotly_white")

    fig_queries = go.Figure()
    if queries:
        df_q = pd.DataFrame(queries)
        q_counts = df_q['query'].value_counts().head(10).reset_index()
        q_counts.columns = ['關鍵字', '搜尋次數']
        fig_queries = px.bar(q_counts, x='搜尋次數', y='關鍵字', orientation='h', title="熱門搜尋關鍵字 TOP 10",
                             labels={'搜尋次數': '次數', '關鍵字': '關鍵字'}, color='搜尋次數',
                             color_continuous_scale='Viridis')
        fig_queries.update_layout(template="plotly_white", yaxis={'categoryorder':'total ascending'})

    df_ye_stats = pd.DataFrame(year_counts) if not df_p.empty and 'Project Year' in df_p.columns else pd.DataFrame()
    df_ec_stats = pd.DataFrame(econ_counts) if not df_p.empty and 'Proposing Economy(ies)' in df_p.columns else pd.DataFrame()
    df_qu_stats = pd.DataFrame(q_counts) if queries else pd.DataFrame()

    return summary_html, fig_p_year, fig_p_econ, fig_queries, df_ye_stats, df_ec_stats, df_qu_stats

def get_p_choices_raw(year_filter=None):
    try:
        data = load_json(DATA_PROPOSALS)
        if not data: return ([""],), ([""],)
        years = sorted(list(set(str(it.get('Project Year', '')).strip() for it in data if it.get('Project Year'))), reverse=True)
        if year_filter:
            econs = sorted(list(set(str(it.get('Proposing Economy(ies)', '')).strip() 
                                    for it in data if str(it.get('Project Year', '')).strip() == str(year_filter))))
        else:
            econs = sorted(list(set(str(it.get('Proposing Economy(ies)', '')).strip() for it in data if it.get('Proposing Economy(ies)'))))
        return ([""] + years), ([""] + econs)
    except:
        return ([""],), ([""],)

def get_fsmm_choices_raw():
    try:
        data = load_json(DATA_FSMM)
        if not data: return ([""],), ([""],), ([""],)
        years = sorted(list(set(str(it.get('year', '')) for it in data if it.get('year'))), reverse=True)
        types = sorted(list(set(str(it.get('type', '')) for it in data if it.get('type'))))
        filenames = sorted(list(set(str(it.get('filename', '')) for it in data if it.get('filename'))), reverse=True)
        return ([""] + years), ([""] + types), ([""] + filenames)
    except:
        return ([""],), ([""],), ([""],)

def refresh_p_choices(year_filter=None):
    years, econs = get_p_choices_raw(year_filter)
    return gr.update(choices=years), gr.update(choices=econs)

def refresh_fsmm_choices():
    years, types, files = get_fsmm_choices_raw()
    return gr.update(choices=years), gr.update(choices=types), gr.update(choices=files)

def handle_drilldown(evt: gr.SelectData):
    try:
        selected_val = str(evt.value).strip()
        if re.match(r'^\d{4}$', selected_val):
            res_fsmm = search_fsmm("", selected_val, "", "")
            return gr.update(selected="fsmm_tab"), res_fsmm, ""
        
        economies = ["China", "Chinese Taipei", "Australia", "Thailand", "United States", "Korea", "Japan", "Malaysia", "Viet Nam", "Philippines", "Others", "其他", "Peru", "Chile"]
        if selected_val in economies:
            res_p = search_proposals("", "", selected_val)
            return gr.update(selected="proposal_tab"), "", res_p
            
        res_fsmm = search_fsmm(selected_val, "", "", "")
        return gr.update(selected="fsmm_tab"), res_fsmm, ""
    except:
        return gr.update(), "", ""

# ==========================================
# Main UI
# ==========================================
DASHBOARD_CSS = """
    .drilldown-df table tr:hover { cursor: pointer !important; background-color: #f0f9ff !important; position: relative; }
    .drilldown-df table tr:hover::after { content: "🖱️ 點擊跳轉查詢"; position: absolute; right: 10px; top: 50%; transform: translateY(-50%); font-size: 0.8em; color: #3b82f6; background: #fff; padding: 2px 6px; border-radius: 4px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); pointer-events: none; }
    .drilldown-df table tr:hover td { color: #2563eb !important; font-weight: bold; }
"""

with gr.Blocks(title="APEC 綜合查詢系統", css=DASHBOARD_CSS) as demo:
    gr.Markdown("# 🌐 APEC 綜合查詢系統")
    gr.Markdown("整合 APEC 提案項目與重要宣言內容的統一檢索平台。")
    
    with gr.Accordion("🛠️ 快速翻譯工具箱 (Translation Tool)", open=False):
        gr.Markdown("將英文內容貼在此處，可快速翻譯成繁體中文。若內容過長建議使用 Google 翻譯按鈕。")
        with gr.Row():
            t_input = gr.Textbox(label="輸入英文內容", lines=3, placeholder="Paste English text here...")
            t_output = gr.Textbox(label="翻譯結果 (繁體中文)", lines=3, interactive=False)
        with gr.Row():
            t_btn = gr.Button("🔄 執行翻譯 (Translate)", variant="secondary")
            t_link_html = gr.HTML()
        t_btn.click(translate_ui_action, inputs=[t_input], outputs=[t_output, t_link_html])

    with gr.Tabs() as tabs:
        with gr.Tab("📊 統計儀表板") as dash_tab:
            gr.Markdown("### 📈 案件統計與搜尋熱度分析")
            d_refresh_btn = gr.Button("🔄 重新整理數據", variant="primary")
            d_summary = gr.HTML()
            with gr.Row():
                with gr.Column():
                    d_p_year = gr.Plot(label="歷年分佈")
                    d_ye_df = gr.Dataframe(label="📅 年度排行榜 (點擊可下鑽查詢)", interactive=False)
                with gr.Column():
                    d_p_econ = gr.Plot(label="經濟體分佈")
                    d_ec_df = gr.Dataframe(label="🌍 經濟體排行榜 (點擊可下鑽查詢)", interactive=False)
            with gr.Row():
                with gr.Column():
                    d_queries = gr.Plot(label="熱門關鍵字")
                    d_qu_df = gr.Dataframe(label="🔍 熱門關鍵字 (點擊可下鑽查詢)", interactive=False)
            
            dash_tab.select(get_dashboard_stats, outputs=[d_summary, d_p_year, d_p_econ, d_queries, d_ye_df, d_ec_df, d_qu_df])
            d_refresh_btn.click(get_dashboard_stats, outputs=[d_summary, d_p_year, d_p_econ, d_queries, d_ye_df, d_ec_df, d_qu_df])

        with gr.Tab("🍎 政策文件查詢", id="fsmm_tab") as fsmm_tab:
            gr.Markdown("### 步驟 1：設定篩選條件 (FSMM / 領袖宣言 / 路線圖)")
            with gr.Row():
                f_query = gr.Textbox(label="🔍 關鍵字搜尋 (支援多詞組, 如: climate resilience)", placeholder="例如：resilience climate women...")
                f_year = gr.Dropdown(label="📅 年份", choices=[""])
                f_type = gr.Dropdown(label="📝 類型", choices=[""])
                f_doc = gr.Dropdown(label="📄 特定檔案 (必選以查看全文)", choices=[""])
            
            with gr.Row():
                f_btn = gr.Button("🔎 查詢相關段落", variant="primary")
                f_full_btn = gr.Button("📖 查看所選檔案全文")
                f_refresh_btn = gr.Button("🔄 重新整理選單")
                
            gr.Markdown("---")
            f_out = gr.HTML(label="輸出區域")
            
            f_btn.click(search_fsmm, inputs=[f_query, f_year, f_type, f_doc], outputs=[f_out])
            f_full_btn.click(get_fsmm_full_text, inputs=[f_doc], outputs=[f_out])
            f_refresh_btn.click(refresh_fsmm_choices, outputs=[f_year, f_type, f_doc])
            fsmm_tab.select(refresh_fsmm_choices, outputs=[f_year, f_type, f_doc])
        
        with gr.Tab("📊 APEC 提案查詢", id="proposal_tab") as proposal_tab:
            with gr.Row():
                p_query = gr.Textbox(label="關鍵字搜尋 (支援多詞組, 如: Thailand agriculture)", placeholder="例如：Thailand agriculture energy...")
                p_year = gr.Dropdown(label="📅 年份", choices=[""])
                p_econ = gr.Dropdown(label="Proposing Economy", choices=[""])
            
            with gr.Row():
                p_btn = gr.Button("搜尋提案", variant="primary")
                p_refresh_btn = gr.Button("🔄 重新整理選單")
                
            p_out = gr.HTML()
            
            p_btn.click(search_proposals, inputs=[p_query, p_year, p_econ], outputs=[p_out])
            p_refresh_btn.click(refresh_p_choices, outputs=[p_year, p_econ])
            p_year.change(lambda y: refresh_p_choices(y)[1], inputs=[p_year], outputs=[p_econ])
            proposal_tab.select(refresh_p_choices, outputs=[p_year, p_econ])
        
        with gr.Tab("☁️ 上傳更新"):
            gr.Markdown("### 🌐 從 APEC 官方資料庫直接同步")
            gr.Markdown("一鍵從 [pdb.apec.org](https://pdb.apec.org) 抓取全部提案資料 (約 3,600+ 筆，需 1-2 分鐘)。")
            sync_btn = gr.Button("🔄 從 PDB 同步全部提案", variant="primary")
            sync_status = gr.Textbox(label="同步結果")
            sync_btn.click(sync_from_pdb, outputs=[sync_status])
            gr.Markdown("---")
            gr.Markdown("### 上傳文件自動更新資料庫")
            gr.Markdown("- **提案 (Proposals)**: 上傳 `Proposal_*.html` 檔案。")
            gr.Markdown("- **政策文件 (Docs)**: 支援上傳 `.pdf` 或 `.docx` (自動辨識主要 APEC 文件)。")
            u_file = gr.File(label="拖曳或選擇多個檔案", file_count="multiple")
            u_btn = gr.Button("上傳解析")
            u_status = gr.Textbox(label="處理結果")
            u_btn.click(handle_unified_upload, inputs=[u_file], outputs=[u_status])
            
            d_ye_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])
            d_ec_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])
            d_qu_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])

    def init_choices():
        try:
            fc = refresh_fsmm_choices()
            pc = refresh_p_choices()
            return fc + pc
        except:
            return (gr.update(), gr.update(), gr.update(), gr.update(), gr.update())
    
    demo.load(init_choices, outputs=[f_year, f_type, f_doc, p_year, p_econ])

if __name__ == "__main__":
    demo.launch(ssr_mode=False)