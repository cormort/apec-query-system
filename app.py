import os
import json
import re
import gradio as gr
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import threading
# 確保 requirements.txt 中有 pdfminer.six, python-docx, beautifulsoup4
from pdfminer.high_level import extract_text
from docx import Document
from bs4 import BeautifulSoup

# Global lock for file access to prevent race conditions during log/load
data_lock = threading.Lock()

# Config
DATA_FSMM = "fsmm_data.json"
DATA_PROPOSALS = "proposals_data.json"
DATA_QUERIES = "user_queries.json"

# --- FSMM Extraction Logic ---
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

def parse_fsmm_filename(filename):
    """
    解析檔名以獲取年份與類型。
    包含針對特定重要文件的硬編碼對照表。
    """
    fn_lower = filename.lower()

    # 1. 針對已知的重要 APEC 文件建立關鍵字對照表
    known_docs = {
        "putrajaya vision": (2020, "Leaders' Declaration"),
        "trujillo principles": (2024, "FSMM Principles"),
        "osaka action agenda": (1995, "Action Agenda"),
        "la serena roadmap": (2019, "Roadmap"),
        "food security roadmap towards 2030": (2021, "FSMM Roadmap"),
        "lima roadmap": (2024, "Leaders' Roadmap"),
        "bangkok goals": (2022, "Leaders' Declaration")
    }

    # 檢查是否命中特定文件
    for key, (year, doc_type) in known_docs.items():
        if key in fn_lower:
            return year, doc_type

    # 2. 原有的正規表達式邏輯 (YY_fsmm_type)
    match = re.search(r'(\d+)_fsmm_(\w+)', filename)
    if match:
        year_short = match.group(1)
        type_code = match.group(2)
        year = int(year_short) + 2000 if len(year_short) == 2 else int(year_short)
        
        type_map = {
            'jms': 'Joint Ministerial Statement (聯合部長聲明)',
            'stmt': 'Statement (聲明)',
            'declaration': 'Declaration (宣言)',
            'roadmap': 'Roadmap (路徑圖)'
        }
        type_name = type_map.get(type_code.lower(), type_code.upper())
        return year, type_name
    
    # 3. 如果都失敗，嘗試抓取年份作為最後手段
    year_match = re.search(r'(20\d{2})|19\d{2}', filename)
    if year_match:
        return int(year_match.group(0)), "Other Document"

    return None, None

# --- Proposal Extraction Logic ---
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

# --- Data Management ---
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
    logs.append({
        "timestamp": now,
        "query": str(query).strip()
    })
    save_json(DATA_QUERIES, logs)

# --- Upload Logic (Updated) ---
# --- Upload Logic (Enhanced for complex APEC docs) ---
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
            # ... (這部分保持不變) ...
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
            
            # === [升級版] 文字清理與切分邏輯 ===
            
            # 1. 清理頁碼與雜訊
            # 移除單獨一行的數字 (通常是頁碼，如 "66", "67")
            content = re.sub(r'(?m)^\s*\d+\s*$', '', content)
            # 移除常見的頁眉頁腳雜訊 (如 "--- PAGE 1 ---")
            content = re.sub(r'--- PAGE \d+ ---', '', content)
            
            # 2. 統一換行符號，將多個換行合併，但在"明顯標題"前保留換行以便 Regex 抓取
            lines = content.split('\n')
            clean_lines = [l.strip() for l in lines if l.strip()]
            full_text = '\n'.join(clean_lines) 

            # 3. 智慧切分 Pattern
            # 這個 Regex 會抓取以下幾種段落開頭：
            # - PART ONE / SECTION A (大標題)
            # - I. / IV. (羅馬數字標題)
            # - 1. / 2. (數字編號，但排除年份如 1995.)
            # - a. / b. (小寫字母編號)
            # (?m)^ 代表多行模式下的行首
            split_pattern = r'(?m)^((?:PART\s+[A-Z]+|SECTION\s+[A-Z]|[IVX]+\.|[a-z]\.|(?<!\d)\d{1,2}\.)\s+)'
            
            parts = re.split(split_pattern, full_text)
            
            composed_paras = []
            
            # 處理開頭可能沒有編號的前言 (Preamble)
            if parts[0].strip():
                composed_paras.append(parts[0].strip())

            # parts[1] 是編號(如 "I. "), parts[2] 是內容, parts[3] 是下一個編號...
            i = 1
            while i < len(parts) - 1:
                header_marker = parts[i].strip() # 例如 "I." 或 "a."
                body_text = parts[i+1].strip() if i + 1 < len(parts) else ""
                
                # 將標題與內容合併
                full_para = f"{header_marker} {body_text}"
                composed_paras.append(full_para)
                i += 2
            
            # 4. 如果 Regex 沒抓到什麼東西 (例如純文字檔)，則退回使用長度切割
            if len(composed_paras) < 3 and len(full_text) > 1000:
                chunk_size = 800
                composed_paras = [full_text[j:j+chunk_size] for j in range(0, len(full_text), chunk_size)]
                composed_paras = [f"[Auto-Segment {idx+1}] {t}" for idx, t in enumerate(composed_paras)]

            new_entries = []
            for idx, para in enumerate(composed_paras):
                if len(para) < 20: continue # 過濾太短的碎片
                new_entries.append({
                    'year': year, 
                    'type': doc_type, 
                    'content': para, # 這裡現在會包含 "I. Human Resources..." 這樣的完整結構
                    'paragraph_index': idx + 1, 
                    'filename': original_filename
                })
            
            fsmm_data = load_json(DATA_FSMM)
            fsmm_data = [item for item in fsmm_data if item['filename'] != original_filename]
            fsmm_data.extend(new_entries)
            save_json(DATA_FSMM, fsmm_data)
            results.append(f"✅ {original_filename} ({year}): 智能切分出 {len(new_entries)} 個段落。")
                
    return "\n".join(results)
# --- Search Logic ---
def search_proposals(query, year, economy):
    log_query(f"Proposals Q:{query}|Y:{year}|E:{economy}")
    data = load_json(DATA_PROPOSALS)
    
    filtered = []
    q = query.lower() if query else ""
    y = str(year) if year else ""
    e = str(economy) if economy else ""

    for item in data:
        # Keyword search
        if q:
            found_q = False
            for k, v in item.items():
                if q in str(v).lower():
                    found_q = True
                    break
            if not found_q: continue
            
        # Year filter
        if y and str(item.get('Project Year', '')).strip() != y:
            continue
            
        # Economy filter
        if e and str(item.get('Proposing Economy(ies)', '')).strip() != e:
            continue
            
        filtered.append(item)
    
    if not filtered: return "找不到符合的提案。"

    html = ""
    for p in filtered[:20]:
        html += f"""
        <div style="border: 1px solid #cbd5e1; padding: 15px; border-radius: 8px; margin-bottom: 15px; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
            <div style="font-weight: bold; color: #1e293b; margin-bottom: 8px; font-size: 1.1em;">{p.get('Project Title', '無標題')}</div>
            <div style="display: flex; gap: 8px; flex-wrap: wrap; font-size: 0.85em; margin-bottom: 10px;">
                <span style="background: #e2e8f0; padding: 2px 8px; border-radius: 4px;">{p.get('Project No.', '無編號')}</span>
                <span style="background: #f1f5f9; padding: 2px 8px; border-radius: 4px;">{p.get('Proposing Economy(ies)', '未知經濟體')}</span>
            </div>
            <details style="font-size: 0.9em; color: #475569;">
                <summary style="cursor: pointer; color: #2563eb;">詳細資訊</summary>
                <div style="margin-top: 10px; display: grid; grid-template-columns: 1fr 2fr; gap:5px;">
                    {"".join([f"<b>{k}:</b> <div>{v}</div>" for k, v in p.items() if k not in ['Project Title', 'Project No.']])}
                </div>
            </details>
        </div>
        """
    return html

def search_fsmm(query, year, doc_type, filename_filter):
    log_query(f"FSMM {query}")
    data = load_json(DATA_FSMM)
    filtered = []
    q = query.lower() if query else ""
    
    for item in data:
        if q and q not in item['content'].lower(): continue
        if year and str(item['year']) != year: continue
        if doc_type and item['type'] != doc_type: continue
        if filename_filter and item['filename'] != filename_filter: continue
        filtered.append(item)
    
    if not filtered: return "找不到符合的宣言段落。"
    
    # Sort
    if filename_filter:
        filtered.sort(key=lambda x: x['paragraph_index'])
    else:
        filtered.sort(key=lambda x: (x['year'], x['type'], x['paragraph_index']), reverse=True)
    
    # Helper function to highlight keywords
    def highlight_text(text, keyword):
        if not keyword:
            return text
        pattern = re.compile(re.escape(keyword), re.IGNORECASE)
        return pattern.sub(
            f'<span style="background: #fef08a; padding: 1px 3px; border-radius: 3px; font-weight: bold;">{keyword}</span>',
            text
        )

    html = ""
    for item in filtered[:100]:
        content = highlight_text(item['content'], query) if query else item['content']
        citation = f"(APEC {item['year']}, {item['type']}, Para {item['paragraph_index']})"
        html += f"""
        <div style="border: 1px solid #e2e8f0; padding: 15px; border-radius: 8px; margin-bottom: 15px; background: white; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
            <div style="display: flex; gap: 8px; margin-bottom: 8px; flex-wrap: wrap;">
                <span style="background: #e0e7ff; color: #4338ca; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">{item['year']}</span>
                <span style="background: #fef3c7; color: #92400e; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">{item['type']}</span>
                <span style="background: #f1f5f9; color: #475569; padding: 2px 10px; border-radius: 15px; font-size: 0.8em; font-weight: bold;">Para {item['paragraph_index']}</span>
            </div>
            <p style="margin-bottom: 12px; line-height: 1.6;">{content}</p>
            <div style="text-align: right; font-size: 0.85em; color: #64748b; margin-top: 5px;">
                檔案: {item['filename']}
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
    
    full_text = f"<h3>{filename} 全文內容</h3><hr>"
    for p in doc_paras:
        full_text += f"<p style='margin-bottom: 10px; line-height: 1.8;'>[{p['paragraph_index']}] {p['content']}</p>"
    
    return full_text

# --- Dashboard Logic ---
def get_dashboard_stats():
    # 1. Proposals Stats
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

    # 2. Proposals by Year Chart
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

    # 3. Proposals by Economy Pie Chart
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

    # 4. User Query Stats
    fig_queries = go.Figure()
    if queries:
        df_q = pd.DataFrame(queries)
        q_counts = df_q['query'].value_counts().head(10).reset_index()
        q_counts.columns = ['關鍵字', '搜尋次數']
        fig_queries = px.bar(q_counts, x='搜尋次數', y='關鍵字', orientation='h', title="熱門搜尋關鍵字 TOP 10",
                             labels={'搜尋次數': '次數', '關鍵字': '關鍵字'}, color='搜尋次數',
                             color_continuous_scale='Viridis')
        fig_queries.update_layout(template="plotly_white", yaxis={'categoryorder':'total ascending'})

    # 5. Dataframes for Drill-down
    df_ye_stats = pd.DataFrame(year_counts) if not df_p.empty and 'Project Year' in df_p.columns else pd.DataFrame()
    df_ec_stats = pd.DataFrame(econ_counts) if not df_p.empty and 'Proposing Economy(ies)' in df_p.columns else pd.DataFrame()
    df_qu_stats = pd.DataFrame(q_counts) if queries else pd.DataFrame()

    return summary_html, fig_p_year, fig_p_econ, fig_queries, df_ye_stats, df_ec_stats, df_qu_stats

# --- UI Helpers ---
def get_p_choices_raw(year_filter=None):
    try:
        data = load_json(DATA_PROPOSALS)
        if not data:
            return ([""],), ([""],)
        years = sorted(list(set(str(it.get('Project Year', '')).strip() for it in data if it.get('Project Year'))), reverse=True)
        if year_filter:
            econs = sorted(list(set(str(it.get('Proposing Economy(ies)', '')).strip() 
                                    for it in data if str(it.get('Project Year', '')).strip() == str(year_filter))))
        else:
            econs = sorted(list(set(str(it.get('Proposing Economy(ies)', '')).strip() for it in data if it.get('Proposing Economy(ies)'))))
        return ([""] + years), ([""] + econs)
    except Exception as e:
        print(f"Error in get_p_choices_raw: {e}")
        return ([""],), ([""],)

def get_fsmm_choices_raw():
    try:
        data = load_json(DATA_FSMM)
        if not data:
            return ([""],), ([""],), ([""],)
        years = sorted(list(set(str(it.get('year', '')) for it in data if it.get('year'))), reverse=True)
        types = sorted(list(set(str(it.get('type', '')) for it in data if it.get('type'))))
        filenames = sorted(list(set(str(it.get('filename', '')) for it in data if it.get('filename'))), reverse=True)
        return ([""] + years), ([""] + types), ([""] + filenames)
    except Exception as e:
        print(f"Error in get_fsmm_choices_raw: {e}")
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
        # Check if it's a Year (4 digits)
        if re.match(r'^\d{4}$', selected_val):
            res_fsmm = search_fsmm("", selected_val, "", "")
            return gr.update(selected="fsmm_tab"), res_fsmm, ""
            
        # Check if it's an Economy or keyword (fallback)
        economies = ["China", "Chinese Taipei", "Australia", "Thailand", "United States", "Korea", "Japan", "Malaysia", "Viet Nam", "Philippines", "Others", "其他", "Peru", "Chile"]
        if selected_val in economies:
            res_p = search_proposals("", "", selected_val)
            return gr.update(selected="proposal_tab"), "", res_p
            
        # Fallback: Keyword search on FSMM
        res_fsmm = search_fsmm(selected_val, "", "", "")
        return gr.update(selected="fsmm_tab"), res_fsmm, ""
    except Exception as e:
        print(f"Error in handle_drilldown: {e}")
        return gr.update(), "", ""

# --- UI UI UI ---
DASHBOARD_CSS = """
    .drilldown-df table tr:hover {
        cursor: pointer !important;
        background-color: #f0f9ff !important;
        position: relative;
    }
    .drilldown-df table tr:hover::after {
        content: "🖱️ 點擊跳轉查詢";
        position: absolute;
        right: 10px;
        top: 50%;
        transform: translateY(-50%);
        font-size: 0.8em;
        color: #3b82f6;
        background: #fff;
        padding: 2px 6px;
        border-radius: 4px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        pointer-events: none;
    }
    .drilldown-df table tr:hover td {
        color: #2563eb !important;
        font-weight: bold;
    }
"""

with gr.Blocks(title="APEC 綜合查詢系統", css=DASHBOARD_CSS) as demo:
    gr.Markdown("# 🌐 APEC 綜合查詢系統")
    gr.Markdown("整合 APEC 提案項目與重要宣言內容的統一檢索平台。")
    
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
                f_query = gr.Textbox(label="🔍 關鍵字搜尋", placeholder="例如：resilience, climate, women...")
                f_year = gr.Dropdown(label="📅 年份", choices=[""])
                f_type = gr.Dropdown(label="📝 類型", choices=[""])
                f_doc = gr.Dropdown(label="📄 特定檔案 (必選以查看全文)", choices=[""])
            
            with gr.Row():
                f_btn = gr.Button("🔎 查詢相關段落", variant="primary")
                f_full_btn = gr.Button("📖 查看所選檔案全文")
                f_refresh_btn = gr.Button("🔄 重新整理選單")
                
            gr.Markdown("---")
            f_out = gr.HTML(label="輸出區域")
            
            # Events
            f_btn.click(search_fsmm, inputs=[f_query, f_year, f_type, f_doc], outputs=[f_out])
            f_full_btn.click(get_fsmm_full_text, inputs=[f_doc], outputs=[f_out])
            f_refresh_btn.click(refresh_fsmm_choices, outputs=[f_year, f_type, f_doc])
            fsmm_tab.select(refresh_fsmm_choices, outputs=[f_year, f_type, f_doc])
        
        with gr.Tab("📊 APEC 提案查詢", id="proposal_tab") as proposal_tab:
            with gr.Row():
                p_query = gr.Textbox(label="關鍵字搜尋所有欄位", placeholder="例如：Thailand, agriculture, energy...")
                p_year = gr.Dropdown(label="📅 年份", choices=[""])
                p_econ = gr.Dropdown(label="Proposing Economy", choices=[""])
            
            with gr.Row():
                p_btn = gr.Button("搜尋提案", variant="primary")
                p_refresh_btn = gr.Button("🔄 重新整理選單")
                
            p_out = gr.HTML()
            
            # Events
            p_btn.click(search_proposals, inputs=[p_query, p_year, p_econ], outputs=[p_out])
            p_refresh_btn.click(refresh_p_choices, outputs=[p_year, p_econ])
            p_year.change(lambda y: refresh_p_choices(y)[1], inputs=[p_year], outputs=[p_econ])
            proposal_tab.select(refresh_p_choices, outputs=[p_year, p_econ])
        
        with gr.Tab("☁️ 上傳更新"):
            gr.Markdown("### 上傳文件自動更新資料庫")
            gr.Markdown("- **提案 (Proposals)**: 上傳 `Proposal_*.html` 檔案。")
            gr.Markdown("- **政策文件 (Docs)**: 支援上傳 `.pdf` 或 `.docx` (自動辨識主要 APEC 文件)。")
            u_file = gr.File(label="拖曳或選擇多個檔案", file_count="multiple")
            u_btn = gr.Button("上傳解析")
            u_status = gr.Textbox(label="處理結果")
            u_btn.click(handle_unified_upload, inputs=[u_file], outputs=[u_status])
            
            # Drill-down Events: outputs=[tabs, f_out, p_out]
            d_ye_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])
            d_ec_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])
            d_qu_df.select(handle_drilldown, outputs=[tabs, f_out, p_out])

    # Initial load of choices
    def init_choices():
        try:
            fc = refresh_fsmm_choices()
            pc = refresh_p_choices()
            return fc + pc
        except Exception as e:
            print(f"Error in init_choices: {e}")
            return (gr.update(), gr.update(), gr.update(), gr.update(), gr.update())
    
    demo.load(init_choices, outputs=[f_year, f_type, f_doc, p_year, p_econ])

if __name__ == "__main__":
    demo.launch(ssr_mode=False)