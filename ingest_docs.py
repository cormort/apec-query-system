"""把 documents/ 裡的 PDF/DOCX 拆段後併入 fsmm_data.json（給 GitHub Actions 跑；解析邏輯取自原 HF 版 app.py）

檔名決定年份與類型，例如 26_fsmm_jms.pdf、2026_fsmm_stmt.docx、Lima Roadmap.pdf。
同檔名重跑會整份替換，所以改了檔案重新上傳即可。無法辨識年份的檔案會讓 job 失敗並列出檔名。
"""
import json, os, re, sys
from collections import Counter

DOC_DIR = "documents"
SENT_END = (".", "!", "?", ":", ";", '"', "”", "’")
NUMBERED = re.compile(r"(?:\d{1,2}\.|\([a-z]\))\s")
OUT = "fsmm_data.json"

KNOWN_DOCS = {
    "putrajaya vision": (2020, "Leaders' Declaration (領袖宣言)"),
    "trujillo principles": (2024, "FSMM Principles (原則)"),
    "osaka action agenda": (1995, "Action Agenda (行動議程)"),
    "la serena roadmap": (2019, "Roadmap (路徑圖)"),
    "food security roadmap towards 2030": (2021, "FSMM Roadmap (路徑圖)"),
    "lima roadmap": (2024, "Leaders' Roadmap (路徑圖)"),
    "bangkok goals": (2022, "Leaders' Declaration (領袖宣言)"),
}
TYPE_MAP = {  # 與既有資料的雙語類型名稱一致
    "jms": "Joint Ministerial Statement (聯合部長聲明)",
    "stmt": "Statement (聲明)",
    "declaration": "Declaration (宣言)",
    "roadmap": "Roadmap (路徑圖)",
    "principles": "FSMM Principles (原則)",
}


def parse_filename(filename):
    fn = filename.lower()
    for key, v in KNOWN_DOCS.items():
        if key in fn:
            return v
    m = re.search(r"(\d+)_fsmm_([a-z]+)", fn)
    if m:
        y = int(m.group(1))
        return (y + 2000 if y < 100 else y), TYPE_MAP.get(m.group(2), m.group(2).upper())
    m = re.search(r"(?:19|20)\d{2}", filename)
    if m:
        return int(m.group(0)), "Other Document (其他文件)"
    return None, None


def extract(path):
    if path.lower().endswith(".pdf"):
        from pdfminer.high_level import extract_text
        from pdfminer.layout import LAParams
        return extract_text(path, laparams=LAParams(line_margin=1.0, char_margin=6.0))  # 預設值會把行距寬的文件拆成一行一段、左右對齊的字距打亂語序
    from docx import Document
    return "\n".join(p.text for p in Document(path).paragraphs)


def segment(raw_text):
    """去頁碼、修 PDF 斷行，再依 APEC 段落編號 (1., (a), I., PART X) 切分；切不開就逐行"""
    text = re.sub(r"(?m)^\s*\d+\s*$", "", raw_text)
    text = re.sub(r"--- PAGE \d+ ---", "", text)
    text = re.sub(r"(?m)^\s*[—–-]\s*\d+\s*[—–-]\s*$", "", text)  # — 3 — 樣式頁碼
    text = re.sub(r"[\uf09e\uf0b7\uf0a7\u2022]\s*", "\u2022 ", text)  # Word 項目符號統一成 •
    lines = [re.sub(r"[ \t]{2,}", " ", l.strip()) for l in text.split("\n")]
    repeats = Counter(l for l in lines if l)
    merged, buf = [], ""
    for line in lines:
        if line and repeats[line] >= 3 and len(line) < 60:  # 每頁重複的頁首頁尾，如 Endorsed 25 August 2026
            continue
        if not line:
            if buf:
                merged.append(buf)
                buf = ""
        elif not buf:
            buf = line
        elif NUMBERED.match(line) or line.startswith("\u2022"):  # 段落編號、項目符號一定是新段
            merged.append(buf)
            buf = line
        elif buf.endswith(SENT_END) and not (NUMBERED.match(buf) or buf.startswith("\u2022")):  # 編號段、條列項內的句號不切
            merged.append(buf)
            buf = line
        else:
            buf = buf + line if buf.endswith("-") else buf + " " + line  # 行尾連字號保留（real-time），不吃掉
    if buf:
        merged.append(buf)
    joined = []  # 跨頁被切開的段落（上段沒句點、下段小寫開頭）接回去
    for p in merged:
        if joined and not joined[-1].endswith(SENT_END) and p[:1].islower():
            joined[-1] += " " + p
        else:
            joined.append(p)
    full = "\n".join(joined)
    parts = re.split(r"(?m)^((?:PART\s+[A-Z]+|SECTION\s+[A-Z]|[IVX]+\.|(?:\d{1,2}\.)|(?:\([a-z]\)))\s+.*)", full)
    segs = ([parts[0].strip()] if parts[0].strip() else []) + [p.strip() for p in parts[1:] if len(p.strip()) > 10]
    if len(segs) < 3:
        segs = [p.strip() for p in full.split("\n") if len(p.strip()) > 20]
    return [s for s in segs if len(s) >= 20]


def main():
    files = sorted(f for f in os.listdir(DOC_DIR) if f.lower().endswith((".pdf", ".docx"))) if os.path.isdir(DOC_DIR) else []
    with open(OUT, encoding="utf-8") as f:
        data = json.load(f)
    failed = []
    for fn in files:
        year, doc_type = parse_filename(fn)
        if not year:
            failed.append(f"{fn}: 檔名無法辨識年份（請改成如 26_fsmm_jms.pdf 或含 2026）")
            continue
        try:
            segs = segment(extract(os.path.join(DOC_DIR, fn)))
        except Exception as e:
            failed.append(f"{fn}: 解析失敗 {e}")
            continue
        if not segs:
            failed.append(f"{fn}: 抽不到文字（可能是掃描檔）")
            continue
        data = [x for x in data if x["filename"] != fn] + [
            {"year": year, "type": doc_type, "content": s, "paragraph_index": i, "filename": fn}
            for i, s in enumerate(segs, 1)]
        print(f"✅ {fn} ({year}, {doc_type}): {len(segs)} 段")
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    if failed:
        sys.exit("❌ 以下檔案未匯入：\n" + "\n".join(failed))


if __name__ == "__main__":
    main()
