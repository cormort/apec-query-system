"""從 pdb.apec.org 同步全部提案到 proposals_data.json（stdlib only，給 GitHub Actions 跑）"""
import datetime, html, json, re, sys, urllib.parse, urllib.request

PDB_BASE = "https://pdb.apec.org/_api/web/lists/getbytitle('{}')/items"
OUT = "proposals_data.json"
NEW_OUT = "new_proposals.md"  # 本次新增清單，給 Action 開 Issue 用；沒新增就不產生


def fetch_all(list_title, select_fields):
    url = PDB_BASE.format(urllib.parse.quote(list_title)) + f"?$select={select_fields}&$top=500"
    items = []
    while url:
        req = urllib.request.Request(url, headers={"Accept": "application/json;odata=nometadata", "User-Agent": "Mozilla/5.0"})  # PDB 擋 Python-urllib 預設 UA
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        items.extend(data.get("value", []))
        url = data.get("odata.nextLink")
    return items


def strip_html(s):
    # ponytail: regex tag strip instead of BeautifulSoup; fine for PDB's simple rich text
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", s or ""))).strip()


def main():
    econ = {e["Id"]: e["Title"] for e in fetch_all("Economies", "Id,Title")}
    fields = ("Id,Title,ProjectNumber,ProjectYear,ProjectSession,ProjectStatus,"
              "ProposalStatus,FundAccount,SubFund,ProposingEconomiesId,"
              "CoSponsoringEconomiesId,ProjectSummary")
    raw = fetch_all("Proposals", fields)
    names = lambda ids: "; ".join(econ.get(i, f"#{i}") for i in (ids or []))
    synced = [{
        "file_id": f"PDB_{it['Id']}",
        "Project No.": it.get("ProjectNumber") or "",
        "Project Title": it.get("Title") or "",
        "Project Year": str(it.get("ProjectYear") or "").strip(),
        "Project Session": it.get("ProjectSession") or "",
        "Project Status": it.get("ProjectStatus") or "",
        "Proposal Status": it.get("ProposalStatus") or "",
        "Fund Account": it.get("FundAccount") or "",
        "Sub-fund": it.get("SubFund") or "",
        "Proposing Economy(ies)": names(it.get("ProposingEconomiesId")),
        "Co-sponsoring Economies": names(it.get("CoSponsoringEconomiesId")),
        "Project Summary": strip_html(it.get("ProjectSummary")),
    } for it in sorted(raw, key=lambda x: x["Id"])]
    if len(synced) < 1000:  # 防止 API 異常時把資料洗掉
        sys.exit(f"only {len(synced)} proposals fetched, refusing to overwrite")

    # 保留 PDB 沒有的手動上傳提案 (非 PDB_ 開頭，依 Project No. 去重)，PDB 來源整批替換
    nos = {p["Project No."].strip() for p in synced} - {""}
    with open(OUT, encoding="utf-8") as f:
        old = json.load(f)
    manual = [p for p in old if not str(p.get("file_id", "")).startswith("PDB_")
              and str(p.get("Project No.", "")).strip() not in nos]

    # First Seen：舊資料沿用（導入前的基準資料為空字串），新出現的記今天（台灣時間）
    seen = {p["file_id"]: p.get("First Seen", "") for p in old}
    today = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).date().isoformat()
    new = []
    for p in synced:
        if p["file_id"] not in seen:
            new.append(p)
        p["First Seen"] = seen.get(p["file_id"], today)
    if new:
        with open(NEW_OUT, "w", encoding="utf-8") as f:
            f.write(f"pdb.apec.org 本次新增 {len(new)} 筆提案：\n\n| 編號 | 年份 | 主辦 | 標題 |\n|---|---|---|---|\n")
            f.writelines(f"| {p['Project No.']} | {p['Project Year']} | {p['Proposing Economy(ies)']} | {p['Project Title'].replace('|', '/')} |\n"
                         for p in new[:200])
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(manual + synced, f, ensure_ascii=False, indent=1)
    print(f"synced {len(synced)} PDB proposals ({len(new)} new), kept {len(manual)} manual")


if __name__ == "__main__":
    main()
