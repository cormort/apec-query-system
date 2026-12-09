"""從 pdb.apec.org 同步全部提案到 proposals_data.json（stdlib only，給 GitHub Actions 跑）"""
import html, json, re, sys, urllib.parse, urllib.request

PDB_BASE = "https://pdb.apec.org/_api/web/lists/getbytitle('{}')/items"
OUT = "proposals_data.json"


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
        manual = [p for p in json.load(f) if not str(p.get("file_id", "")).startswith("PDB_")
                  and str(p.get("Project No.", "")).strip() not in nos]
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(manual + synced, f, ensure_ascii=False, indent=1)
    print(f"synced {len(synced)} PDB proposals, kept {len(manual)} manual")


if __name__ == "__main__":
    main()
