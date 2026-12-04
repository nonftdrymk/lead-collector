"""Merge the prepared FTC and MyFranchise CSVs into 통합.csv."""
import argparse
import datetime as dt
import os
import re
import unicodedata
from pathlib import Path

import pandas as pd

import config


def clean(value):
    value = unicodedata.normalize("NFKC", str(value or "")).lower()
    value = re.sub(r"\(\s*주\s*\)|주식회사|㈜", "", value)
    return re.sub(r"[^0-9a-z가-힣]", "", value)


def biz(value):
    return re.sub(r"\D", "", str(value or ""))


def brand_key(value):
    digits = re.sub(r"\D", "", str(value or ""))
    return f"{digits[:4]}-{int(digits[4:])}" if len(digits) in (8, 11) else ""


def read_csv(path):
    if not os.path.exists(path):
        raise SystemExit(f"입력 파일이 없습니다: {path}")
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")


def first(row, names):
    for name in names:
        value = str(row.get(name, "") or "").strip()
        if value:
            return value
    return ""


def record_key(row, unique, *, myfranchise=False):
    brand_id = brand_key(first(row, ["브랜드관리번호", "공정위 연결키", "사이트등록번호", "brandMnno", "registrationNumber"]))
    if brand_id:
        return ("id", brand_id)
    business_no = biz(first(row, ["사업자번호", "사업자등록번호", "brno"]))
    brand_name = clean(first(row, ["브랜드명", "브랜드", "brandNm", "name"]))
    if business_no and brand_name:
        return ("fallback", business_no, brand_name)
    if myfranchise:
        internal_id = first(row, ["마이프차 브랜드ID", "브랜드ID", "id"])
        if internal_id:
            return ("myfranchise-id", internal_id)
    return ("row", unique)


def deduplicate(df, *, myfranchise=False):
    groups = {}
    for i, row in enumerate(df.to_dict("records")):
        groups.setdefault(record_key(row, i, myfranchise=myfranchise), []).append(row)
    records = []
    for group in groups.values():
        merged = {}
        for col in df.columns:
            values = list(dict.fromkeys(str(r.get(col, "") or "").strip() for r in group if str(r.get(col, "") or "").strip()))
            if values:
                merged[col] = " / ".join(values) if col in ("사업자상태", "비고") else values[0]
        if not myfranchise and len(group) > 1:
            identity_fields = ("브랜드명", "가맹본부관리번호", "사업자등록번호", "가맹본부상호명")
            identity_conflict = any(
                len({str(r.get(col, "") or "").strip() for r in group if str(r.get(col, "") or "").strip()}) > 1
                for col in identity_fields
            )
            if identity_conflict:
                note = str(merged.get("비고", "")).strip()
                if "본부 확인필요" not in note:
                    merged["비고"] = f"{note} / 본부 확인필요".strip(" /")
        records.append(merged)
    return pd.DataFrame(records).fillna("")


def build(ftc, mf):
    ftc = ftc.fillna("").astype(str)
    mf = mf.fillna("").astype(str)
    # 본사DB에 추가된 이력값은 브랜드 행의 날짜보다 우선하고, 별도 중복 열은 만들지 않는다.
    for col in ("본사명", "최초수집일", "최종확인일"):
        hq_col = f"{col}(본사DB)"
        if hq_col in mf.columns:
            if col not in mf.columns:
                mf[col] = mf[hq_col]
            else:
                mf[col] = mf[hq_col].where(mf[hq_col].astype(str).str.strip() != "", mf[col])
            mf = mf.drop(columns=[hq_col])
    if "비고(본사DB)" in mf.columns:
        hq_note = mf.pop("비고(본사DB)").astype(str).str.strip()
        if "비고" not in mf.columns:
            mf["비고"] = hq_note
        else:
            mf["비고"] = [" / ".join(dict.fromkeys(x for x in (str(a).strip(), str(b).strip()) if x))
                           for a, b in zip(mf["비고"], hq_note)]
    # Canonicalize brand-name headers so equal names appear once in the result.
    if "브랜드명" not in ftc.columns and "brandNm" in ftc.columns:
        ftc = ftc.rename(columns={"brandNm": "브랜드명"})
    mf_brand = next((c for c in ("브랜드명", "브랜드", "name") if c in mf.columns), None)
    if mf_brand and mf_brand != "브랜드명":
        mf = mf.rename(columns={mf_brand: "브랜드명"})
    ftc = deduplicate(ftc)
    mf = deduplicate(mf, myfranchise=True)
    ftc_records, mf_records = ftc.to_dict("records"), mf.to_dict("records")

    mf_index = {}
    for i, row in enumerate(mf_records):
        key = record_key(row, i, myfranchise=True)
        if key[0] in ("id", "fallback"):
            mf_index.setdefault(key, []).append(i)
    used_mf, pairs = set(), []
    for i, frow in enumerate(ftc_records):
        key = record_key(frow, i)
        candidates = mf_index.get(key, []) if key[0] in ("id", "fallback") else []
        mi = next((j for j in candidates if j not in used_mf), None)
        if mi is not None:
            used_mf.add(mi)
        pairs.append((frow, mf_records[mi] if mi is not None else None))
    pairs.extend((None, row) for i, row in enumerate(mf_records) if i not in used_mf)

    rows = []
    for frow, mrow in pairs:
        row = dict(frow or {})
        if mrow:
            for col, mv in mrow.items():
                fv = str(row.get(col, "") or "").strip()
                mv = str(mv or "").strip()
                if not fv:
                    row[col] = mv
                elif mv and clean(fv) != clean(mv):
                    row[f"{col}(마이프차)"] = mv
        row["출처"] = "공정위만" if frow and not mrow else "마이프차만" if mrow and not frow else "공정위+마이프차"
        rows.append(row)
    return pd.DataFrame(rows).fillna("")


def upload_sheet(df, url):
    from dotenv import load_dotenv
    load_dotenv()
    from sync_sheet import open_gsheet
    import gspread
    sh, _ = open_gsheet(url)
    title = "통합"
    try:
        ws = sh.worksheet(title)
        old = ws.get_all_values()
        old_cols = old[0] if old else []
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=max(2, len(df) + 1), cols=max(1, len(df.columns)))
        old_cols = []
    cols = list(dict.fromkeys([*(c for c in old_cols if c), *df.columns]))
    ws.resize(rows=max(2, len(df) + 1), cols=max(1, len(cols)))
    ws.clear()
    values = [cols]
    for row in df.to_dict("records"):
        values.append([str(row.get(c, "") or "") for c in cols])
    for start in range(0, len(values), 5000):
        ws.update(values[start:start + 5000], f"A{start + 1}", value_input_option="RAW")
    sh.batch_update({"requests": [{"updateSheetProperties": {
        "properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
        "fields": "gridProperties.frozenRowCount"}}]})
    print(f"구글 시트 '{title}' 탭에 {len(df):,}행 기록 완료")


def main():
    ap = argparse.ArgumentParser(description="준비된 ftc.csv와 myfranchise.csv를 통합")
    ap.add_argument("--ftc", default=os.path.join(config.OUTPUT_DIR, "ftc.csv"), help="공정위 입력 CSV")
    ap.add_argument("--myfranchise", help="마이프차 CSV 입력 (기본 output/myfranchise.csv)")
    ap.add_argument("--apply", action="store_true", help="구글 시트의 '통합' 탭만 갱신")
    ap.add_argument("--url", default=config.GSHEET_SALES_URL, help="통합 탭이 있는 스프레드시트 URL")
    args = ap.parse_args()
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    ftc, mf_path = read_csv(args.ftc), args.myfranchise or os.path.join(config.OUTPUT_DIR, "myfranchise.csv")
    mf = read_csv(mf_path)
    result = build(ftc, mf)
    stamp = dt.datetime.now()
    out = Path(config.OUTPUT_DIR)
    result.to_csv(out / "통합.csv", index=False, encoding="utf-8-sig")
    monthly = out / f"{stamp:%y}년 {stamp.month}월"
    monthly.mkdir(parents=True, exist_ok=True)
    result.to_excel(monthly / "통합.xlsx", index=False)
    print(f"공정위 {len(ftc):,}행 ({args.ftc}), 마이프차 {len(mf):,}행 ({mf_path}) → 통합 {len(result):,}행")
    print(f"CSV: {out / '통합.csv'} / 월별 엑셀: {monthly / '통합.xlsx'}")
    if args.apply:
        upload_sheet(result, args.url)


if __name__ == "__main__":
    main()
