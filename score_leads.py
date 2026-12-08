"""
'통합' 탭에 담당자 정보 + 리드 점수 칸을 붙인다 (12/8 지은님 OK, 기준 초안은 슬랙 12/8 공유본)

  python score_leads.py                       # 미리보기: 구글 시트를 읽어 점수 분포만 출력, 시트는 안 바꿈
  python score_leads.py --xlsx 영업시트.xlsx    # 미리보기: 시트를 엑셀로 내려받은 파일로 (서비스 계정 키 없어도 됨)
  python score_leads.py --apply               # '통합' 탭 맨 오른쪽에 아래 칸을 쓰거나 덮어씀 (기존 칸은 안 건드림)
                                              # CONTRIBUTING: --apply 는 main에 머지된 코드로만

지은님 통합 탭 규칙(12/4)을 따른다: '통합' 탭에만 씀 / 새 칸은 맨 뒤 / 두 번 돌려도 같은 칸에 덮어써서 칸·줄이 늘지 않음

순서: run_all.sh 9단계(export_integrated.py, 통합 탭을 새로 씀) 다음에 실행해야 한다.

붙이는 칸
  담당자 · 직책 · 부서 · 담당자연락처 · 담당자 출처   ← ① '0. 영업 시트' → 없으면 ② '0-1. 마이프차 영업시트'
  직급점수 · 연락점수 · 가맹점점수 · 경쟁사점수 · 리드점수 · 점수근거
  (이메일은 저장·기입하지 않는다: 정보통신망법 제50조의2, 팀 규칙)

짝 맞추는 열쇠
  공정위 줄: 브랜드관리번호 (export_integrated.brand_key 로 형식 통일, 예: BRD_20141209 → 2014-1209)
  마이프차만 있는 줄: 공정위 연결키 → 없으면 마이프차 브랜드ID

점수 기준 (최고 10점)
  1) 직급 0~5   대표·임원 5 / 본부장급 4 / 팀장·부장·차장 3 / 과장·책임·SV 2 / 대리·주임·사원 1 / 없음 0
                여러 개 적혀 있으면 높은 쪽
  2) 연락 0~3   담당자 이름 + 담당자연락처 3 / 연락처만(담당자연락처 또는 공정위 대표전화번호) 1 / 없음 0
  3) 가맹점 ±2  가맹점수 20~100개 +2 / 1,000개 초과 -2 (공정위 가맹점수, 없으면 마이프차 가맹점수)
  4) 경쟁사 -2  '경쟁사 사용' 칸에 값이 있는 줄만 감점 (지금은 그런 칸이 없어서 전부 0)
"""
import argparse
import os
import re

import pandas as pd
from dotenv import load_dotenv

import config
from export_integrated import brand_key

MERGED_TAB = "통합"
SALES_TAB = "0.(영업현황) 영업 시트"
MF_TAB = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
SALES_HEADER_ROWS = (2, 3, 4)   # 영업 시트 머리글 행 (sync_sheet.HEADER_ROWS 와 같음)

CONTACT_COLS = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처"]
SCORE_COLS = ["직급점수", "연락점수", "가맹점점수", "경쟁사점수", "리드점수", "점수근거"]
NEW_COLS = CONTACT_COLS + SCORE_COLS

# (점수, 한글 직책, 영어 직책) — 위에서부터 찾고, 처음 걸린 점수를 쓴다 (본부장이 부장보다 먼저)
RANKS = [
    (5, ["대표", "부대표", "이사", "상무", "전무", "부사장", "사장", "회장"], ["CEO", "COO", "CFO", "CTO", "DIRECTOR", "FOUNDER"]),
    (4, ["본부장", "사업부장", "실장"], []),
    (3, ["팀장", "부장", "차장", "파트장", "총괄MD"], []),
    (2, ["과장", "책임", "선임", "매니저", "슈퍼바이저", "슈퍼바이져", "프로"], ["SV", "MANAGER"]),
    (1, ["대리", "주임", "사원"], []),
]
STORE_TARGET = (20, 100)
STORE_TOO_MANY = 1000
COMPETITOR_COLS = ["경쟁사 사용"]   # 나중에 경쟁사 사용 칸이 생기면 여기 이름만 맞추면 된다


def clean(v):
    return "".join(str(v or "").split())


def rank_score(title):
    t = str(title or "").strip()
    if not t:
        return 0, ""
    up = t.upper()
    for score, ko, en in RANKS:
        hit = next((k for k in ko if k in t), None) or \
              next((k for k in en if re.search(rf"(?<![A-Z]){k}(?![A-Z])", up)), None)
        if hit:
            return score, hit
    return 0, ""


def to_int(v):
    s = re.sub(r"[^\d]", "", str(v or ""))
    return int(s) if s else None


# ---------------------------------------------------------------------------
# 시트 읽기
# ---------------------------------------------------------------------------

def find_cols(values, header_rows, wanted):
    """머리글 행들에서 이름으로 열 번호 찾기 (줄바꿈·공백 무시, 먼저 나온 것)"""
    out = {}
    for hr in header_rows:
        for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
            name = clean(v)
            for w in wanted:
                if name == clean(w) and w not in out:
                    out[w] = ci
    return out


def read_contacts(values, header_rows, source_label, key_cols):
    """{열쇠: {담당자, 직책, 부서, 담당자연락처, 담당자 출처}} — 담당자나 연락처가 있는 줄만"""
    want = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처", *key_cols]
    col = find_cols(values, header_rows, want)
    missing = [w for w in ["담당자", "담당자연락처"] + key_cols[:1] if w not in col]
    if missing:
        print(f"  [경고] {source_label}: 칸을 못 찾음 {missing}")
        return {}
    get = lambda r, n: str(r[col[n]]).strip() if n in col and col[n] < len(r) else ""
    out = {}
    for r in values[max(header_rows):]:
        rec = {c: get(r, c) for c in CONTACT_COLS[:4]}
        if not (rec["담당자"] or rec["담당자연락처"]):
            continue
        rec["담당자 출처"] = get(r, "담당자 출처") or source_label
        for kc in key_cols:
            raw = get(r, kc)
            key = brand_key(raw) if kc == "브랜드관리번호" else (f"mf:{raw}" if raw else "")
            if key and key not in out:          # 같은 브랜드가 여러 줄이면 먼저 나온 줄
                out[key] = rec
    return out


# ---------------------------------------------------------------------------
# 점수
# ---------------------------------------------------------------------------

def score_row(row, contact):
    name, tel = contact.get("담당자", ""), contact.get("담당자연락처", "")
    rank, rank_word = rank_score(contact.get("직책", ""))

    if name and tel:
        reach, reach_why = 3, "담당자 이름+연락처"
    elif tel or row.get("대표전화번호", "").strip():
        reach, reach_why = 1, "연락처만(창구)"
    else:
        reach, reach_why = 0, "연락처 없음"

    stores = to_int(row.get("가맹점수")) if to_int(row.get("가맹점수")) is not None else to_int(row.get("가맹점수(마이프차)"))
    if stores is not None and STORE_TARGET[0] <= stores <= STORE_TARGET[1]:
        store = 2
    elif stores is not None and stores > STORE_TOO_MANY:
        store = -2
    else:
        store = 0

    comp = -2 if any(str(row.get(c, "")).strip() for c in COMPETITOR_COLS) else 0

    why = [f"직급 {rank_word}({rank})" if rank else "직급 없음(0)", f"{reach_why}({reach})"]
    if store:
        why.append(f"가맹점 {stores:,}개({store:+d})")
    if comp:
        why.append("경쟁사 사용(-2)")
    return {"직급점수": rank, "연락점수": reach, "가맹점점수": store, "경쟁사점수": comp,
            "리드점수": rank + reach + store + comp, "점수근거": " + ".join(why)}


def build(merged_values, contacts_by_key):
    header, rows = merged_values[0], merged_values[1:]
    idx = {h: i for i, h in enumerate(header)}
    get = lambda r, n: str(r[idx[n]]).strip() if n in idx and idx[n] < len(r) else ""
    need = ["가맹점수", "가맹점수(마이프차)", "대표전화번호", "브랜드관리번호", "공정위 연결키", "브랜드ID", *COMPETITOR_COLS]
    out = []
    for r in rows:
        row = {n: get(r, n) for n in need}
        keys = [brand_key(row["브랜드관리번호"]), brand_key(row["공정위 연결키"]),
                f"mf:{row['브랜드ID']}" if row["브랜드ID"] else ""]
        contact = next((contacts_by_key[k] for k in keys if k and k in contacts_by_key), {})
        rec = {c: contact.get(c, "") for c in CONTACT_COLS}
        rec.update(score_row(row, contact))
        out.append(rec)
    return pd.DataFrame(out, columns=NEW_COLS)


# ---------------------------------------------------------------------------
# 시트 쓰기: 통합 탭 맨 오른쪽 (이미 있으면 그 칸에 덮어씀)
# ---------------------------------------------------------------------------

def write_columns(ws, header, df):
    from gspread.utils import rowcol_to_a1
    start = header.index(NEW_COLS[0]) if NEW_COLS[0] in header else len(header)
    if header[start:start + len(NEW_COLS)] not in ([], NEW_COLS):
        raise SystemExit(f"'{MERGED_TAB}' 탭 {start + 1}번째 칸부터 예상과 다른 칸이 있어 멈춤: "
                         f"{header[start:start + len(NEW_COLS)]}")
    need_cols = start + len(NEW_COLS)
    if ws.col_count < need_cols:
        ws.add_cols(need_cols - ws.col_count)
    values = [NEW_COLS] + df.astype(str).values.tolist()
    for i in range(0, len(values), 5000):
        a1 = rowcol_to_a1(i + 1, start + 1)
        ws.update(values[i:i + 5000], a1, value_input_option="RAW")
    print(f"'{MERGED_TAB}' 탭 {rowcol_to_a1(1, start + 1)[:-1]}열부터 {len(NEW_COLS)}칸 × {len(df):,}행 기록")


def xlsx_values(path, tab):
    """내려받은 엑셀에서 탭 하나를 구글 시트 get_all_values() 와 같은 모양(글자 2차원 목록)으로"""
    df = pd.read_excel(path, sheet_name=tab, header=None, dtype=str).fillna("")
    return df.values.tolist()


def main():
    ap = argparse.ArgumentParser(description="통합 탭에 담당자 정보 + 리드 점수 붙이기")
    ap.add_argument("--apply", action="store_true", help="구글 시트 '통합' 탭에 기록 (없으면 미리보기)")
    ap.add_argument("--xlsx", help="구글 시트 대신 내려받은 엑셀로 미리보기 (--apply 와 같이 못 씀)")
    ap.add_argument("--url", default=config.GSHEET_SALES_URL)
    args = ap.parse_args()
    if args.xlsx and args.apply:
        raise SystemExit("--xlsx 는 미리보기 전용이에요. --apply 는 구글 시트에서만")
    load_dotenv()

    print("시트 읽는 중…", flush=True)
    if args.xlsx:
        ws = None
        merged, sales, mf = (xlsx_values(args.xlsx, t) for t in (MERGED_TAB, SALES_TAB, MF_TAB))
    else:
        from sync_sheet import open_gsheet
        sh, _ = open_gsheet(args.url)
        ws = sh.worksheet(MERGED_TAB)
        merged = ws.get_all_values()
        sales = sh.worksheet(SALES_TAB).get_all_values()
        mf = sh.worksheet(MF_TAB).get_all_values()

    contacts = read_contacts(sales, SALES_HEADER_ROWS, "영업 시트", ["브랜드관리번호"])
    for k, v in read_contacts(mf, (1,), "0-1 마이프차", ["브랜드관리번호", "마이프차 브랜드ID"]).items():
        contacts.setdefault(k, v)                 # 영업 시트 값이 먼저
    print(f"  담당자 정보: 영업 시트+0-1 합쳐 {len(contacts):,}개 열쇠")

    df = build(merged, contacts)
    print(f"\n통합 {len(df):,}행")
    print(f"  담당자 붙은 줄 {int((df['담당자'] != '').sum()):,} / 직책 있는 줄 {int((df['직책'] != '').sum()):,}")
    for c in ["직급점수", "연락점수", "가맹점점수", "경쟁사점수", "리드점수"]:
        print(f"  {c}: {df[c].value_counts().sort_index().to_dict()}")

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    out = os.path.join(config.OUTPUT_DIR, "리드점수.csv")
    keep = [c for c in ["브랜드관리번호", "브랜드ID", "브랜드명", "가맹본부상호명"] if c in merged[0]]
    base = pd.DataFrame([[r[merged[0].index(c)] if merged[0].index(c) < len(r) else "" for c in keep]
                         for r in merged[1:]], columns=keep)
    pd.concat([base, df[SCORE_COLS]], axis=1).to_csv(out, index=False, encoding="utf-8-sig")  # 연락처는 파일에 안 남김
    print(f"\n→ {out} (점수만, 담당자 연락처는 빼고 저장)")

    if args.apply:
        write_columns(ws, merged[0], df)
    else:
        print("미리보기만 했어요. 시트에 쓰려면 --apply")


if __name__ == "__main__":
    main()
