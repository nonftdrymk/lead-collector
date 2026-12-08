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
  4) 경쟁사 -2  '경쟁사' 칸에 경쟁사명이 있으면 감점, '-'면 0

경쟁사 칸 (12/8 지은님): 사용 중이면 경쟁사명(FC다움 / 프담 …), 아니면 '-'
  competitors.csv (저장소에 같이 둠, 공개 보도자료·홈페이지 기준)에서 찾는다
    칸: 경쟁사, 브랜드명, 가맹본부, 사업자번호, 출처
    사업자번호가 있으면 사업자번호로, 없으면 브랜드명 → 가맹본부명으로 짝을 맞춤 ((주)·띄어쓰기 무시)
    감점 칸이 N인 줄(위솝 고객이기도 하거나 본부 단위 근거만 있는 곳)은 '경쟁사명(확인필요)'로 표시만 하고 감점 안 함
  영업 시트에서 자동으로 감점 빼는 경우 (12/8 라온 정리)
    - 영업단계가 '계약완료' / '납품&계산서' → 위솝 고객이라 감점 안 함
    - 샵솔 가입가맹점이 1개 이상 → 감점 안 함, 우대도 안 함 (점수근거에 '샵솔 가입가맹점 N개'만 남김)
  목록에 없는 곳은 '-' (= 사용 확인 안 됨)
"""
import argparse
import os
import re

import pandas as pd
from dotenv import load_dotenv

import config
from export_integrated import biz, brand_key, clean as name_key

MERGED_TAB = "통합"
SALES_TAB = "0.(영업현황) 영업 시트"
MF_TAB = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
SALES_HEADER_ROWS = (2, 3, 4)   # 영업 시트 머리글 행 (sync_sheet.HEADER_ROWS 와 같음)

CONTACT_COLS = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처"]
COMPETITOR_COL = "경쟁사"
SCORE_COLS = ["직급점수", "연락점수", "가맹점점수", "경쟁사점수", "리드점수", "점수근거"]
NEW_COLS = CONTACT_COLS + [COMPETITOR_COL] + SCORE_COLS
COMPETITOR_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "competitors.csv")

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


CUSTOMER_STAGES = {"계약완료", "납품&계산서"}


def read_sales_flags(values, header_rows=SALES_HEADER_ROWS):
    """영업 시트 → {브랜드 열쇠: {'고객': 영업단계가 계약완료/납품, '샵솔': 샵솔 가입가맹점 수}}"""
    col = find_cols(values, header_rows, ["브랜드관리번호", "영업단계", "샵솔 가입가맹점(수)"])
    if "브랜드관리번호" not in col:
        print("  [경고] 영업 시트: 브랜드관리번호 칸을 못 찾아 고객·샵솔 표시를 건너뜀")
        return {}
    get = lambda r, n: str(r[col[n]]).strip() if n in col and col[n] < len(r) else ""
    out = {}
    for r in values[max(header_rows):]:
        key = brand_key(get(r, "브랜드관리번호"))
        if not key:
            continue
        f = out.setdefault(key, {"고객": False, "샵솔": 0})
        f["고객"] = f["고객"] or clean(get(r, "영업단계")) in {clean(x) for x in CUSTOMER_STAGES}
        f["샵솔"] = max(f["샵솔"], to_int(get(r, "샵솔 가입가맹점(수)")) or 0)
    return out


# ---------------------------------------------------------------------------
# 점수
# ---------------------------------------------------------------------------

def load_competitors(path=COMPETITOR_FILE):
    """competitors.csv → {('biz'|'brand'|'hq', 열쇠): {경쟁사명: 감점여부}}. 파일이 없으면 빈 dict
    감점 칸이 N이면 경쟁사 칸에 '경쟁사명(확인필요)'로만 표시하고 점수는 깎지 않는다 (예: 위솝 고객이기도 한 본부)"""
    if not os.path.exists(path):
        print(f"  ({os.path.basename(path)} 없음 → 경쟁사 칸 전부 '-')")
        return {}
    df = pd.read_csv(path, dtype=str).fillna("")
    out = {}
    for r in df.to_dict("records"):
        comp = r.get("경쟁사", "").strip()
        if not comp:
            continue
        penalize = r.get("감점", "").strip().upper() != "N"
        for kind, val in (("biz", biz(r.get("사업자번호"))), ("brand", name_key(r.get("브랜드명"))),
                          ("hq", name_key(r.get("가맹본부")))):
            if val:
                found = out.setdefault((kind, val), {})
                found[comp] = found.get(comp, False) or penalize
    print(f"  경쟁사 목록 {len(df):,}줄 읽음 ({os.path.basename(path)})")
    return out


def find_competitor(row, competitors):
    """→ (경쟁사 칸에 쓸 글자, 감점 여부). 브랜드·사업자번호·본부 어디서 걸리든 모두 모은다"""
    found = {}
    for kind, val in (("biz", biz(row.get("사업자등록번호"))), ("brand", name_key(row.get("브랜드명"))),
                      ("brand", name_key(row.get("브랜드명(마이프차)"))), ("hq", name_key(row.get("가맹본부상호명")))):
        for comp, pen in competitors.get((kind, val), {}).items() if val else ():
            found[comp] = found.get(comp, False) or pen
    if not found:
        return "-", False
    text = " / ".join(c if pen else f"{c}(확인필요)" for c, pen in found.items())
    return text, any(found.values())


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

    comp_name = row.get(COMPETITOR_COL, "-")
    is_customer, shopsol = row.get("_위솝고객", False), row.get("_샵솔", 0)
    comp = -2 if row.get("_경쟁사감점") and not is_customer and not shopsol else 0

    why = [f"직급 {rank_word}({rank})" if rank else "직급 없음(0)", f"{reach_why}({reach})"]
    if store:
        why.append(f"가맹점 {stores:,}개({store:+d})")
    if comp:
        why.append(f"경쟁사 {comp_name}(-2)")
    elif comp_name not in ("", "-"):
        why.append(f"경쟁사 {comp_name}(감점 안 함)")
    if is_customer:
        why.append("위솝 고객(영업단계)")
    if shopsol:
        why.append(f"샵솔 가입가맹점 {shopsol}개")
    return {"직급점수": rank, "연락점수": reach, "가맹점점수": store, "경쟁사점수": comp,
            "리드점수": rank + reach + store + comp, "점수근거": " + ".join(why)}


def build(merged_values, contacts_by_key, competitors=None, sales_flags=None):
    header, rows = merged_values[0], merged_values[1:]
    idx = {h: i for i, h in enumerate(header)}
    get = lambda r, n: str(r[idx[n]]).strip() if n in idx and idx[n] < len(r) else ""
    need = ["가맹점수", "가맹점수(마이프차)", "대표전화번호", "브랜드관리번호", "공정위 연결키", "브랜드ID",
            "사업자등록번호", "브랜드명", "브랜드명(마이프차)", "가맹본부상호명"]
    out = []
    for r in rows:
        row = {n: get(r, n) for n in need}
        keys = [brand_key(row["브랜드관리번호"]), brand_key(row["공정위 연결키"]),
                f"mf:{row['브랜드ID']}" if row["브랜드ID"] else ""]
        contact = next((contacts_by_key[k] for k in keys if k and k in contacts_by_key), {})
        row[COMPETITOR_COL], row["_경쟁사감점"] = find_competitor(row, competitors or {})
        flag = next(((sales_flags or {})[k] for k in keys if k and k in (sales_flags or {})), {})
        row["_위솝고객"], row["_샵솔"] = flag.get("고객", False), flag.get("샵솔", 0)
        rec = {c: contact.get(c, "") for c in CONTACT_COLS}
        rec[COMPETITOR_COL] = row[COMPETITOR_COL]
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

    flags = read_sales_flags(sales)
    print(f"  영업 시트: 위솝 고객 {sum(f['고객'] for f in flags.values()):,}개 / "
          f"샵솔 가입가맹점 있는 브랜드 {sum(1 for f in flags.values() if f['샵솔']):,}개")
    df = build(merged, contacts, load_competitors(), flags)
    print(f"\n통합 {len(df):,}행")
    print(f"  담당자 붙은 줄 {int((df['담당자'] != '').sum()):,} / 직책 있는 줄 {int((df['직책'] != '').sum()):,}")
    print(f"  경쟁사: {df[COMPETITOR_COL].value_counts().to_dict()}")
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
