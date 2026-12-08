"""
'통합' 탭의 리드 점수·경쟁사·담당자 칸을 만든다 (export_integrated.py 가 통합 탭을 만들 때 불러 씀)

  python export_integrated.py                              # 미리보기: output/통합.csv 만 만들고 시트는 안 바꿈
  python export_integrated.py --sales-xlsx 영업시트.xlsx    # 미리보기, 담당자를 내려받은 엑셀에서 읽음 (서비스 계정 키 없어도 됨)
  python export_integrated.py --check-homepages --apply    # run_all.sh 9단계: 통합 탭을 새로 쓸 때 점수까지 같이 씀

붙는 칸 (자리는 export_integrated.PLACE_AFTER)
  '마이프차' 칸 바로 뒤      리드점수 · 점수근거 · 경쟁사
  '대표전화번호' 칸 바로 뒤  담당자 · 직책 · 부서 · 담당자연락처 · 담당자 출처
  통합 탭 줄 순서: 리드점수 높은 순, '대상 아님' 줄은 맨 아래

담당자 (이메일은 저장·기입하지 않는다: 정보통신망법 제50조의2, 팀 규칙)
  ① '0. 영업 시트' 브랜드관리번호 → ② 영업 시트에 브랜드관리번호가 없으면 사업자번호(본부 단위)
  → ③ '0-1. 마이프차 영업시트' 브랜드관리번호·마이프차 브랜드ID. '0-2' 탭은 읽지 않는다
  담당자 칸은 시트에만 쓰고 output 파일(통합.csv·월별 엑셀)에는 남기지 않는다 (Actions 결과물로 올라가므로)

점수 기준 (최고 10점)
  1) 직급 0~5   대표·임원 5 / 본부장급·Director 4 / 팀장·부장·차장·카페디렉터 3 / 과장·책임·SV·점포담당 2 /
                대리·주임·사원 1 / 없음 0. 여러 개 적혀 있으면 높은 쪽
  2) 연락 0~3   담당자 이름 + 담당자연락처 3 / 담당자연락처만 1 / 없음 0 (공정위 대표전화번호는 안 침)
  3) 가맹점 +2  가맹점수 20~100개 (공정위 가맹점수, 없으면 마이프차 가맹점수)
  4) 경쟁사 -2  '경쟁사' 칸에 경쟁사명이 있으면 감점, '-'면 0
  대상 아님     리드점수는 비우고 점수근거에 '대상 아님(사유)': 국세청 폐업자 / 공정위 없음 + 마이프차 중단·종료 /
                가맹점 1,000개 초과

경쟁사 칸: 사용 중이면 경쟁사명(FC다움 / 프담 …), 아니면 '-'
  competitors.csv (저장소에 같이 둠, 공개 홈페이지·보도자료 기준)
    브랜드관리번호가 적힌 줄은 번호로만 짝을 맞춤 (이름이 같은 다른 본부 브랜드에 붙지 않게)
    번호가 없는 줄만 사업자번호 → 브랜드명 → 가맹본부명으로 ((주)·띄어쓰기 무시), '대상 아님' 줄에는 이름으로 안 붙임
    감점 칸이 N인 줄은 '경쟁사명(확인필요)'로 표시만 하고 감점 안 함
  영업 시트에서 감점 빼는 경우
    - 영업단계 '계약완료' / '납품&계산서' → 위솝 고객이라 감점 안 함
    - 샵솔 가입가맹점 1개 이상 → 감점 안 함, 우대도 안 함 (점수근거에 '샵솔 가입가맹점 N개'만 남김)
"""
import os
import re

import pandas as pd

import config

SALES_TAB = "0.(영업현황) 영업 시트"
MF_TAB = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
SALES_HEADER_ROWS = (2, 3, 4)   # 영업 시트 머리글 행 (sync_sheet.HEADER_ROWS 와 같음)

CONTACT_COLS = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처"]
COMPETITOR_COL = "경쟁사"
SCORE_COLS = ["리드점수", "점수근거"]
LEAD_COLS = SCORE_COLS + [COMPETITOR_COL]
COMPETITOR_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "competitors.csv")
NOT_TARGET = "대상 아님"

# (점수, 한글 직책, 영어 직책) — 위에서부터 찾고, 처음 걸린 점수를 쓴다 (본부장이 부장보다 먼저)
RANKS = [
    (5, ["대표", "부대표", "이사", "상무", "전무", "부사장", "사장", "회장"], ["CEO", "COO", "CFO", "CTO", "FOUNDER"]),
    (4, ["본부장", "사업부장", "실장"], ["DIRECTOR"]),
    (3, ["팀장", "부장", "차장", "파트장", "총괄MD", "카페디렉터"], []),
    (2, ["과장", "책임", "선임", "매니저", "슈퍼바이저", "슈퍼바이져", "프로", "점포담당"], ["SV", "MANAGER"]),
    (1, ["대리", "주임", "사원"], []),
]
STORE_TARGET = (20, 100)
STORE_TOO_MANY = 1000
MF_STOPPED = ("중단", "종료")


def clean(v):
    return "".join(str(v or "").split())


def _keys():
    from export_integrated import biz, brand_key, clean as name_key
    return biz, brand_key, name_key


def rank_score(title):
    """직책 글자 → (점수, 걸린 말). 한글 직책은 바로 뒤에 한글이 오면 안 걸림('님'은 예외)
    예: '대표번호'·'프로모션팀'은 안 걸리고, '대표이사'는 '이사'로 5점"""
    t = str(title or "").strip()
    if not t:
        return 0, ""
    up = t.upper()
    for score, ko, en in RANKS:
        hit = next((k for k in ko if re.search(rf"{re.escape(k)}(?![가-힣]|$)|{re.escape(k)}(?=님|대우|급|$)", t)), None) or \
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


def read_contacts(values, header_rows, source_label, key_cols, biz_col=None):
    """{열쇠: {담당자, 직책, 부서, 담당자연락처, 담당자 출처}} — 담당자나 연락처가 있는 줄만
    열쇠: 브랜드관리번호 → '2014-1209' / 마이프차 브랜드ID → 'mf:123' /
          브랜드관리번호가 없는 줄의 사업자번호 → 'biz:1234567890' (biz_col 을 준 경우)"""
    biz, brand_key, _ = _keys()
    want = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처", *key_cols, *([biz_col] if biz_col else [])]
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
        keys = []
        for kc in key_cols:
            raw = get(r, kc)
            keys.append(brand_key(raw) if kc == "브랜드관리번호" else (f"mf:{raw}" if raw else ""))
        if biz_col and not any(keys) and biz(get(r, biz_col)):
            keys = [f"biz:{biz(get(r, biz_col))}"]
            rec = {**rec, "담당자 출처": f"{rec['담당자 출처']}(사업자번호로 연결)"}
        for key in keys:
            if key and key not in out:          # 같은 브랜드가 여러 줄이면 먼저 나온 줄
                out[key] = rec
    return out


CUSTOMER_STAGES = {"계약완료", "납품&계산서"}


def read_sales_flags(values, header_rows=SALES_HEADER_ROWS):
    """영업 시트 → {열쇠: {'고객': 영업단계가 계약완료/납품, '샵솔': 샵솔 가입가맹점 수}}
    열쇠는 브랜드관리번호, 없으면 'biz:사업자번호'"""
    biz, brand_key, _ = _keys()
    col = find_cols(values, header_rows, ["브랜드관리번호", "사업자번호", "영업단계", "샵솔 가입가맹점(수)"])
    if "브랜드관리번호" not in col:
        print("  [경고] 영업 시트: 브랜드관리번호 칸을 못 찾아 고객·샵솔 표시를 건너뜀")
        return {}
    get = lambda r, n: str(r[col[n]]).strip() if n in col and col[n] < len(r) else ""
    out = {}
    for r in values[max(header_rows):]:
        key = brand_key(get(r, "브랜드관리번호")) or (f"biz:{biz(get(r, '사업자번호'))}" if biz(get(r, "사업자번호")) else "")
        if not key:
            continue
        f = out.setdefault(key, {"고객": False, "샵솔": 0})
        f["고객"] = f["고객"] or clean(get(r, "영업단계")) in {clean(x) for x in CUSTOMER_STAGES}
        f["샵솔"] = max(f["샵솔"], to_int(get(r, "샵솔 가입가맹점(수)")) or 0)
    return out


def xlsx_values(path, tab):
    """내려받은 엑셀에서 탭 하나를 구글 시트 get_all_values() 와 같은 모양(글자 2차원 목록)으로"""
    df = pd.read_excel(path, sheet_name=tab, header=None, dtype=str).fillna("")
    return df.values.tolist()


def load_lead_inputs(url=None, sales_xlsx=None, required=False):
    """영업 시트·0-1 탭 → (영업 시트 담당자, 0-1 담당자, 고객·샵솔 표시)
    sales_xlsx 가 있으면 그 엑셀에서, 없으면 구글 시트에서 읽는다.
    시트를 못 열면: required(--apply)면 멈추고, 미리보기면 담당자 없이 점수만 낸다."""
    try:
        if sales_xlsx:
            sales, mf = xlsx_values(sales_xlsx, SALES_TAB), xlsx_values(sales_xlsx, MF_TAB)
        else:
            from dotenv import load_dotenv
            load_dotenv()
            from sync_sheet import open_gsheet
            sh, _ = open_gsheet(url)
            sales, mf = sh.worksheet(SALES_TAB).get_all_values(), sh.worksheet(MF_TAB).get_all_values()
    except Exception as e:  # noqa: BLE001 — 미리보기에서는 키가 없어도 돌아가야 함
        if required:
            raise SystemExit(f"영업 시트를 못 읽어 리드 점수를 낼 수 없어요: {e}")
        print(f"  [경고] 영업 시트를 못 읽어 담당자·고객 표시 없이 점수만 냄 ({type(e).__name__})")
        return {}, {}, {}
    sales_contacts = read_contacts(sales, SALES_HEADER_ROWS, "영업 시트", ["브랜드관리번호"], biz_col="사업자번호")
    mf_contacts = read_contacts(mf, (1,), "0-1 마이프차", ["브랜드관리번호", "마이프차 브랜드ID"])
    flags = read_sales_flags(sales)
    print(f"  담당자: 영업 시트 {len(sales_contacts):,}개 열쇠 "
          f"(사업자번호로 연결 {sum(k.startswith('biz:') for k in sales_contacts):,}) / 0-1 {len(mf_contacts):,}개 열쇠")
    print(f"  영업 시트: 위솝 고객 {sum(f['고객'] for f in flags.values()):,}개 / "
          f"샵솔 가입가맹점 있는 곳 {sum(1 for f in flags.values() if f['샵솔']):,}개")
    return sales_contacts, mf_contacts, flags


# ---------------------------------------------------------------------------
# 경쟁사
# ---------------------------------------------------------------------------

def load_competitors(path=COMPETITOR_FILE):
    """competitors.csv → {'rows': 줄 목록, 'num': {브랜드 열쇠: [줄]}, 'name': {(종류, 열쇠): [줄]}}
    브랜드관리번호가 있는 줄은 번호로만, 없는 줄만 사업자번호·브랜드명·가맹본부명으로 찾는다"""
    biz, brand_key, name_key = _keys()
    empty = {"rows": [], "num": {}, "name": {}}
    if not os.path.exists(path):
        print(f"  ({os.path.basename(path)} 없음 → 경쟁사 칸 전부 '-')")
        return empty
    df = pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")
    out = empty
    for r in df.to_dict("records"):
        if not r.get("경쟁사", "").strip():
            continue
        i = len(out["rows"])
        out["rows"].append({**r, "_감점": r.get("감점", "").strip().upper() != "N"})
        num = brand_key(r.get("브랜드관리번호"))
        if num:
            out["num"].setdefault(num, []).append(i)
            continue
        for kind, val in (("biz", biz(r.get("사업자번호"))), ("brand", name_key(r.get("브랜드명"))),
                          ("hq", name_key(r.get("가맹본부")))):
            if val:
                out["name"].setdefault((kind, val), []).append(i)
    print(f"  경쟁사 목록 {len(out['rows']):,}줄 (번호로 찾는 줄 {sum(len(v) for v in out['num'].values()):,})")
    return out


def find_competitor(row, competitors, by_name=True):
    """→ (경쟁사 칸 글자, 감점 여부, 걸린 목록 줄 번호들)"""
    biz, brand_key, name_key = _keys()
    hit = []
    for k in {brand_key(row.get("브랜드관리번호")), brand_key(row.get("공정위 연결키"))} - {""}:
        hit += competitors["num"].get(k, [])
    lookups = [("biz", biz(row.get("사업자등록번호")))]
    if by_name:
        lookups += [("brand", name_key(row.get("브랜드명"))), ("brand", name_key(row.get("브랜드명(마이프차)"))),
                    ("hq", name_key(row.get("가맹본부상호명")))]
    for kind, val in lookups:
        hit += competitors["name"].get((kind, val), []) if val else []
    found = {}
    for i in dict.fromkeys(hit):
        c = competitors["rows"][i]
        found[c["경쟁사"]] = found.get(c["경쟁사"], False) or c["_감점"]
    if not found:
        return "-", False, []
    text = " / ".join(c if pen else f"{c}(확인필요)" for c, pen in found.items())
    return text, any(found.values()), list(dict.fromkeys(hit))


# ---------------------------------------------------------------------------
# 점수
# ---------------------------------------------------------------------------

def store_count(row):
    n = to_int(row.get("가맹점수"))
    return n if n is not None else to_int(row.get("가맹점수(마이프차)"))


def not_target_reasons(row):
    why = []
    if str(row.get("사업자상태", "")).strip() == "폐업자":
        why.append("폐업")
    mf = str(row.get("마이프차", "")).strip()
    if row.get("공정위") == "없음" and any(w in mf for w in MF_STOPPED):
        why.append(f"공정위 없음·마이프차 {mf}")
    stores = store_count(row)
    if stores is not None and stores > STORE_TOO_MANY:
        why.append(f"가맹점 {stores:,}개")
    return why


def score_row(row, contact, flag, comp_text, comp_penalty):
    """→ (리드점수 int 또는 '', 점수근거)"""
    rank, rank_word = rank_score(contact.get("직책", ""))
    name, tel = contact.get("담당자", ""), contact.get("담당자연락처", "")
    if name and tel:
        reach, reach_why = 3, "담당자 이름+연락처"
    elif tel:
        reach, reach_why = 1, "담당자연락처만"
    else:
        reach, reach_why = 0, "담당자연락처 없음"
    stores = store_count(row)
    store = 2 if stores is not None and STORE_TARGET[0] <= stores <= STORE_TARGET[1] else 0
    is_customer, shopsol = flag.get("고객", False), flag.get("샵솔", 0)
    comp = -2 if comp_penalty and not is_customer and not shopsol else 0

    why = [f"직급 {rank_word}({rank})" if rank else "직급 없음(0)", f"{reach_why}({reach})"]
    if store:
        why.append(f"가맹점 {stores:,}개(+2)")
    if comp:
        why.append(f"경쟁사 {comp_text}(-2)")
    elif comp_text not in ("", "-"):
        why.append(f"경쟁사 {comp_text}(감점 안 함)")
    if is_customer:
        why.append("위솝 고객(영업단계)")
    if shopsol:
        why.append(f"샵솔 가입가맹점 {shopsol}개")
    return rank + reach + store + comp, " + ".join(why)


def add_lead_scores(result, sales_contacts, mf_contacts, flags, competitors):
    """통합 표에 담당자·경쟁사·리드점수·점수근거 칸을 붙이고, 리드점수 높은 순(대상 아님은 맨 아래)으로 줄을 정렬"""
    biz, brand_key, _ = _keys()
    attrs = dict(result.attrs)
    recs, used = [], set()
    for row in result.to_dict("records"):
        bkeys = [brand_key(row.get("브랜드관리번호")), brand_key(row.get("공정위 연결키"))]
        mkeys = bkeys + [f"mf:{row.get('브랜드ID')}" if str(row.get("브랜드ID", "")).strip() else ""]
        bz = biz(row.get("사업자등록번호"))
        biz_key = f"biz:{bz}" if bz else ""
        contact = next((sales_contacts[k] for k in bkeys + [biz_key] if k and k in sales_contacts), None) or \
                  next((mf_contacts[k] for k in mkeys if k and k in mf_contacts), {})
        flag = next((flags[k] for k in bkeys + [biz_key] if k and k in flags), {})
        reasons = not_target_reasons(row)
        comp_text, comp_pen, hit = find_competitor(row, competitors, by_name=not reasons)
        used.update(hit)
        if reasons:
            score, why = "", f"{NOT_TARGET}({', '.join(reasons)})"
        else:
            score, why = score_row(row, contact, flag, comp_text, comp_pen)
        recs.append({**{c: contact.get(c, "") for c in CONTACT_COLS},
                     "리드점수": score, "점수근거": why, COMPETITOR_COL: comp_text})
    add = pd.DataFrame(recs, index=result.index, dtype=object)
    out = pd.concat([result.drop(columns=[c for c in add.columns if c in result.columns]), add], axis=1)
    target = out["리드점수"] != ""
    order = sorted(range(len(out)), key=lambda i: (not target.iat[i], -(out["리드점수"].iat[i] if target.iat[i] else 0)))
    from export_integrated import arrange_columns
    out = out.iloc[order].reset_index(drop=True)
    out = out[arrange_columns(out.columns)]
    groups = attrs.get("column_groups", {})
    attrs["column_groups"] = {**groups, "ftc": [*groups.get("ftc", []), *LEAD_COLS, *CONTACT_COLS]}
    attrs["unmatched_competitors"] = [r for i, r in enumerate(competitors["rows"]) if i not in used]
    out.attrs.update(attrs)
    return out


def print_lead_summary(df):
    """미리보기용 요약: 구간별 결과 + 통합에 안 붙은 경쟁사 목록"""
    target = df["리드점수"] != ""
    mf = df.get("마이프차", pd.Series([""] * len(df))).astype(str)
    segments = [
        ("공정위 있음", (df["공정위"] == "있음") & target),
        ("공정위 없음·마이프차 진행중", (df["공정위"] == "없음") & (mf == "진행중") & target),
        ("대상 아님 - 폐업", df["점수근거"].str.contains(r"대상 아님\(.*폐업", regex=True)),
        ("대상 아님 - 마이프차 중단·종료", df["점수근거"].str.contains("마이프차 ", regex=False) & ~target),
        ("대상 아님 - 가맹점 1,000개 초과", df["점수근거"].str.contains(r"대상 아님\(.*가맹점", regex=True)),
        ("대상 아님 전체", ~target),
    ]
    print(f"\n리드 점수: 통합 {len(df):,}줄 / 점수 낸 줄 {int(target.sum()):,} / 대상 아님 {int((~target).sum()):,}")
    for name, m in segments:
        part = df[m]
        scored = pd.to_numeric(part["리드점수"], errors="coerce").dropna()
        dist = scored.astype(int).value_counts().sort_index(ascending=False).to_dict()
        print(f"  [{name}] {len(part):,}줄 · 담당자 이름 {int((part['담당자'] != '').sum()):,} · "
              f"담당자연락처 {int((part['담당자연락처'] != '').sum()):,} · "
              f"경쟁사 표시 {int((part[COMPETITOR_COL] != '-').sum()):,}" + (f" · 점수 {dist}" if dist else ""))
    print(f"  경쟁사 칸: {df[COMPETITOR_COL].value_counts().to_dict()}")
    top = df[target].head(5)
    for _, r in top.iterrows():
        print(f"    상위 예) {r.get('브랜드명', '')} {r['리드점수']}점 = {r['점수근거']}")
    miss = df.attrs.get("unmatched_competitors", [])
    print(f"  통합에 안 붙은 경쟁사 목록 줄 {len(miss)}개:")
    for r in miss:
        print(f"    - {r.get('경쟁사')} | {r.get('브랜드명') or r.get('가맹본부')} | {r.get('비고', '')}")
