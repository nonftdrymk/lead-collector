"""
'통합' 탭의 리드 점수(v2)·경쟁사·담당자 칸을 만든다 (export_integrated.py 가 통합 탭을 만들 때 불러 씀)

  py export_integrated.py --sales-xlsx 영업시트.xlsx    # 미리보기: output/통합.csv 만 만들고 시트는 안 바꿈
  py export_integrated.py --check-homepages --apply    # run_all.sh 9단계: 통합 탭을 새로 쓸 때 점수까지 같이 씀

점수 규칙은 코드에 적지 않고 시트 탭 3개에 적는다 (영업 시트와 같은 스프레드시트, 실행할 때마다 읽음)
  '스코어링 기준'  그룹 | 그룹 배점 | No | 지표 | 참조 | 조건종류 | 조건 | 점수 | 설명
                   참조 = 통합 탭 칸 이름, 코드가 계산하는 값은 [대괄호] (COMPUTED 참고)
                   조건종류 5가지: 구간(20~100, 3~, ~12, 양 끝 포함) / 목록(쉼표, 하나와 같으면) /
                                  포함(쉼표, 단어가 들어 있으면, 영어 대소문자 무시) / 있음 / 직책표
                   같은 No에 줄이 여러 개면 위에서부터 보고 처음 걸린 줄 점수만. 아무것도 안 걸리면 0
  '직책 점수'      직책(쉼표로 여러 개) | 점수 | 계열 | 비고. 여러 개 걸리면 가장 높은 점수.
                   한글 직책 바로 뒤에 다른 한글이 붙으면 안 걸림('님·대우·급'은 예외): 대표번호 ✕, 대표이사 ○(이사)
  '등급 기준'      등급 | 절대점수 이상 | 상대 상위 % 이하
  탭이 하나도 없으면 --apply는 저장소 scoring/*_default.csv 로 탭 3개를 '통합' 탭 바로 오른쪽에 만들고 그 탭을 읽는다.
  이미 있는 탭은 절대 덮어쓰지 않는다(회사가 고친 값 보호). 미리보기는 시트를 바꾸지 않고 기본 기준으로 계산한다.
  탭 내용이 잘못되면(참조 칸 없음, 조건종류 틀림, 숫자 못 읽음, 등급 경계 순서) 탭 이름·줄 번호를 알려주고 멈춘다.
  이번 실행에 쓴 기준은 output/scoring_rules_used.csv 로 남긴다.

붙는 칸 (자리는 export_integrated.PLACE_AFTER)
  '마이프차' 칸 바로 뒤      절대점수 · 절대점수 등급 · 상대점수 · 상대점수 등급 · 점수근거 · 경쟁사
  '대표전화번호' 칸 바로 뒤  담당자 · 직책 · 부서 · 담당자연락처 · 담당자 출처
  절대점수 = 합계를 0~100으로 자른 값(숫자) / 상대점수 = (1 + 나보다 합계가 높은 줄 수) ÷ 점수 대상 줄 수 × 100, 소수 2자리
  점수근거 = 그룹별 소계. 예: 의사결정 15 + 연락 15 + 규모 18 + 업종 10 + 활동성 12 + 관계 -6(경쟁사 프담) = 64
  줄 순서: 합계 높은 순, '대상 아님'은 맨 아래

대상 아님 (점수 4칸 비우고 점수근거에 '대상 아님(사유)', 상대점수 계산에서도 뺌)
  국세청 폐업자 / 국세청 휴업자 / 공정위 없음 + 마이프차 중단·종료 / 가맹점 1,000개 초과

담당자 (이메일은 저장·기입하지 않는다: 정보통신망법 제50조의2, 팀 규칙)
  ① '0. 영업 시트' 브랜드관리번호 → ② 영업 시트에 브랜드관리번호가 없으면 사업자번호(본부 단위)
  → ③ '0-1. 마이프차 영업시트' 브랜드관리번호·마이프차 브랜드ID. '0-2' 탭은 읽지 않는다
  담당자 칸은 시트에만 쓰고 output 파일(통합.csv·월별 엑셀)에는 남기지 않는다 (Actions 결과물로 올라가므로)

경쟁사 칸: 사용 중이면 경쟁사명(FC다움 / 프담 …), 확인 안 된 곳은 '경쟁사명(확인필요)', 아니면 '-'
  competitors.csv: 브랜드관리번호가 적힌 줄은 번호로만, 없는 줄만 사업자번호 → 브랜드명 → 가맹본부명으로 찾음
  [경쟁사 상태] = 사용(감점 Y) / 확인필요(감점 N) / -
  영업 시트: [위솝 고객] = 영업단계 계약완료·납품&계산서 / [샵솔 가입] = 샵솔 가입가맹점 1개 이상
"""
import collections
import datetime as dt
import os
import re

import pandas as pd

import config

SALES_TAB = "0.(영업현황) 영업 시트"
MF_TAB = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
SALES_HEADER_ROWS = (2, 3, 4)   # 영업 시트 머리글 행 (sync_sheet.HEADER_ROWS 와 같음)

CONTACT_COLS = ["담당자", "직책", "부서", "담당자연락처", "담당자 출처"]
COMPETITOR_COL = "경쟁사"
SCORE_COLS = ["절대점수", "절대점수 등급", "상대점수", "상대점수 등급", "점수근거"]
LEAD_COLS = SCORE_COLS + [COMPETITOR_COL]
HERE = os.path.dirname(os.path.abspath(__file__))
COMPETITOR_FILE = os.path.join(HERE, "competitors.csv")
NOT_TARGET = "대상 아님"
STORE_TOO_MANY = 1000
MF_STOPPED = ("중단", "종료")

RULE_TABS = {"rules": "스코어링 기준", "titles": "직책 점수", "grades": "등급 기준"}
RULE_COLS = {"rules": ["그룹", "그룹 배점", "No", "지표", "참조", "조건종류", "조건", "점수", "설명"],
             "titles": ["직책", "점수", "계열", "비고"],
             "grades": ["등급", "절대점수 이상", "상대 상위 % 이하"]}
DEFAULT_RULE_FILES = {"rules": "scoring_rules_default.csv", "titles": "title_scores_default.csv",
                      "grades": "grade_rules_default.csv"}
DEFAULT_RULE_DIR = os.path.join(HERE, "scoring")
KINDS = {"구간", "목록", "포함", "있음", "직책표"}
COMPUTED = ["[담당자=대표자]", "[휴대폰]", "[가맹점수]", "[가맹점 증가율]", "[직영 비중]", "[업력]",
            "[정보공개서 경과]", "[경쟁사 상태]", "[샵솔 가입]", "[위솝 고객]"]


def clean(v):
    return "".join(str(v or "").split())


def _keys():
    from export_integrated import biz, brand_key, clean as name_key
    return biz, brand_key, name_key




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


def store_count(row):
    n = to_int(row.get("가맹점수"))
    return n if n is not None else to_int(row.get("가맹점수(마이프차)"))


def not_target_reasons(row):
    why = []
    status = str(row.get("사업자상태", "")).strip()
    if status == "폐업자":
        why.append("폐업")
    if status == "휴업자":
        why.append("휴업")
    mf = str(row.get("마이프차", "")).strip()
    if row.get("공정위") == "없음" and any(w in mf for w in MF_STOPPED):
        why.append(f"공정위 없음·마이프차 {mf}")
    stores = store_count(row)
    if stores is not None and stores > STORE_TOO_MANY:
        why.append(f"가맹점 {stores:,}개")
    return why


# ---------------------------------------------------------------------------
# 점수 기준 탭 3개
# ---------------------------------------------------------------------------

class RuleError(SystemExit):
    pass


def num(v):
    s = re.sub(r"[,\s]", "", str(v if v is not None else ""))
    try:
        return float(s) if s else None
    except ValueError:
        return None


def parse_range(text):
    m = re.fullmatch(r"\s*(-?[\d.]*)\s*~\s*(-?[\d.]*)\s*", str(text))
    if not m or not (m.group(1) or m.group(2)) or (m.group(1) and num(m.group(1)) is None) \
            or (m.group(2) and num(m.group(2)) is None):
        return None
    return tuple(float(x) if x else None for x in m.groups())


def table_from_values(values, kind):
    """시트 get_all_values() 결과 → DataFrame (머리글 1행, 빈 줄 버림)"""
    if not values:
        return pd.DataFrame(columns=RULE_COLS[kind])
    head = [str(h).strip() for h in values[0]]
    rows = [r + [""] * (len(head) - len(r)) for r in values[1:]]
    df = pd.DataFrame([r[:len(head)] for r in rows], columns=head, dtype=str).fillna("")
    df = df.apply(lambda c: c.str.strip())
    df["_줄"] = range(2, len(df) + 2)               # 시트 줄 번호 (머리글이 1)
    return df[(df.drop(columns="_줄") != "").any(axis=1)].reset_index(drop=True)


def read_default_rules(default_dir=DEFAULT_RULE_DIR):
    """저장소 기본 기준 → {'rules','titles','grades': 글자 2차원 목록(머리글 포함)}"""
    out = {}
    for k, f in DEFAULT_RULE_FILES.items():
        t = pd.read_csv(os.path.join(default_dir, f), dtype=str, encoding="utf-8-sig").fillna("")
        out[k] = [list(t.columns)] + t.values.tolist()
    return out


NUMBER_RULE_COLS = {"그룹 배점", "No", "점수", "절대점수 이상", "상대 상위 % 이하"}


def _cell(col, v):
    """탭에 쓸 값: 숫자 칸은 숫자로(시트에서 고치기 쉽게), 나머지는 글자 그대로"""
    if col in NUMBER_RULE_COLS and num(v) is not None:
        x = num(v)
        return int(x) if x.is_integer() else x
    return v


def create_rule_tabs(sh, default_dir=DEFAULT_RULE_DIR):
    """시트에 점수 기준 탭 3개를 저장소 기본 기준으로 만든다. 이미 있는 탭은 건드리지 않는다.
    → {종류: 만든 탭의 get_all_values()}"""
    names = {ws.title for ws in sh.worksheets()}
    defaults, made = read_default_rules(default_dir), {}
    for k, tab in RULE_TABS.items():
        if tab in names:
            raise RuleError(f"'{tab}' 탭이 이미 있어 새로 만들지 않음 (덮어쓰기 방지)")
        head, *rows = defaults[k]
        values = [head] + [[_cell(c, v) for c, v in zip(head, r)] for r in rows]
        ws = sh.add_worksheet(title=tab, rows=len(values) + 30, cols=len(head))
        ws.update(values, "A1", value_input_option="RAW")
        sh.batch_update({"requests": [
            {"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
                                       "fields": "gridProperties.frozenRowCount"}},
            {"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1},
                            "cell": {"userEnteredFormat": {"backgroundColor": {"red": 0.85, "green": 0.85, "blue": 0.85},
                                                           "textFormat": {"bold": True}}},
                            "fields": "userEnteredFormat(backgroundColor,textFormat.bold)"}},
        ]})
        made[k] = ws.get_all_values()
        print(f"  '{tab}' 탭을 저장소 기본 기준으로 새로 만듦 ({len(rows)}줄)")
    return made


def place_rule_tabs(sh, after="통합"):
    """점수 기준 탭 3개를 '통합' 탭 바로 오른쪽에 차례로 놓는다 (새로 만든 실행에서만 부름)"""
    prev = after
    for tab in RULE_TABS.values():
        sheets = {ws.title: ws for ws in sh.worksheets()}      # 옮길 때마다 최신 순서로 다시 읽음
        if prev not in sheets or tab not in sheets:
            return
        # 인덱스는 옮기기 전 기준이라, 앞에서 오든 뒤에서 오든 +1이면 바로 오른쪽에 놓인다.
        sh.batch_update({"requests": [{"updateSheetProperties": {
            "properties": {"sheetId": sheets[tab].id, "index": sheets[prev].index + 1}, "fields": "index"}}]})
        prev = tab


def load_rule_tables(url=None, sales_xlsx=None, required=False, default_dir=DEFAULT_RULE_DIR):
    """→ ({'rules','titles','grades': DataFrame}, 출처 글자, 이번에 탭을 새로 만들었는지)
    시트(또는 --sales-xlsx 엑셀)에 탭이 있으면 탭을 읽는다.
    탭이 하나도 없으면: --apply 는 저장소 기본 기준으로 탭 3개를 만든 뒤 그 탭을 읽고,
    미리보기는 시트를 바꾸지 않고 저장소 기본 기준으로 계산한다."""
    values, where, sh = {}, "", None
    try:
        if sales_xlsx:
            tabs = pd.ExcelFile(sales_xlsx).sheet_names
            for k, tab in RULE_TABS.items():
                if tab in tabs:
                    values[k] = xlsx_values(sales_xlsx, tab)
            where = f"엑셀 {os.path.basename(sales_xlsx)}"
        else:
            from dotenv import load_dotenv
            load_dotenv()
            from sync_sheet import open_gsheet
            sh, _ = open_gsheet(url)
            names = {ws.title for ws in sh.worksheets()}
            for k, tab in RULE_TABS.items():
                if tab in names:
                    values[k] = sh.worksheet(tab).get_all_values()
            where = "구글 시트"
    except Exception as e:  # noqa: BLE001
        if required:
            raise RuleError(f"점수 기준 탭을 읽지 못해 멈춤: {e}")
        print(f"  [경고] 점수 기준 탭을 읽지 못함 ({type(e).__name__})")
    missing = [RULE_TABS[k] for k in RULE_TABS if k not in values]
    if missing and len(missing) < len(RULE_TABS):
        raise RuleError(f"점수 기준 탭 중 일부만 있음: {', '.join(missing)} 없음 (3개 모두 있거나 모두 없어야 함)")
    if missing:
        if required:
            if sh is None:
                raise RuleError(f"{where or '시트'}에 점수 기준 탭이 없고 만들 수도 없어 --apply를 멈춤")
            print(f"  점수 기준 탭({', '.join(RULE_TABS.values())})이 없어 저장소 기본 기준으로 만듦")
            made = create_rule_tabs(sh, default_dir)
            return {k: table_from_values(made[k], k) for k in RULE_TABS}, "구글 시트 탭(이번에 새로 만듦)", True
        print(f"  [경고] 점수 기준 탭이 없어 저장소 기본 기준(scoring/*_default.csv)으로 계산"
              f"{' (--apply 때 이 기준으로 탭을 만듦)' if not sales_xlsx else ''}")
        defaults = read_default_rules(default_dir)
        return {k: table_from_values(defaults[k], k) for k in RULE_TABS}, "저장소 기본 기준", False
    return {k: table_from_values(values[k], k) for k in RULE_TABS}, f"{where} 탭", False


def check_rules(tables, columns):
    """문제가 있으면 탭 이름과 줄 번호를 알려주고 멈춤"""
    errs = []
    for k, cols in RULE_COLS.items():
        lack = [c for c in cols if c not in tables[k].columns and c not in ("설명", "비고", "계열")]
        if lack:
            errs.append(f"'{RULE_TABS[k]}': 머리글 칸이 없음 {lack}")
    if errs:
        raise RuleError("점수 기준 탭 오류로 멈춤\n  " + "\n  ".join(errs))
    for _, r in tables["rules"].iterrows():
        at = f"'{RULE_TABS['rules']}' {r['_줄']}번째 줄"
        ref, kind = r["참조"], r["조건종류"]
        if ref not in columns and ref not in COMPUTED:
            errs.append(f"{at}: 참조 칸 '{ref}'이 통합에 없음")
        if kind not in KINDS:
            errs.append(f"{at}: 조건종류 '{kind}'는 5가지(구간·목록·포함·있음·직책표)가 아님")
        if kind == "구간" and parse_range(r["조건"]) is None:
            errs.append(f"{at}: 구간 '{r['조건']}'을 숫자로 못 읽음")
        if kind != "직책표" and num(r["점수"]) is None:
            errs.append(f"{at}: 점수 '{r['점수']}'를 숫자로 못 읽음")
        if num(r["No"]) is None:
            errs.append(f"{at}: No '{r['No']}'를 숫자로 못 읽음")
    for _, r in tables["titles"].iterrows():
        if num(r["점수"]) is None:
            errs.append(f"'{RULE_TABS['titles']}' {r['_줄']}번째 줄: 점수 '{r['점수']}'를 숫자로 못 읽음")
    g = tables["grades"]
    a, p = [num(x) for x in g["절대점수 이상"]], [num(x) for x in g["상대 상위 % 이하"]]
    if not len(g):
        errs.append(f"'{RULE_TABS['grades']}': 등급 줄이 없음")
    elif None in a or None in p:
        errs.append(f"'{RULE_TABS['grades']}': 숫자로 못 읽는 경계가 있음")
    elif a != sorted(a, reverse=True) or p != sorted(p):
        errs.append(f"'{RULE_TABS['grades']}': 경계가 순서대로가 아님 (절대점수는 내려가고, 상위 %는 올라가야 함)")
    if errs:
        raise RuleError("점수 기준 탭 오류로 멈춤\n  " + "\n  ".join(errs))


def save_rules_used(tables, path, source):
    parts = []
    for k, t in tables.items():
        parts.append(t.drop(columns="_줄").assign(**{"탭": RULE_TABS[k], "출처": source}))
    pd.concat(parts, ignore_index=True).fillna("").to_csv(path, index=False, encoding="utf-8-sig")


# ---------------------------------------------------------------------------
# 점수 계산
# ---------------------------------------------------------------------------

def title_patterns(titles):
    out = []
    for _, r in titles.iterrows():
        for word in [w.strip() for w in r["직책"].split(",") if w.strip()]:
            if re.search(r"[가-힣]", word):
                pat, upper = re.compile(rf"{re.escape(word)}(?![가-힣]|$)|{re.escape(word)}(?=님|대우|급|$)"), False
            else:
                pat, upper = re.compile(rf"(?<![A-Z]){re.escape(word.upper())}(?![A-Z])"), True
            out.append((word, num(r["점수"]), pat, upper))
    return out


def title_score(text, patterns):
    t = str(text or "").strip()
    best = (0, "")
    for word, score, pat, upper in patterns:
        if t and pat.search(t.upper() if upper else t) and score > best[0]:
            best = (score, word)
    return best


def _g(row, name):
    return str(row.get(name, "") or "").strip()


def parse_date(v):
    d = re.sub(r"\D", "", str(v or ""))
    try:
        return dt.date(int(d[:4]), int(d[4:6]), int(d[6:8])) if len(d) >= 8 else None
    except ValueError:
        return None


def find_flag(row, flags):
    biz, brand_key, _ = _keys()
    bz = biz(row.get("사업자등록번호"))
    keys = [brand_key(row.get("브랜드관리번호")), brand_key(row.get("공정위 연결키")), f"biz:{bz}" if bz else ""]
    return next((flags[k] for k in keys if k and k in flags), {})


def computed_values(row, comp_state, flag, today):
    """참조의 [대괄호] 값. 계산이 안 되면 None (그 지표는 0점)"""
    person = re.sub(r"\s", "", _g(row, "담당자"))
    bosses = [re.sub(r"\s", "", x) for x in re.split(r"[,/·&]|및", _g(row, "가맹본부대표자명"))]
    ftc_n, mf_n = num(_g(row, "가맹점수")), num(_g(row, "가맹점수(마이프차)"))
    if row.get("공정위") == "있음" and ftc_n:
        growth = (mf_n / ftc_n - 1) * 100 if mf_n is not None else 0.0   # 마이프차 칸이 비면 같다는 뜻
    else:
        growth = None
    direct, total = num(_g(row, "직영점수")), num(_g(row, "전체가맹점직영점수"))
    start = parse_date(_g(row, "가맹사업개시일자")) or parse_date(_g(row, "가맹사업시작일(사이트값)"))
    upd = parse_date(_g(row, "정보공개서갱신일"))
    return {
        "[담당자=대표자]": "예" if person and person in bosses else "",
        "[휴대폰]": "예" if re.match(r"01[016789]", re.sub(r"[\s\-.()]", "", _g(row, "담당자연락처"))) else "",
        "[가맹점수]": store_count(row),
        "[가맹점 증가율]": growth,
        "[직영 비중]": direct / total * 100 if direct is not None and total else None,
        "[업력]": (today - start).days / 365.25 if start else None,
        "[정보공개서 경과]": (today - upd).days / 30.44 if upd else None,
        "[경쟁사 상태]": comp_state,
        "[샵솔 가입]": "예" if flag.get("샵솔") else "",
        "[위솝 고객]": "예" if flag.get("고객") else "",
    }


def hit(rule, value):
    kind = rule["조건종류"]
    s = str(value if value is not None else "").strip()
    if kind == "있음":
        return s != ""
    if kind == "구간":
        v = value if isinstance(value, (int, float)) else num(value)
        lo, hi = rule["_range"]
        return v is not None and (lo is None or v >= lo) and (hi is None or v <= hi)
    words = [w.strip() for w in rule["조건"].split(",") if w.strip()]
    if kind == "목록":
        return s in words
    if kind == "포함":
        return bool(s) and any(w.upper() in s.upper() for w in words)
    return False


class Scorer:
    def __init__(self, tables, today=None):
        self.rules = tables["rules"].copy()
        self.rules["_range"] = [parse_range(c) if k == "구간" else None
                                for k, c in zip(self.rules["조건종류"], self.rules["조건"])]
        self.titles = title_patterns(tables["titles"])
        self.grades = [(r["등급"], num(r["절대점수 이상"]), num(r["상대 상위 % 이하"])) for _, r in tables["grades"].iterrows()]
        self.groups = list(dict.fromkeys(self.rules["그룹"]))
        self.by_no = [(no, rs.to_dict("records")) for no, rs in self.rules.groupby("No", sort=False)]
        self.today = today or dt.date.today()
        self.stats = {"hits": collections.Counter(), "no_title": collections.Counter(),
                      "miss": collections.defaultdict(collections.Counter)}

    def score(self, row, comp_text, comp_state, flag):
        """→ (합계, 점수근거)"""
        vals = {**row, **computed_values(row, comp_state, flag, self.today)}
        sub = dict.fromkeys(self.groups, 0.0)
        notes = collections.defaultdict(list)
        for no, rs in self.by_no:
            got = False
            for r in rs:
                if r["조건종류"] == "직책표":
                    sc, _ = title_score(vals.get(r["참조"]), self.titles)
                    if _g(vals, r["참조"]) and not sc:
                        self.stats["no_title"][_g(vals, r["참조"])] += 1
                    if sc:
                        sub[r["그룹"]] += sc
                        got = True
                    break
                if hit(r, vals.get(r["참조"])):
                    sub[r["그룹"]] += num(r["점수"])
                    got = True
                    if r["참조"] == "[경쟁사 상태]":
                        notes[r["그룹"]].append(f"경쟁사 {comp_text}")
                    elif r["참조"].startswith("["):
                        if r["참조"] in ("[샵솔 가입]", "[위솝 고객]"):
                            notes[r["그룹"]].append(r["지표"])
                    break
            if got:
                self.stats["hits"][no] += 1
            else:
                for r in rs:
                    if r["조건종류"] in ("목록", "포함") and not r["참조"].startswith("["):
                        v = _g(vals, r["참조"])
                        if v:
                            self.stats["miss"][r["참조"]][v] += 1
        total = sum(sub.values())
        fmt = lambda x: f"{x:g}"
        parts = [f"{gname} {fmt(v)}" + (f"({', '.join(notes[gname])})" if notes[gname] else "") for gname, v in sub.items()]
        shown = max(0.0, min(100.0, total))
        why = " + ".join(parts) + f" = {fmt(total)}" + (f" (절대점수는 {fmt(shown)})" if shown != total else "")
        return total, why

    def grade_abs(self, v):
        return next((gr for gr, a, _ in self.grades if v >= a), self.grades[-1][0])

    def grade_rel(self, pct):
        return next((gr for gr, _, p in self.grades if pct <= p), self.grades[-1][0])


def add_lead_scores(result, sales_contacts, mf_contacts, flags, competitors, tables, today=None):
    """통합 표에 담당자·점수 4칸·점수근거·경쟁사 칸을 붙이고, 합계 높은 순(대상 아님은 맨 아래)으로 줄을 정렬"""
    biz, brand_key, _ = _keys()
    attrs = dict(result.attrs)
    scorer = Scorer(tables, today)
    recs, totals, used = [], [], set()
    for row in result.to_dict("records"):
        bkeys = [brand_key(row.get("브랜드관리번호")), brand_key(row.get("공정위 연결키"))]
        mkeys = bkeys + [f"mf:{row.get('브랜드ID')}" if str(row.get("브랜드ID", "")).strip() else ""]
        bz = biz(row.get("사업자등록번호"))
        biz_key = f"biz:{bz}" if bz else ""
        contact = next((sales_contacts[k] for k in bkeys + [biz_key] if k and k in sales_contacts), None) or \
                  next((mf_contacts[k] for k in mkeys if k and k in mf_contacts), {})
        reasons = not_target_reasons(row)
        comp_text, _, hit_ids = find_competitor(row, competitors, by_name=not reasons)
        used.update(hit_ids)
        rec = {c: contact.get(c, "") for c in CONTACT_COLS}
        if reasons:
            total, why = None, f"{NOT_TARGET}({', '.join(reasons)})"
        else:
            comp_rows = [competitors["rows"][i] for i in hit_ids]
            state = "사용" if any(c["_감점"] for c in comp_rows) else "확인필요" if comp_rows else "-"
            total, why = scorer.score({**row, **rec}, comp_text, state, find_flag(row, flags))
        totals.append(total)
        recs.append({**rec, "점수근거": why, COMPETITOR_COL: comp_text})
    add = pd.DataFrame(recs, index=result.index, dtype=object)
    for c in ["절대점수", "절대점수 등급", "상대점수", "상대점수 등급"]:
        add[c] = pd.Series([""] * len(add), index=add.index, dtype=object)
    tot = pd.Series(totals, index=result.index, dtype=object)
    target = tot.notna()
    n = int(target.sum())
    if n:
        t = tot[target].astype(float)
        pct = (t.rank(method="min", ascending=False) / n * 100).round(2)      # 1 + 나보다 높은 줄 수
        add.loc[target, "절대점수"] = [int(round(max(0.0, min(100.0, v)))) for v in t]
        add.loc[target, "절대점수 등급"] = [scorer.grade_abs(max(0.0, min(100.0, v))) for v in t]
        add.loc[target, "상대점수"] = [float(v) for v in pct]
        add.loc[target, "상대점수 등급"] = [scorer.grade_rel(v) for v in pct]
    out = pd.concat([result.drop(columns=[c for c in add.columns if c in result.columns]), add], axis=1)
    order = sorted(range(len(out)), key=lambda i: (not target.iat[i], -(float(tot.iat[i]) if target.iat[i] else 0)))
    from export_integrated import arrange_columns
    out = out.iloc[order].reset_index(drop=True)
    out = out[arrange_columns(out.columns)]
    groups = attrs.get("column_groups", {})
    attrs["column_groups"] = {**groups, "ftc": [*groups.get("ftc", []), *LEAD_COLS, *CONTACT_COLS]}
    attrs["unmatched_competitors"] = [r for i, r in enumerate(competitors["rows"]) if i not in used]
    attrs["lead_stats"] = scorer.stats
    attrs["lead_totals"] = [tot.iat[i] for i in order]
    out.attrs.update(attrs)
    return out


# ---------------------------------------------------------------------------
# 미리보기 출력
# ---------------------------------------------------------------------------

def print_lead_summary(df, tables, source):
    rules, titles = tables["rules"], tables["titles"]
    stats = df.attrs.get("lead_stats", {"hits": {}, "no_title": {}, "miss": {}})
    print(f"\n[점수 기준] {source}: 지표 {rules['No'].nunique()}개 / 조건 {len(rules)}줄 / 직책 점수 {len(titles)}줄")
    top_title = max(num(x) for x in titles["점수"]) if len(titles) else 0
    for gname, part in rules.groupby("그룹", sort=False):
        mx = sum(top_title if (rs["조건종류"] == "직책표").any() else max(0.0, max(num(x) for x in rs["점수"]))
                 for _, rs in part.groupby("No", sort=False))
        target = num(part["그룹 배점"].iloc[0])
        print(f"  {gname}: 최고점 합계 {mx:g} / 그룹 배점 {format(target, 'g') if target is not None else '-'}"
              + ("" if target is None or mx == target else "  ← 안 맞음"))

    t = df[df["절대점수"] != ""]
    print(f"\n리드 점수: 통합 {len(df):,}줄 / 점수 대상 {len(t):,} / 대상 아님 {len(df) - len(t):,}")
    if not len(t):
        return
    sc = t["절대점수"].astype(int)
    print(f"  절대점수 평균 {sc.mean():.1f} / 최고 {sc.max()} / 최저 {sc.min()}")
    for label, part in (("담당자 있음", t[t["담당자"] != ""]), ("담당자 없음", t[t["담당자"] == ""])):
        if len(part):
            s = part["절대점수"].astype(int)
            print(f"  {label} {len(part):,}줄: 평균 {s.mean():.1f}, 최고 {s.max()}")
    nt = df[df["절대점수"] == ""]["점수근거"]
    for w in ("폐업", "휴업", "마이프차", "가맹점"):
        print(f"  대상 아님 - {w}: {int(nt.str.contains(w).sum()):,}줄")

    print("\n[절대점수 분포 (10점 단위)]")
    bins = pd.cut(sc, bins=list(range(0, 100, 10)) + [101], right=False)
    for b, n in bins.value_counts().sort_index(ascending=False).items():
        bar = "#" * max(1, round(n / len(t) * 60)) if n else ""
        print(f"  {int(b.left):>3}~{int(min(b.right, 101)) - 1:<3} {n:>6,}  {bar}")
    for col in ("절대점수 등급", "상대점수 등급"):
        vc = t[col].value_counts()
        grades = [r["등급"] for _, r in tables["grades"].iterrows()]
        print(f"\n[{col}] " + " / ".join(f"{gr} {int(vc.get(gr, 0)):,}" for gr in grades))
        for gr in grades:
            s = t[t[col] == gr]["절대점수"].astype(int)
            if len(s):
                print(f"    {gr}: 절대점수 {s.min()}~{s.max()}")

    print("\n[지표별 점수 받은 줄 수] (0줄이면 조건이 잘못 적혔을 수 있음)")
    for no, rs in rules.groupby("No", sort=False):
        n = stats["hits"].get(no, 0)
        print(f"  {no:>2}. {rs['지표'].iloc[0]:<12} {n:>6,}" + ("  ← 0줄" if n == 0 else ""))
    print("\n[직책표에 없어서 0점 처리된 직책]")
    print("  " + (", ".join(f"{k}({v})" for k, v in collections.Counter(stats["no_title"]).most_common()) or "없음"))
    print("\n[조건에 안 걸린 값 상위 10개] (오타·표기 차이 찾기용)")
    for ref, c in stats["miss"].items():
        print(f"  {ref}: " + ", ".join(f"{k}({v:,})" for k, v in c.most_common(10)))
    print("\n[상위 10곳]")
    for _, r in t.head(10).iterrows():
        print(f"  {r.get('브랜드명', '')} | 절대 {r['절대점수']}({r['절대점수 등급']}) | "
              f"상위 {r['상대점수']}%({r['상대점수 등급']}) | {r['점수근거']}")
    print(f"\n  경쟁사 칸: {df[COMPETITOR_COL].value_counts().to_dict()}")
    miss = df.attrs.get("unmatched_competitors", [])
    print(f"  통합에 안 붙은 경쟁사 목록 줄 {len(miss)}개:")
    for r in miss:
        print(f"    - {r.get('경쟁사')} | {r.get('브랜드명') or r.get('가맹본부')} | {r.get('비고', '')}")
