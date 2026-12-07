"""보장분석 자동 기입 프로그램 (프로토타입 v0)

사용법:
  python autofill.py 입력.xls 빈분석표.xlsx --birth 720315 [--rules 매핑사전.xlsx] [--out 결과.xlsx]

입력 엑셀의 '정액', '실손' 탭을 읽어 분석표 '비교분석표' 시트의 '비교분석 전 보장' 영역을 채운다.
매핑사전에 없는 보장명은 추측해서 넣지 않고 검토리포트에 올린다.
"""
import argparse
import calendar
import os
import re
import sys
import unicodedata
from collections import Counter, OrderedDict, defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

from xlsx_cells import Workbook, num_to_col, col_to_num, split_ref

SHEET = "비교분석표"
TODAY = date.today()
# 담보명에 종이 적힌 1~5종 수술: 예) 질병수술(1-5종)(3종)(갱신형)담보
GRADE_IN_NAME = re.compile(r"(질병|상해)수술\(1-5종\)\(([1-5])종\)")
_GRADE_RANGE = re.compile(r"[1-5]종?[-~][1-5]종")      # '1-5종'·'1~5종'·'1종~5종' (분류표 표시)
_GRADE_TOKEN = re.compile(r"(?<!\d)([1-5])종(?!류)(?![-~]\d)")   # 분류표 표시를 뺀 나머지의 'N종'


def gtxt(v):
    """금액 글자: 정수 자리는 다 쓰고 소수는 둘째 자리까지 (72회차: 전에는 :g라 6자리만 남아 123468.5 → '123468', 백만 이상은 '1.2e+06')."""
    return f"{round(float(v), 2):.2f}".rstrip("0").rstrip(".")


def grade_numbers(s):
    """'1-5종' 표시를 뺀 나머지에서 읽은 종 번호들 (20회차: 뒤 글자가 '·'·'/'·'.'·'['·붙은 글자여도 읽음)."""
    return set(_GRADE_TOKEN.findall(_GRADE_RANGE.sub("", s)))


# 53회차: 전에는 앞이 '-'면 늘 건너뛰어 '상해수술비-3종'(1-5종 표시 없음)을 못 읽고 검토로 갔다.
# '1-5종'의 5만 막으면 되므로 '-' 앞이 숫자일 때만 건너뛴다 (1-5종 표시가 있는 이름은 원래 '-3종'을 읽었음).
_SINGLE = re.compile(r"(?<![0-9])(?<![0-9][\-~∼～])([1-5])종(?![-~∼～]\d)(?!류)")
GRADE_BOJANG = {"질병종수술": "질병", "상해종수술": "상해"}


def other_grade_table(name):
    """1~5종이 아닌(또는 1~5종인지 모르는) 수술 분류표 표시가 있는지: '8종'·'1~7종'처럼 6~9종이 있거나,
    '1-3종'·'1~4종'처럼 끝이 5종이 아닌 범위. '2-5종'·'3~5종'은 1~5종 표 일부만 주는 특약이라 1~5종으로 본다.
    44회차: 전에는 6~9종만 걸러 '질병수술비(1-3종)(2종)'이 1~5종 2종 칸에 말없이 들어갔다 (1~3종 표의 3종 = 가장 큰 수술)."""
    s = re.sub(r"\s", "", clean_text(name))
    if re.search(r"[6-9]종", s):
        return True
    return any(b != "5" for _, b in re.findall(r"(?<!\d)([1-5])종?[-~]([1-9])종", s))


def grade_in_name(name, bojang=""):
    """담보명에서 1~5종 수술의 (질병/상해, 종)을 읽는다. 보험사마다 적는 모양이 달라 여러 형식을 받는다:
    '질병수술Ⅱ(1-5종)(3종)', '상해1-5종수술비Ⅱ(3종,동일사고당1회지급)', '질병1~5종수술비(매회지급)_3종',
    '[통합간편]상해1~5종수술비(5종)', '1-5종재해수술(3종)_(무)수술보장특약Ⅲ', '수술비Ⅱ(1-5종)[질병5종]'.
    보장명이 질병종수술·상해종수술이면 '1-5종' 글자가 없어도 '3종질병수술'·'질병(종)수술_3종'을 읽는다.
    1~7종·8종 같은 다른 분류표, 종 번호가 없거나 질병/상해를 알 수 없으면 None."""
    s = re.sub(r"\s", "", clean_text(name))   # 전각 '１－５종'·물결 '∼'·줄표 '–'도 같은 모양으로 (10회차)
    if other_grade_table(s):              # '상해8종수술비', '1~7종', '1-3종' = 다른 분류표 (44회차: 1~3종·1~4종도)
        return None
    if bojang and "수술" not in bkey(bojang):
        # 21회차: 보장명이 입원일당·납입면제·진단 등 수술이 아닌 줄은 이름에 '1-5종(3종)'이 있어도 1~5종 칸에 넣지 않는다
        # (전에는 '질병1-5종수술입원일당(3종)' 3만원이 3종 수술 칸에 말없이 더해졌다). 보장명 규칙대로 간다.
        return None
    by_bojang = GRADE_BOJANG.get(bkey(bojang))
    if _GRADE_RANGE.search(s):
        m = re.search(r"\[(질병|상해|재해)([1-5])종\]", s)
        if m:
            kind, g = m.group(1), int(m.group(2))
        else:
            # 20회차: 전에는 'N종' 뒤 글자가 , ) ] _ ( 일 때만 읽어서 '(3종·매회지급)'·'3종 [갱신형]'·'(3종/…)'을
            # 못 읽고 5종 금액으로 넣었다. '_1종_고지우량체(3종)'처럼 번호가 둘 이상이면 모름(None)
            nums = grade_numbers(s)
            if len(nums) != 1:
                return None
            g = int(nums.pop())
            dis, acc_ = "질병" in s, ("상해" in s or "재해" in s)
            if dis and acc_:
                # 21회차: 이름에 질병·상해가 둘 다 있으면 보장명(질병종수술/상해종수술)을 따른다. 전에는 늘 질병으로 보아
                # 보장명 상해 줄도 질병 칸에 들어가고, 질병·상해 두 줄이면 질병 칸에 두 번 더해졌다. 보장명도 모르면 모름.
                kind = by_bojang
            else:
                kind = "질병" if dis else "상해" if acc_ else by_bojang
    elif by_bojang:
        nums = set(_SINGLE.findall(s))
        if len(nums) != 1:
            return None
        g = int(nums.pop())
        kind = by_bojang
    else:
        return None
    if kind is None:
        return None
    return ("상해" if kind == "재해" else kind), g


# 종 번호 없이 한 줄로 오는 질병종수술·상해종수술(금액 = 5종 금액)의 1~4종 (사람 분석표 관례, 2026-12-05 대조)
#  생명: 5종 500 → 20/50/100/300, 5종 300·200·180 → 10/30/50/100
#  손해: 1~3종 20/50/100, 4종 = 5종의 절반 (5종 1000 → 500, 400 → 200, 2000 → 1000)
#  5종이 작아(예: 우체국 50) 관례표 값이 5종보다 크거나 같아지거나, 1종<2종<…<5종 순서가 깨지면(손해 5종 101~200)
#  → 5종의 10/20/40/60% (사람 분석표 우체국 5/10/20/30/50, 2026-12-05 실데이터 무한검증).
SMALL_RATIOS = (0.1, 0.2, 0.4, 0.6)

# 26회차: 보장명이 따로 있으면 매핑사전에서 빼는 특수 입원일당 (일반 입원일당 보장명으로 오면 넣되 알림)
SPECIAL_INPATIENT = re.compile(r"상급종합병원|종합병원이하|1인실|중환자실|간병|간호|장기입원")


def grades_from_5(sect, amt5):
    if sect == "생명":
        low = (20, 50, 100, 300) if amt5 >= 500 else (10, 30, 50, 100)
    else:
        low = (20, 50, 100, amt5 / 2)
    if any(v >= amt5 for v in low) or any(x >= y for x, y in zip(low, low[1:])):   # 예: 손해 5종 150 → 4종 75 < 3종 100
        low = tuple(round(amt5 * r, 2) for r in SMALL_RATIOS)
    return list(low) + [amt5]


# '1-5종' 글자 없이 종 번호 하나만 있는 이름(흥국 '3종질병수술', '질병(종)수술_3종')은 1~5종 표인지 1~3종 표인지
# 알 수 없다. 같은 계약에 같은 종류의 다른 종 줄이 있을 때만 넣고, 혼자면 넣지 않고 검토로 올린다
# (2026-12-05 실데이터: 사람 분석표 3건 모두 그 종 칸에 그 금액을 적지 않음).
GRADE_MARK = _GRADE_RANGE   # 20회차: '1종~5종' 모양도 분류표 표시로
# 생명보험 사망 (2026-12-06 실데이터 무한검증 2회차, 사람 분석표 생명 계약 12건 중 11건과 같음, SM님 확정 "맞아, 그대로"):
#  주계약은 질병사망·상해사망에 같은 금액이 나오고 재해사망 특약은 상해사망에 더해진다 →
#  일반사망 칸 = 질병사망 합, 재해사망 칸 = 상해사망 합 − 질병사망 합(더 받는 몫, 0 이하면 비움).
#  질병사망 줄이 없는 생명 계약(상해 전용 상품)은 예전 규칙 그대로.
LIFE_DEATH_DIS = ("질병사망", "유병자질병사망")
LIFE_DEATH_ACC = ("상해사망", "유병자상해사망")
LIFE_EXTRA = "재해 추가분"   # 원문추적 '처리': 생명보험 상해사망 줄 (재해사망 칸 = 이 줄들 합 − 질병사망 합)
LIFE_DIS_NOTE = "(생명 사망: 질병사망 합)"
TONGHAP_NOTE = "통합암 대표값"   # 원문 줄을 한 번 더 적는 추적이라 '처리된 행 수'에서 뺀다


def status_of(r):
    """상태 칸 읽기: 띄어쓰기(가운데·NBSP 포함)를 모두 빼고 전각은 반각으로. 빈칸·None은 ''.
    전에는 앞뒤만 다듬어 '정 상'이 '정상'이 아닌 상태로 읽혀 그 줄이 검토로 빠졌다 (무한검증 41회차)."""
    v = r.get("상태")
    return "" if v is None else re.sub(r"\s", "", half(str(v)))


def life_death_rows(rows):
    """정상 상태 생명보험 사망 줄 (질병사망 줄들, 상해사망 줄들). 질병사망 금액이 없으면 None."""
    act = [r for r in rows if status_of(r) in ACTIVE_STATUS
           and num(r.get("가입금액(만원)")) is not None]
    dis = [r for r in act if bkey(r.get("보장명", "")) in LIFE_DEATH_DIS]
    acc = [r for r in act if bkey(r.get("보장명", "")) in LIFE_DEATH_ACC]
    if not any(num(r.get("가입금액(만원)")) for r in dis):
        return None
    return dis, acc


# 1~5종을 생명보험처럼 '10(질병,상해)'로 적는 곳 (사람 분석표: 우체국)
COMBINED_GRADE_COMPANY = {"우체국"}
# 자동으로 넣는 담보 상태. 그 밖(실효·만기·해지·납입면제 등)은 넣지 않고 검토로 올린다.
ACTIVE_STATUS = {"정상", ""}
def amount_notes(name):
    """담보명에서 금액 옆에 붙일 설명: '25%체증형'(없으면 '체증형'), '15대특정암' (SM님 2026-12-06 여쭐 것 5번)."""
    s = re.sub(r"\s", "", half(str(name or "")))
    out = []
    pct = re.findall(r"\d+(?:\.\d+)?%체증형?", s)
    if pct:
        out += [p if p.endswith("형") else p + "형" for p in pct]
    elif "체증" in s:
        out.append("체증형")
    out += re.findall(r"\d+대특정암", s)
    return list(dict.fromkeys(out))


# 교보 주계약 줄 중 빼는 진단 (SM님 2026-12-06 여쭐 것 6번: 사람 분석표처럼 특약 금액만)
KYOBO_MAIN_SKIP = {"급성심근경색진단", "뇌졸중진단"}
# 효력이 끝난 상태. 정상 계약 안의 이런 줄은 SM님 결정("정상계약만")대로 빼고, 계약마다 '참고' 한 줄로 알린다.
# 전에는 줄마다 '넣지 않았으니 직접 넣어 주세요'로 떠서 실효 특약 55줄 계약 하나가 알림 60개 중 55개를 차지했다 (무한검증 30회차).
# 이 목록에 없는 상태(예: 납입면제·휴면)는 뜻을 모르니 지금처럼 줄마다 검토로 올린다.
LAPSED_STATUS = {"실효", "해지", "해약", "만기", "소멸", "취소", "철회", "무효", "효력상실"}
# 일부 양식 버전에만 있는 줄. 양식에 없으면 검토로 올리지 않고 건너뛴다(요약에 표시).
OPTIONAL_ROWS = {"부정맥", "특정순환계질환치료비"}
COMPANY_ALIAS = {"동부화재": "DB손해", "LIG손해보험": "KB손해"}


# ------------------------------------------------------------------ 입력 읽기
class InputError(ValueError):
    """넣은 엑셀이 한화 보장내역 모양이 아닐 때. 글은 그대로 화면에 보여 준다 (프로그램 고장이 아님)."""


NOT_HANWHA = "한화 보장내역 엑셀(정액·실손 탭이 있는 파일)을 넣어 주세요. 분석표나 다른 엑셀을 넣으셨는지 확인해 주세요."


def _open_xlsx(path):
    """보통 방식으로 열고, 서식표가 비어 있는 등으로 실패하면 서식을 안 읽는 방식(read_only)으로 다시 연다."""
    try:
        return openpyxl.load_workbook(path, data_only=True)
    except Exception:   # noqa: BLE001 - 다른 방식으로 한 번 더
        pass
    try:
        return openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:   # noqa: BLE001
        raise InputError("엑셀 파일을 열지 못했습니다. 암호가 걸려 있거나 깨진 파일일 수 있어요.\n"
                         "엑셀에서 열어 암호를 풀고 다시 저장한 뒤 넣어 주세요.") from None


def _find_sheet(names, sheet_name):
    """탭 이름을 띄어쓰기·전각 무시하고 찾는다 ('실손 '·'정 액'도 같은 탭, 13회차). 없으면 None."""
    if sheet_name in names:
        return sheet_name
    want = re.sub(r"\s", "", half(sheet_name))
    hits = [n for n in names if re.sub(r"\s", "", half(n)) == want]
    return hits[0] if len(hits) == 1 else None


class MissingSheet(InputError):
    """찾는 탭이 없음 (실손 탭이 없는 파일은 정상일 수 있어 따로 구분)."""


def _sheet_rows(path, sheet_name):
    if path.lower().endswith(".xls"):
        import xlrd
        try:
            book = xlrd.open_workbook(path)
        except Exception:   # noqa: BLE001
            raise InputError("엑셀 파일을 열지 못했습니다. 암호가 걸려 있거나 깨진 파일일 수 있어요.") from None
        real = _find_sheet(book.sheet_names(), sheet_name)
        if real is None:
            raise MissingSheet(f"이 엑셀에는 '{sheet_name}' 탭이 없습니다.\n{NOT_HANWHA}")
        sh = book.sheet_by_name(real)
        return [sh.row_values(r) for r in range(sh.nrows)]
    wb = _open_xlsx(path)
    try:
        real = _find_sheet(wb.sheetnames, sheet_name)
        if real is None:
            raise MissingSheet(f"이 엑셀에는 '{sheet_name}' 탭이 없습니다.\n{NOT_HANWHA}")
        return [[c if c is not None else "" for c in r] for r in wb[real].iter_rows(values_only=True)]
    finally:
        if getattr(wb, "read_only", False):
            wb.close()


DATE_HEADS = ("보험시기", "보험종기")


def serial_date(v):
    """날짜가 엑셀 일련번호(예: 42027)로 읽힌 경우 '2015-01-23' 글자로 바꾼다 (한셀로 다시 저장한 파일, .xls).
    글자 날짜·빈칸 등 다른 값은 그대로 둔다."""
    try:
        num = float(v)
    except (TypeError, ValueError):
        return v
    if num != int(num) or not 10000 <= num <= 80000:   # 1927~2119년 사이 정수만 날짜로 본다
        return v
    from datetime import date, timedelta
    return (date(1899, 12, 30) + timedelta(days=int(num))).isoformat()


AMOUNT_HEADS = ("가입금액(만원)", "가입금액")
KIND_HEADS = ("보장명", "담보특성")


def is_label_line(d):
    """담보 줄이 아닌 글자 줄인가 (47회차): 금액·보장명(담보특성)·보험시기·보험종기가 모두 빈 줄.
    정액 탭 아래 실손 표 앞의 '실손의료보험'·'※ 실손 보장 내역' 같은 제목 줄이 정액 줄로 읽혀
    가입일 없는 가짜 계약이 생기고 프로그램이 멈추던 것을 막는다. 실데이터 담보 줄은 모두 금액이 있다 (빈 줄 0)."""
    def empty(h):
        v = d.get(h)
        return v is None or not str(v).strip()
    return all(empty(h) for h in AMOUNT_HEADS + KIND_HEADS + DATE_HEADS)


def read_table(path, sheet_name, table=0, skipped=None):
    """입력 엑셀 시트를 '머리글: 값' 사전 목록으로 읽는다 (.xls/.xlsx 모두).
    table=1이면 같은 시트 아래에 이어 붙은 두 번째 표를 읽는다 (정액 탭 밑의 실손 표).
    skipped에 목록을 주면 건너뛴 글자 줄(제목 등)의 행 번호를 담는다."""
    rows = _sheet_rows(path, sheet_name)
    # 머리글 행 = '회사명'이 들어 있는 행 (table번째)
    heads = [i for i, r in enumerate(rows) if any(re.sub(r"\s", "", half(str(c))).startswith("회사명") for c in r)]
    if len(heads) <= table:
        if table:
            return []
        raise InputError(f"'{sheet_name}' 탭에서 '회사명' 머리글을 찾지 못했습니다.\n{NOT_HANWHA}")
    hi = heads[table]
    # 머리글 글자 모양 맞추기: 띄어쓰기·정렬 화살표·전각 괄호 '가입금액（만원）' (13회차)
    head = [re.sub(r"\s|↑|↓", "", half(str(c))) for c in rows[hi]]
    out = []
    for n, r in enumerate(rows[hi + 1:], start=hi + 2):
        if not any(str(c).strip() for c in r):
            continue
        cells = [re.sub(r"\s", "", half(str(c))) for c in r]   # 47회차: '순 번'·NBSP·전각 띄어쓰기도 같은 머리글
        if any(c.startswith("회사명") or c == "순번" for c in cells):
            break   # 같은 시트 아래에 다른 표(예: 실손 표)가 이어 붙은 경우 여기서 멈춤
        d = {h: (str(v).strip() if not isinstance(v, float) else v) for h, v in zip(head, r) if h}
        if is_label_line(d):
            if skipped is not None:
                skipped.append(n)
            continue
        for h in DATE_HEADS:
            if h in d:
                d[h] = serial_date(d[h])
        d["_행"] = n
        d["_시트"] = sheet_name
        out.append(d)
    return out


def num(v):
    """금액 읽기. 글자 칸이면 쉼표·띄어쓰기(NBSP 포함)·앞 '+'를 빼고, 전각 숫자 '１,０００'도 읽는다 (12회차).
    '1000만원'·'1천'처럼 단위가 붙은 글자는 단위를 짐작하지 않고 None → '금액을 읽지 못함' 검토로 간다.
    참/거짓·NaN 칸도 None (조용히 1이나 NaN이 더해지지 않게)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if v != v else v   # NaN
    s = re.sub(r"\s", "", half(str(v)).replace(" ", "")).lstrip("+")
    # 58회차: 쉼표는 세 자리 묶음일 때만 뺀다. 전에는 쉼표를 모두 지워 '4,0'(4.0인지 40인지 모름)이 40으로 말없이 들어갔다
    if "," in s and not re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        return None
    s = s.replace(",", "")
    return float(s) if re.fullmatch(r"-?\d+(\.\d+)?", s) else None


def shown_raw(v):
    """검토 문구에 보일 원래 금액 칸. 빈칸이면 '(빈칸)' — 전에는 '금액을 읽지 못함: '으로 끝나 무엇이 문제인지 안 보였다 (41회차)."""
    return v if str(v if v is not None else "").strip() else "(빈칸)"


def normalize_jeong(rows):
    """한화 정액 탭의 두 가지 내보내기 형식을 같은 모양으로 맞춘다.
    - 회사명·상품명이 계약 첫 줄에만 있고 아래는 빈칸인 형식 → 위 줄 값으로 채움
    - '납입기간(년)'+'납입주기' 로 나뉜 형식 → '20년(월납)' 모양으로 합침
    - '납입보험료' → '보험료(원)'"""
    prev = {}
    for r in rows:
        for k in ("회사명", "상품명"):
            if not str(r.get(k, "")).strip() and prev.get(k):
                r[k] = prev[k]
        # 상품명이 새로 시작되면 회사명이 빈칸이어도 위 회사로 본다 (같은 회사의 다음 계약)
        prev = {k: r.get(k, "") for k in ("회사명", "상품명")}
        if "납입기간" not in r and "납입기간(년)" in r:
            years, cycle = str(r.get("납입기간(년)", "")).strip(), str(r.get("납입주기", "")).strip()
            if years.replace(".0", "").isdigit():
                years = str(int(float(years)))
            if "일시" in cycle:
                r["납입기간"] = "0년(일시납)"
            elif "종신" in years:
                r["납입기간"] = f"종신년({cycle})"
            elif years:
                r["납입기간"] = f"{years}년({cycle})"
        if "보험료(원)" not in r and "납입보험료" in r:
            r["보험료(원)"] = r["납입보험료"]
        # 담보명·보장명 글자 모양 맞추기 (전각·여러 줄표 → 매핑사전 규칙·1~5종 읽기가 같은 글자로 보게, 10회차)
        for k in ("담보명", "보장명"):
            if r.get(k) is not None:
                r[k] = clean_text(r[k])
    return rows


# ------------------------------------------------------------------ 규칙 읽기
def load_rules(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    def rows(name):
        ws = wb[name]
        head = [c.value for c in ws[1]]
        return [dict(zip(head, [("" if v is None else v) for v in r]))
                for r in ws.iter_rows(min_row=2, values_only=True) if any(v not in (None, "") for v in r)]
    products = {}
    for r in rows("상품사전"):
        ratios = [r.get(f"{i}종 비율") for i in range(1, 6)]
        products[str(r["상품명(원문)"]).strip()] = {
            "표시명": str(r.get("표시명(비우면 자동)") or "").strip(),
            "분류": str(r.get("분류(비우면 자동)") or "").strip(),
            "비율": [float(x) for x in ratios] if all(x not in ("", None) for x in ratios) else None,
        }
    hier = [(str(r["넓은 칸"]).strip(), str(r["비울 좁은 칸"]).strip())
            for r in rows("상위우선")] if "상위우선" in wb.sheetnames else []
    return rows("정액규칙"), rows("실손규칙"), products, hier


def find_product(products, name):
    """상품사전 찾기. 55회차: 전에는 글자 그대로만 찾아 띄어쓰기·전각 괄호가 하나만 달라도 표시명·분류·종 비율이
    말없이 빠졌다(계약 묶기는 이미 띄어쓰기·전각을 무시함). 그대로 먼저, 없으면 계약 묶기와 같은 기준으로."""
    if name in products:
        return products[name]
    key = contract_key("", name)[1]
    for k, v in products.items():
        if contract_key("", k)[1] == key:
            return v
    return {}


# ------------------------------------------------------------------ 계약 정보
def company_name(name):
    """분석표 표기: 동부화재→DB손해, KB손보→KB손해"""
    name = str(name).strip()
    if name in COMPANY_ALIAS:
        return COMPANY_ALIAS[name]
    # 같은 회사가 탭마다 'NH농협손해보험'·'NH농협손보'처럼 다르게 적혀도 한 표기로 (분석표 표기 = '…손해')
    return re.sub(r"(손보|손해보험)$", "손해", name)


def contract_key(company, product):
    """같은 계약 판단: 회사 + 상품명(띄어쓰기·전각/반각 무시).
    가입일은 쓰지 않는다: 나중에 붙인 특약(예: 배상책임)은 가입일이 달라도 같은 계약이기 때문.
    대신 가입일이 다른 줄이 섞이면 검토로 올린다.
    정액 탭은 '여성CI보험(두번보장형)', 실손 탭은 '여성ＣＩ보험（두번보장형）'처럼 전각으로 오는 일이 있어
    NFKC로 맞춘다 (안 맞추면 한 계약이 두 열로 쪼개짐)."""
    return company_name(company), re.sub(r"\s", "", unicodedata.normalize("NFKC", str(product)))


def _core(product):
    """상품명 핵심: 무배당 표시·괄호 내용·띄어쓰기를 뺀 것."""
    s = unicodedata.normalize("NFKC", str(product))
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"무배당|^무\)", "", s)
    return re.sub(r"\s", "", s)


def same_contract(contracts, key, row):
    """실손 탭 상품명이 정액 탭과 조금 다르게 오는 경우(예: '(무)사랑&굿프라이스통합' ↔
    '무배당 사랑&굿프라이스통합보험 70세형', 뒤에 '(기본형,표준체)'가 붙은 것) 같은 계약을 찾는다.
    같은 회사 + 같은 가입일 + 핵심 이름이 한쪽이 다른 쪽의 앞부분일 때만, 후보가 하나일 때만 합친다."""
    start = str(row.get("보험시기", ""))[:10]
    a = _core(row.get("상품명", ""))
    if not a or not start:
        return None
    hits = [k for k, c in contracts.items()
            if k[0] == key[0] and str(c["시기"])[:10] == start and _core(c["상품"])
            and (_core(c["상품"]).startswith(a) or a.startswith(_core(c["상품"])))]
    return hits[0] if len(hits) == 1 else None


def split_host(contracts, key, row):
    """83회차: 가입일로 나뉜 계약(split_by_start)에 붙을 실손 줄. 가입일이 같은 계약, 없으면 그 앞의 가장 가까운 계약
    (그보다 이르면 첫 계약) — 정액 탭의 나중 특약 줄과 같은 기준. 전에는 가입일이 다르면 실손만 있는 열이 하나 더 생겼다."""
    parts = sorted((k[1].rsplit("#", 1)[1], k) for k in contracts
                   if k[0] == key[0] and "#" in k[1] and k[1].rsplit("#", 1)[0] == key[1])
    if not parts:
        return None
    d = str(row.get("보험시기", ""))[:10]
    before = [k for dd, k in parts if dd <= d]
    return before[-1] if before else parts[0][1]


MAIN_ROW = re.compile(r"주계약|^기본계약")


def head_row(rows):
    """계약의 가입일·종기·납입기간을 읽을 줄 (49회차). 보통은 첫 줄(한화 파일은 주계약이 맨 앞).
    가입일이 다른 줄이 섞여 있고 나중에 붙인 특약 줄이 앞에 오면 그 특약 날짜가 가입일로 적히던 것을 막는다:
    주계약(기본계약) 줄이 있으면 그 줄, 없으면 가입일이 가장 이른 줄(가입일이 하나뿐이면 첫 줄)."""
    if not rows:
        return None
    # 84회차: 가입일이 하나여도 주계약 줄이 첫 줄이 아니면 첫 줄(특약) 상태로 읽어 주계약 실효 계약이 남았다 → 주계약 줄 먼저
    for r in rows:
        if MAIN_ROW.search(re.sub(r"\s", "", str(r.get("담보명", "")))):
            return r
    if len({str(r.get("보험시기", ""))[:10] for r in rows}) < 2:
        return rows[0]
    dated = [r for r in rows if str(r.get("보험시기", "")).strip()]
    return min(dated, key=lambda r: str(r.get("보험시기", ""))[:10]) if dated else rows[0]


def split_by_start(contracts):
    """같은 회사·상품명인데 가입일이 다르고, 가입일마다 주계약(기본계약) 줄이 따로 있으면 따로 가입한 계약이다.
    예: 교보 New암Ⅱ 두 건 → 한 열에 합치면 암진단 4000이 8000이 됐다 (사람 분석표는 두 열, 무한검증 9회차).
    주계약 줄이 한 날짜에만 있으면 나중에 붙인 특약이므로 지금처럼 한 계약으로 둔다 (가입일 다름 검토는 그대로)."""
    out = OrderedDict()
    for key, c in contracts.items():
        by = OrderedDict()
        for r in c["rows"]:
            by.setdefault(str(r.get("보험시기", ""))[:10], []).append(r)
        mains = [d for d, rs in by.items() if any(MAIN_ROW.search(re.sub(r"\s", "", str(r.get("담보명", "")))) for r in rs)]
        if len(by) < 2 or len(mains) < 2:
            out[key] = c
            continue
        mains.sort()
        group = OrderedDict((d, []) for d in sorted(mains))
        for d, rs in by.items():
            # 주계약 없는 날짜 줄(나중에 붙인 특약)은 그 앞의 가장 가까운 주계약 계약에 붙인다
            host = d if d in group else max([m for m in mains if m <= d], default=mains[0])
            group[host].extend(rs)
        for d, rs in group.items():
            first = next(r for r in rs if str(r.get("보험시기", ""))[:10] == d)
            out[(key[0], f"{key[1]}#{d}")] = {"회사": c["회사"], "상품": c["상품"], "시기": first["보험시기"],
                                              "종기": first["보험종기"], "납입": first.get("납입기간", ""),
                                              "보험료": first.get("보험료(원)", ""), "rows": rs, "silson": []}
    return out


def paid_up(start, years):
    try:
        y, m, d = (int(x) for x in str(start)[:10].split("-"))
        # 81회차: 전에는 날을 늘 28일로 잘라 29~31일 가입이면 사흘까지 일찍 '납입완료'가 됐다 → 그 달 말일까지만 자름
        end = date(y + years, m, min(d, calendar.monthrange(y + years, m)[1]))
        return end <= TODAY
    except ValueError:
        return False


def sector(company):
    # '신한라이프'·'처브라이프'처럼 이름에 '생명'이 없는 생명보험사도 있음 (2026-12-05 고객 10명 대조에서 발견)
    # 78회차: 'IBK연금보험'도 생명보험사 (이름에 생명·라이프가 없어 손해로 읽혀 사망이 질병사망·상해사망 칸으로 갔다)
    return "생명" if ("생명" in company or "라이프" in company or "연금보험" in company) else "손해"


def half(s):
    """전각 글자(（ＡＩＡ）２ 등)만 반각으로. 로마 숫자 Ⅱ·Ⅲ은 상품명 표기 그대로 둔다 (NFKC는 Ⅲ→III로 바꿈)."""
    return "".join(chr(ord(ch) - 0xFEE0) if 0xFF01 <= ord(ch) <= 0xFF5E else " " if ch == "　" else ch
                   for ch in str(s))


# 여러 모양의 줄표·물결 → '-'·'~' (무한검증 10회차: '1–5종'·'1∼5종'을 못 읽어 1~5종 칸이 비던 것 방지)
_DASHES = str.maketrans({"‐": "-", "‑": "-", "‒": "-", "–": "-", "—": "-", "―": "-", "−": "-",
                         "∼": "~", "〜": "~", " ": " ", "\t": " "})


def bkey(s):
    """보장명 비교용: 띄어쓰기 무시 (11회차: '기타 인보험(정액)담보'가 '기타인보험(정액)담보'로 오면 규칙이 안 맞던 것 방지)."""
    return re.sub(r"\s", "", str(s if s is not None else ""))


def clean_text(s):
    """담보명·보장명 글자 모양 맞추기: 전각 → 반각, 여러 줄표·물결 → '-'·'~', NBSP·탭 → 띄어쓰기.
    원본 27개에도 '８대폴립수술'·'（갱신형）'처럼 전각 담보명이 있다. 로마 숫자 Ⅱ·Ⅲ은 그대로."""
    return half(s).translate(_DASHES)


# 상품명 앞에 붙는 회사 상표 (회사명과 글자가 다른 것)
BRAND = {"ACE": ("Chubb", "처브"), "새마을금고": ("MG",), "AIA생명": ("AIA",), "DB손해": ("DB", "동부"),
         "신한라이프": ("신한",), "KB라이프생명": ("KB",), "KDB생명": ("KDB",)}
# 상품명 끝의 잡다한 꼬리 (SM님 2026-12-05: "최대한 알아보기는 되되 그 뒤에 잡다한 건 다 빼")
TAIL = [
    r"_.*$",                                              # _22A, _세만기, _1종_고지우량체 …
    r"\d+(\.\d+)*\s*(종|형)$",                            # 1종, 2형
    r"(기본|다이렉트|어린이|운전자용|표준|일반|고급|기본납입형)?플랜형?$",  # 기본플랜, 다이렉트플랜, 일반플랜형
    r"\d+세형$",                                           # 70세형
    r"(기본납입|납입면제)형$",
    r"無$",
    r"(해약|해지)환급금(일부|미)?(지급|환급)?형?$",           # 해약환급금일부지급형
    r"(일반|표준|가산|보장|납입면제강화|간편|일반심사|기본|적립|순수|만기환급|세만기|연만기|갱신|비갱신|무해지|저해지)형(계약)?$",
    r"(보장형)?계약$",
    r"\d\d(0[1-9]|1[0-2])(\.\d+)?$",                      # 판매시기 코드 2404, 2501.2
    r"\d\d\.\d\d$",                                       # 23.09
    r"[A-Za-z]?\d+\.\d+$",                                # 끝의 판번호 2.1, V2.0
    r"V\d+$",                                              # V2
    r"[Ⅰ-Ⅻ]표$",
    r"보험$",                                             # 끝의 '보험'
]
# '…보험Ⅴ', '…보험III' → '…Ⅴ' (세대 표시는 알아보는 데 필요하므로 남기고 '보험'만 뺀다)
ROMAN_TAIL = re.compile(r"보험([Ⅰ-Ⅻ]|III|II|IV|V)$")


def short_name(name, company):
    """분석표 상품명: 알아볼 수 있는 이름만 남기고 앞뒤 잡다한 것(무배당·회사명·괄호·종/형·플랜·판매코드·끝 '보험')을 뺀다.
    회사명을 빼서 '종신'처럼 두 글자만 남으면 회사명을 살린다 ('無삼성종신' → '삼성종신')."""
    s = _short(name, company, True)
    return s if len(s) >= 3 else _short(name, company, False)


def _short(name, company, drop_company):
    s = half(name)   # 전각 괄호·영문·숫자 → 반각 (그래야 괄호 빼기가 먹음)
    s = re.sub(r"\(무\)|무\)|무배당|^\s*無|^\s*무\s", "", s)
    base = re.sub(r"(생명|화재|손해보험|손해|손보|해상)$", "", company)
    for token in ((company, base) + BRAND.get(company, ())) if drop_company else ():
        if token:
            s = s.replace(token, "")
    # 맨 앞 종류 표시만 뺀다: '삼성화재 간편보험 새로고침' → '새로고침' (가운데 '건강보험 '은 이름의 일부라 둔다)
    s = re.sub(r"^\s*(건강|간편|운전자|종합|상해|어린이|실손의료|암)보험\s+", "", s)
    s = re.sub(r"\([^)]*(\)|$)", "", s)   # 괄호(닫히지 않은 괄호 포함)
    s = re.sub(r"\[[^\]]*(\]|$)", "", s)   # 82회차: 닫히지 않은 '['도 괄호처럼 뺀다
    s = re.sub(r"\s+", "", s)             # 사람 분석표는 띄어쓰기 없이 적음
    s = re.sub(r"^(손보|생명|화재)(?=.)", "", s.lstrip("無_-·"))   # 'KB손보 실손…'에서 남은 '손보'
    while True:                           # 끝 꼬리를 더 못 뺄 때까지
        before = s
        for pat in TAIL:
            t = re.sub(pat, "", s).rstrip("_-·")
            if len(t) >= 3:               # 두 글자 이하로 줄면 알아보기 어려워 그 꼬리는 남긴다 ('암보험')
                s = t
        t = ROMAN_TAIL.sub(r"\1", s)
        if len(t) >= 3:
            s = t
        if s == before:
            break
    return s


MUTUAL = {"새마을금고", "우체국"}
# 상품명 글자 → 분류 (사람 분석표 44개에서 쓴 값: 건강·운전자·종신·실손·치아·화재·재물·여행자 …)
KIND_WORDS = [("실손", "실손"), ("치아", "치아"), ("재물", "재물"), ("화재", "화재"), ("무사고", "화재"),
              ("여행", "여행자"), ("종신", "종신"), ("연금", "연금"), ("저축", "저축"), ("변액", "변액")]


def guess_kind(product, sect):
    """상품사전에 분류가 없을 때 상품명으로 분류를 정한다. 해당 글자가 없으면 '건강'
    (사람 분석표에서 가장 많이 쓴 값: 생명(건강) 78, 손해(건강) 73)."""
    # 회사 이름 속 글자(삼성'화재'·현대해상'화재')로 '화재'가 되지 않게 회사 이름은 빼고 본다
    p = re.sub(r"(삼성|메리츠|흥국|현대해상|한화|롯데|동부|LIG|그린)화재", "", half(product))
    if sect == "손해" and "종합" in p and not any(w in p for w in ("실손", "치아", "여행")):
        # SM님 2026-12-06 (여쭐 것 3번): 손해보험 상품명에 '종합'이 있으면 손해(종합) (생활종합 화재보험은 상품사전에 '화재')
        return "종합"
    for word, kind in KIND_WORDS:
        if word in p:
            return kind
    return "건강"


def pay_period(text):
    """'30년(월납)' → (30, False), '0년(일시납)' → (0, True)"""
    m = re.match(r"(\d+)년", str(text))
    lump = "일시납" in str(text)
    return (int(m.group(1)) if m else None), lump


def insurance_age(birth, start):
    """보험나이: 만 나이에서 마지막 생일 뒤 6개월이 지났으면 1살 더한다."""
    d = date.fromisoformat(start)
    age = d.year - birth.year - ((d.month, d.day) < (birth.month, birth.day))
    # 80회차: 날이 그 달에 없으면 그 달 말일로. 전에는 2월 29일생이 평년 가입이면 멈췄고(ValueError),
    # 6개월 뒤를 늘 28일로 잘라 29~31일생은 이틀까지 일찍 한 살 더했다 (3월 31일생 9월 29일 가입 → +1)
    def day_in(y, mo):
        return date(y, mo, min(birth.day, calendar.monthrange(y, mo)[1]))
    last = day_in(birth.year + age, birth.month)
    m = last.month + 6
    half = day_in(last.year + (m - 1) // 12, (m - 1) % 12 + 1)
    return age + (1 if d >= half else 0)


def maturity_text(start, end, pay_text, birth, review, label):
    if str(pay_text).startswith("종신"):
        return "전기납"
    years, lump = pay_period(pay_text)
    lifelong = str(end).startswith("9999")
    if lifelong:
        mat = "종신"
    else:
        ys, ye = str(start)[:4], str(end)[:4]
        if not (ys.isdigit() and ye.isdigit()):
            # 47회차: 가입일·종기를 못 읽으면 프로그램이 멈추던 것 → 납만기를 비우고 검토로 알림
            review.append((label, "납만기", f"보험시기·종기를 읽지 못해 납만기를 비움: {start or '(빈칸)'} ~ {end or '(빈칸)'}", ""))
            return ""
        span = int(ye) - int(ys)
        if years is not None and span == years:
            mat = f"{span}년"
        elif lump and span <= 5:
            # 일시납 단기 계약(단체상해 1년 등)은 나이가 아니라 기간으로 (전엔 '33세'처럼 적었음)
            mat = f"{span}년"
        elif birth:
            age = insurance_age(birth, str(start)[:10]) + span
            mat = f"{age}세"
            if age > 110:
                # 9회차: 사람 분석표 '100세'인데 111세가 나온 계약 1건. 피보험자가 고객과 다른 계약(자녀 등)일 수 있다
                review.append((label, "납만기", f"만기 나이가 {age}세로 나옴: 피보험자가 고객과 다른 계약인지 확인해 주세요", ""))
        else:
            mat = f"{span}년"
            review.append((label, "납만기", "생년월일이 없어 만기를 '년'으로 적음", ""))
    if lump:
        return mat
    if years is None:
        review.append((label, "납만기", f"납입기간을 읽지 못함: {pay_text}", ""))
        return mat
    if mat == f"{years}년":
        return f"{years}년/{years}년"
    return f"{years}년/{mat}"


# ------------------------------------------------------------------ 규칙 적용
def bundle_key(target, damb):
    """'묶음최대'의 묶음 이름 (SM님 2026-12-05).
    표적항암: 최초 1회형과 '계속받는'형은 따로(둘 다 더함), 일반암·갑상선암·기타피부암처럼 부위만 다른 줄은 한 묶음(큰 값).
    소액암: 같은 특약의 갑상선암·기타피부암·경계성종양·제자리암·대장점막내암 줄은 한 묶음(큰 값), 다른 특약끼리는 더함."""
    # 61회차: 전각 괄호를 반각으로 맞춘다 (같은 특약 줄이 '（갱신형）'·'(갱신형)'으로 섞이면 묶음이 갈려 더해졌다)
    n = re.sub(r"\s", "", half(str(damb)))
    if "표적" in str(target):
        return "계속" if "계속" in n else "최초"
    # 괄호는 남긴다: 동양생명 '소액암진단비특약F(A1)'·'F(삭감없음)'처럼 괄호만 다른 별도 특약은 더해야 함(사람 분석표)
    n = re.sub(r"갑상[선샘]암|기타피부암|경계성종양|제자리암|상피내암|대장점막내암", "", n)
    # '제자리암(상피내암)진단' → 빈 괄호 정리. 61회차: '특약(제자리암(상피내암))'처럼 겹친 괄호는 '(())'가 남아
    # 한 번 지우면 '()'가 또 남았다(같은 특약이 두 묶음으로 갈려 더해짐) → 더 지울 것이 없을 때까지
    while True:
        m = re.sub(r"\(\)|\[\]", "", n)
        if m == n:
            break
        n = m
    return re.sub(r"(진단비?|치료보험금)$", "", n)


def match_jeongaek(rules, row, sect):
    name = bkey(row.get("보장명", ""))
    damb = str(row.get("담보명", ""))
    fallback = (None, None)
    for i, r in enumerate(rules):
        if bkey(r["보장명"]) != name:
            continue
        if r["업권(생명/손해, 비우면 전체)"] and r["업권(생명/손해, 비우면 전체)"] != sect:
            continue
        # 규칙 글자도 원문과 같은 모양으로 맞춘다 (나중에 매핑사전에 전각·다른 물결을 써도 어긋나지 않게, 11회차)
        inc = bkey(clean_text(r["담보명에 포함"] or ""))
        exc = bkey(clean_text(r["담보명에 미포함"] or ""))
        d = bkey(damb)
        if inc and inc not in d:
            continue
        if exc and exc in d:
            continue
        if inc and r["처리"] == "제외" and negated_word(inc, damb):
            # SM님 2026-12-06 (여쭐 것 8번): '다빈치로봇 암수술비(갑상선암 및 전립선암 제외)'처럼 빼기 규칙 글자가
            # '(…제외)' 괄호 안에만 있으면 그 담보는 오히려 그 글자를 '뺀' 담보다 → 빼기 규칙을 건너뛰고 다음 규칙(다빈치 칸)으로.
            # 뒤에 맞는 규칙이 없으면 전처럼 이 빼기 규칙을 쓰고 '뜻이 반대일 수 있음' 알림을 띄운다.
            if fallback[0] is None:
                fallback = (i + 2, r)
            continue
        return i + 2, r
    return fallback


def negated_word(word, text):
    """29회차: 규칙 글자(word)가 담보명(text) 안에서 '(갑상선암및전립선암제외)'처럼 '…제외'로 끝나는 괄호 안에만 있으면 True.
    이런 줄은 규칙 글자와 뜻이 반대다(갑상선암을 '뺀' 담보). 띄어쓰기는 없앤 글자로 비교한다."""
    word, text = bkey(word), bkey(text)
    hits = [m.start() for m in re.finditer(re.escape(word), text)] if word else []
    if not hits:
        return False

    def neg(i):
        after = text[i + len(word):i + len(word) + 2] == "제외"   # 괄호 밖 '갑상선암제외' 꼴
        depth, start = 0, None
        for j in range(i - 1, -1, -1):
            if text[j] in ")]":
                depth += 1
            elif text[j] in "([":
                if depth == 0:
                    start = j
                    break
                depth -= 1
        if start is None:
            return after
        depth, end = 0, len(text)
        for j in range(start + 1, len(text)):
            if text[j] in "([":
                depth += 1
            elif text[j] in ")]":
                if depth == 0:
                    end = j
                    break
                depth -= 1
        return after or text[start + 1:end].endswith("제외")
    return all(neg(i) for i in hits)


def match_silson(rules, row):
    content, kind, typ = str(row.get("보장내용", "")), str(row.get("담보특성", "")), str(row.get("보험종목명", ""))
    for i, r in enumerate(rules):
        a, b, c = (str(r["보장내용에 포함"]).strip(), str(r["담보특성에 포함"]).strip(), str(r["보험종목에 포함"]).strip())
        sp = lambda x: re.sub(r"\s", "", clean_text(x))   # 전각·여러 줄표도 같은 글자로 (10회차)
        if a and sp(a) not in sp(content):
            continue
        if b and sp(b) not in sp(kind):
            continue
        if c and sp(c) not in sp(typ):
            continue
        return i + 2, r
    return None, None


def premium_text(c):
    years, lump = pay_period(c["납입"])
    if lump:
        return "일시납"
    if years and paid_up(c["시기"], years):
        return "납입완료"
    if not c["rows"] and not str(c["보험료"]).strip():
        # 실손 탭에만 있는 계약(실손의료비·재물 등)은 원문에 보험료가 없다: 사람 분석표 10건 모두 '-' (8회차)
        return "-"
    v = num(c["보험료"])
    return int(v) if v is not None else ""


def read_layout(wb):
    """분석표에서 '구 분' 글자가 있는 열을 항목 열로 보고 나머지 위치를 계산한다."""
    cells = wb.read_cells(SHEET)
    label_col = None
    for ref, v in cells.items():
        if str(v).replace(" ", "") == "구분":
            col, _ = split_ref(ref)
            if label_col is None or col_to_num(col) < col_to_num(label_col):
                label_col = col
    if label_col is None:
        sys.exit("분석표에서 '구 분' 항목을 찾지 못했습니다.")
    lc = col_to_num(label_col)
    label_row = {}
    for ref, v in cells.items():
        col, row = split_ref(ref)
        if col == label_col and v not in (None, ""):
            label_row.setdefault(str(v).replace(" ", "").strip(), row)
    need = ["구분", "가입일", "납만기", "보험료합계", "1", "2", "3", "4", "5"]
    missing = [n for n in need if n not in label_row]
    if missing:
        sys.exit(f"분석표에서 항목을 찾지 못했습니다: {missing}")
    total = lc - 1
    return {"label_row": label_row, "total_col": num_to_col(total), "grade_col": num_to_col(total - 2),
            "contract_cols": [num_to_col(i) for i in range(2, total - 2)]}


def title_text(text, name, birth):
    """양식 제목 '"(~님 OOOOOO(생년월일) )" 님을 위한 비교분석표' → '"(홍길동님 720315)" 님을 위한 비교분석표'.
    사람이 만든 분석표 대부분이 이 모양. 이름이 없으면 '~님', 생년월일이 없으면 'OOOOOO'를 남겨 빈 곳이 보이게 한다."""
    who = f"{name.strip()}님" if name and name.strip() else "~님"
    ymd = birth.strftime("%y%m%d") if birth else "OOOOOO"
    return re.sub(r'"[^"]*"', lambda m: f'"({who} {ymd})"', str(text), count=1)


BLACK, RED, BLUE = "FF000000", "FFFF0000", "FF0000FF"


def paint_contract_colors(wb, layout, header):
    """계약 열의 글자색: 머리글(회사·상품명·구분·가입일·납만기)은 CI 계약 빨강, 실손 의료비가 들어간 계약 파랑
    (둘 다면 CI 빨강), 나머지 검정. 담보 칸(사망~보험료합계)은 검정, 단 CI+실손 계약은 실손 의료비 칸만 파랑.
    굵기 등 다른 서식은 양식 그대로."""
    lr = layout["label_row"]
    r_kind = lr["구분"]
    head_rows = range(r_kind - 2, lr["납만기"] + 1)
    body_rows = range(lr["납만기"] + 1, lr["보험료합계"] + 1)
    idx = wb.cell_index(SHEET)
    for col in layout["contract_cols"]:
        h = header.get(col, {})
        color = RED if h.get("CI") else BLUE if h.get("실손") else BLACK
        for row in head_rows:
            wb.set_font_color(SHEET, f"{col}{row}", color, idx)
        for row in body_rows:
            wb.set_font_color(SHEET, f"{col}{row}", BLACK, idx)
        if h.get("CI") and h.get("실손"):   # SM님 2026-12-07: CI 계약에 실손이 있으면 머리글은 빨강, 아래 실손 칸만 파랑
            for k in ("상해실손의료비", "질병실손의료비"):
                if lr.get(k):
                    wb.set_font_color(SHEET, f"{col}{lr[k]}", BLUE, idx)


def set_title(wb, name, birth):
    for ref, v in wb.read_cells(SHEET).items():
        s = str(v)
        if "님을 위한" in s and '"' in s:
            wb.set_value(SHEET, ref, title_text(s, name, birth))
            return ref
    return None


SILSON_NOTE_APPENDED = "실손 탭이 없어 정액 탭 아래에 붙은 실손 표를 읽었습니다"
LABEL_LINE_NOTE = "금액·보장명·날짜가 모두 빈 글자 줄(제목 등)은 담보가 아니라 건너뛰었습니다"
SILSON_NOTE_BROKEN ="실손 탭을 읽지 못해 실손 담보를 넣지 않았습니다. 원본 실손 탭을 확인해 주세요"


def read_silson(path, skipped=None):
    """실손 표 읽기 → (줄 목록, 검토 안내 또는 '').
    13회차: 전에는 실손 탭을 못 읽으면 아무 안내 없이 실손 담보가 통째로 빠졌다.
    - 실손 탭이 있으면 그것을 읽는다 (탭 이름 띄어쓰기·전각 무시).
    - 실손 탭이 없고 정액 탭 아래에 실손 표가 붙어 있으면 그것을 읽고 안내한다.
    - 실손 탭도 붙은 표도 없으면 실손이 없는 고객으로 보고 조용히 넘어간다 (예전과 같음).
    - 실손 탭은 있는데 머리글을 못 찾는 등 읽지 못하면 실손 없이 만들고 검토에 크게 알린다."""
    try:
        return read_table(path, "실손", skipped=skipped), ""
    except MissingSheet:
        pass
    except InputError:
        return [], SILSON_NOTE_BROKEN
    try:
        appended = read_table(path, "정액", table=1, skipped=skipped)
    except InputError:
        appended = []
    return (appended, SILSON_NOTE_APPENDED) if appended else ([], "")


def run(input_path, template_path, rules_path, out_path, birth, name=""):
    j_rules, s_rules, products, hier = load_rules(rules_path)
    j_skip, s_skip = [], []
    jeong = normalize_jeong(read_table(input_path, "정액", skipped=j_skip))
    sil, sil_note = read_silson(input_path, skipped=s_skip)

    wb = Workbook(template_path)
    layout = read_layout(wb)
    CONTRACT_COLS = layout["contract_cols"]
    review = []   # (계약, 분석표 칸, 내용, 원문 위치)
    if sil_note:
        review.append(("(파일)", "실손", sil_note, ""))
    for tab, nums in (("정액", j_skip), ("실손", s_skip)):
        if nums:   # 47회차: 제목 같은 글자 줄은 담보가 아니라 건너뛰되, 말없이 넘어가지 않게 알린다
            review.append(("(파일)", tab, f"{LABEL_LINE_NOTE} ({len(nums)}줄)",
                           ", ".join(f"{tab} {n}행" for n in nums[:5])))
    trace = []    # (원문 위치, 회사, 상품, 담보명, 보장명, 금액, 결과, 분석표 칸, 규칙 행)

    # 1) 계약 목록 (정액 탭 순서대로, 그다음 실손 탭에만 있는 계약)
    contracts = OrderedDict()
    for r in jeong:
        key = contract_key(r["회사명"], r["상품명"])
        if key not in contracts:
            contracts[key] = {"회사": company_name(r["회사명"]), "상품": r["상품명"], "시기": r["보험시기"], "종기": r["보험종기"],
                              "납입": r.get("납입기간", ""), "보험료": r.get("보험료(원)", ""), "rows": [], "silson": []}
        contracts[key]["rows"].append(r)
    contracts = split_by_start(contracts)
    for c in contracts.values():
        rep = head_row(c["rows"])
        if rep is not c["rows"][0]:
            c.update({"시기": rep["보험시기"], "종기": rep["보험종기"], "납입": rep.get("납입기간", ""),
                      "보험료": rep.get("보험료(원)", "")})
    for r in sil:
        key = contract_key(r["회사명"], r["상품명"])
        if key not in contracts:
            key = split_host(contracts, key, r) or same_contract(contracts, key, r) or key
        _, rule = match_silson(s_rules, r)
        if key not in contracts:
            # 자동차보험만 계약 열을 만들지 않는다. 재물·화재(우리집무사고 등)는 사람 분석표에도 계약 열이 있으므로
            # 담보가 전부 제외라도 계약(회사·상품명·가입일·납만기)은 적는다.
            if rule and rule["처리"] == "제외" and not rule["분석표 칸"] and "자동차" in str(r.get("보험종목명", "")):
                won = num(r.get("가입금액"))
                trace.append((f"실손 {r['_행']}행", r["회사명"], r["상품명"], r.get("보장내용", ""), r.get("담보특성", ""),
                              round(won / 10000, 2) if won is not None else "", "제외", "", _))
                continue
            contracts[key] = {"회사": company_name(r["회사명"]), "상품": r["상품명"], "시기": r["보험시기"], "종기": r["보험종기"],
                              "납입": "", "보험료": "", "rows": [], "silson": []}
        contracts[key]["silson"].append(r)

    # 만기가 지난 계약은 분석표에서 뺀다 (사용자 확정). 원문추적에는 제외로 남긴다.
    for key, c in list(contracts.items()):
        end = str(c["종기"])[:10]
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", end) and not end.startswith("9999") and end < TODAY.isoformat():
            label = f"{company_name(c['회사'])} {c['상품']}"
            review.append((label, "-", f"보험 종기({end})가 지나서 분석표에서 뺐습니다", ""))
            for r in c["rows"]:
                trace.append((f"정액 {r['_행']}행", c["회사"], c["상품"], r.get("담보명"), r.get("보장명"),
                              num(r.get("가입금액(만원)")), "제외", "", f"만기 지남({end})"))
            for r in c["silson"]:
                won = num(r.get("가입금액"))
                trace.append((f"실손 {r['_행']}행", c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"),
                              round(won / 10000, 2) if won is not None else "", "제외", "", f"만기 지남({end})"))
            del contracts[key]

    # 정상 담보가 하나도 없는 계약(모든 줄이 실효 등)도 분석표에서 뺀다.
    # SM님 2026-12-06 "정상계약만 하는거야". 사람 분석표 20쌍에서도 이런 계약 13건이 모두 빠져 있었다 (무한검증 9회차).
    # SM님 2026-12-06 "실효는 아예 넣지마": 주계약(정액 탭의 계약 첫 줄)이 실효·해지 등이면 남은 정상 특약까지 계약째 뺀다.
    # (현대 간편한333: 57줄 중 55줄 실효, 갱신형 특약 2줄만 정상 → 사람 분석표도 뺌.) 주계약이 정상이고 특약 몇 줄만
    # 실효면 지금처럼 정상 줄만 넣는다.
    for key, c in list(contracts.items()):
        rows = c["rows"] + c["silson"]
        main_st = status_of(head_row(c["rows"])) if c["rows"] else ""   # 49회차: 특약 줄이 앞에 와도 주계약 줄 상태
        if any(status_of(r) in ACTIVE_STATUS for r in rows) and main_st not in LAPSED_STATUS:
            continue
        states = sorted({status_of(r) for r in rows})
        label = f"{company_name(c['회사'])} {c['상품']}"
        if any(status_of(r) in ACTIVE_STATUS for r in rows):
            n_ok = sum(status_of(r) in ACTIVE_STATUS for r in rows)
            review.append((label, "-", f"주계약(첫 줄)이 '{main_st}'라 계약 전체를 분석표에서 뺐습니다 "
                           f"(남은 정상 줄 {n_ok}개 포함 — SM님 기준 '실효는 넣지 않음')", ""))
            for r in c["rows"]:
                trace.append((f"정액 {r['_행']}행", c["회사"], c["상품"], r.get("담보명"), r.get("보장명"),
                              num(r.get("가입금액(만원)")), "제외", "", f"주계약 {main_st}"))
            for r in c["silson"]:
                won = num(r.get("가입금액"))
                trace.append((f"실손 {r['_행']}행", c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"),
                              round(won / 10000, 2) if won is not None else "", "제외", "", f"주계약 {main_st}"))
            del contracts[key]
            continue
        review.append((label, "-", f"정상 담보가 없는 계약(상태 {'·'.join(states)})이라 분석표에서 뺐습니다", ""))
        for r in c["rows"]:
            trace.append((f"정액 {r['_행']}행", c["회사"], c["상품"], r.get("담보명"), r.get("보장명"),
                          num(r.get("가입금액(만원)")), "제외", "", f"정상 계약 아님({r.get('상태')})"))
        for r in c["silson"]:
            won = num(r.get("가입금액"))
            trace.append((f"실손 {r['_행']}행", c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"),
                          round(won / 10000, 2) if won is not None else "", "제외", "", f"정상 계약 아님({r.get('상태')})"))
        del contracts[key]

    clist = list(contracts.values())
    if len(clist) > len(CONTRACT_COLS):
        # 사람이 하던 대로 마지막 계약 칸 뒤에 열을 추가한다 (서식은 마지막 계약 칸을 복사)
        extra = len(clist) - len(CONTRACT_COLS)
        last = CONTRACT_COLS[-1]
        wb.insert_cols(SHEET, num_to_col(col_to_num(last) + 1), extra, style_from=last)
        layout = read_layout(wb)
        CONTRACT_COLS = layout["contract_cols"]
        review_note = f"계약이 {len(clist)}개라 계약 칸 {extra}개를 추가했습니다."
    else:
        review_note = ""
    if len(clist) > len(CONTRACT_COLS):
        review.append(("전체", "계약 열", f"계약이 {len(clist)}개인데 분석표 계약 칸은 {len(CONTRACT_COLS)}개입니다. "
                       f"{len(CONTRACT_COLS) + 1}번째 계약부터는 기입하지 않았습니다.", ""))

    # 2) 계약별 값 계산
    values = defaultdict(dict)   # 칸이름 → {열: 값}
    header = {}
    grade_totals = defaultdict(float)
    sil_bigger = set()   # (회사, 상품, 칸): 실손 합산 줄과 최대 줄이 같은 칸이라 큰 값을 넣은 곳 (16회차)
    notes = {}   # (열, 칸) → 금액 옆에 붙일 설명 ('25%체증형' 등, SM님 2026-12-06)
    for idx, c in enumerate(clist[:len(CONTRACT_COLS)]):
        col = CONTRACT_COLS[idx]
        label = f"{c['회사']} {c['상품']}"
        sect = sector(c["회사"])
        prod = find_product(products, c["상품"])
        acc = defaultdict(float)
        grades = defaultdict(dict)   # 종 → {"질병": 금액, "상해": 금액}
        alt = defaultdict(float)   # '대체': 전용 담보가 없을 때만 쓰는 값
        maxv = defaultdict(float)
        bmax = {}   # '묶음최대': (칸, 묶음) → 큰 값. 묶음끼리는 더한다
        bnames = defaultdict(list)   # (칸, 묶음) → [(담보명, 금액, 원문 행)] (25회차: 같은 이름 줄 알림)
        tonghap = []   # 제외된 통합암 부위별 금액 (암진단금이 비면 대표 금액으로 씀)
        nograde = []   # 종 번호 없는 질병종수술·상해종수술 한 줄 (5종 금액)
        lone = []      # '1-5종' 글자 없이 종 번호만 있는 줄 (예: '3종질병수술')
        flags = {}
        t0 = len(trace)   # 이 계약의 원문추적 시작 (금액 설명 붙이기에 씀)
        new_gips = 0   # '신깁스치료비' 금액 (일반 깁스와 따로 적음)
        lapsed = defaultdict(lambda: [0, 0])   # 효력 끝난 상태 → [정액 줄 수, 실손 줄 수] (30회차: 계약마다 한 줄로 알림)
        life_death = life_death_rows(c["rows"]) if sect == "생명" else None
        for r in c["rows"]:
            amt = num(r.get("가입금액(만원)"))
            src = f"정액 {r['_행']}행"
            st = status_of(r)
            if st in LAPSED_STATUS:
                lapsed[st][0] += 1
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "", f"상태 {st} (정상 담보만 기입)"))
                continue
            if st not in ACTIVE_STATUS:
                review.append((label, "-", f"상태가 '{st}'인 담보라 넣지 않음: {r.get('보장명')} / {r.get('담보명')} / {amt}", src))
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "검토 필요", "", f"상태 {st}"))
                continue
            if life_death and amt is not None and bkey(r.get("보장명", "")) in LIFE_DEATH_DIS + LIFE_DEATH_ACC:
                continue   # 생명보험 사망: 아래에서 일반사망·재해사망(추가분)으로 한꺼번에
            # (금액을 못 읽은 사망 줄은 아래 규칙 길로 가서 '금액을 읽지 못함' 검토에 오른다. 전에는 조용히 빠져 '누락 1'만 떴다, 12회차)
            gm = grade_in_name(r.get("담보명", ""), r.get("보장명", ""))
            if gm and "상급종합병원" in str(r.get("담보명", "")).replace(" ", ""):
                # 상급종합병원에서만 주는 추가 1~5종(KB 등)은 사람 분석표에 안 적음 (2026-12-05 대조)
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "",
                              "상급종합병원 한정 1~5종"))
                continue
            if gm and amt is not None and not GRADE_MARK.search(str(r.get("담보명", "")).replace(" ", "")):
                lone.append((gm[0], gm[1], amt, src, r))   # 아래에서 같은 종류 다른 종 줄이 있는지 보고 정함
                continue
            if gm and amt is not None:
                kind_, g = gm
                grades[g][kind_] = grades[g].get(kind_, 0) + amt
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "1~5종",
                              f"{g}종({kind_})", "담보명의 종 표시"))
                continue
            if (gm is None and bkey(r.get("보장명", "")) not in GRADE_BOJANG and "수술" in bkey(r.get("보장명", ""))
                    and other_grade_table(r.get("담보명", ""))):
                # 44회차: 보장명이 '기타수술' 등이면 규칙대로(대개 제외) 조용히 지나가므로, 1~5종 칸에 안 넣었다고 알린다
                review.append((label, "1~5종 수술", f"1~5종이 아닌 분류표(예: 8종·1~3종) 수술이라 1~5종 칸에 넣지 않음 "
                               f"(보장명 '{r.get('보장명')}' 규칙대로): {r.get('담보명')} / {amt if amt is None else f'{gtxt(amt)}'} — 원문 확인", src))
            if ("교보" in c["회사"] and bkey(r.get("담보명", "")) == "주계약"
                    and bkey(r.get("보장명", "")) in KYOBO_MAIN_SKIP):
                # SM님 2026-12-06 (여쭐 것 6번): 교보 CI·통합 상품 주계약의 급성심근경색·뇌졸중 진단은 빼고 특약 금액만 (사람 분석표 4계약)
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "",
                              "교보 주계약 진단 빼기 (SM님 2026-12-06)"))
                continue
            line, rule = match_jeongaek(j_rules, r, sect)
            if rule is None:
                review.append((label, "-", f"매핑사전에 없는 보장명: {r.get('보장명')} / 담보명: {r.get('담보명')} / {amt}", src))
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "검토 필요", "", ""))
                continue
            how, target = rule["처리"], rule["분석표 칸"]
            inc = clean_text(rule.get("담보명에 포함") or "")
            if inc and negated_word(inc, clean_text(r.get("담보명", ""))):
                # 29회차: 규칙 글자가 '(…제외)' 안에만 있다 → 규칙대로 처리하되 뜻이 반대일 수 있다고 알림 (SM님께 여쭐 것 8번)
                review.append((label, target or "-", f"담보명의 '{inc}'이(가) '…제외' 괄호 안에 있어 규칙(매핑사전 {line}행 "
                               f"'{inc}' → {how}{' ' + target if target else ''})과 뜻이 반대일 수 있음: {r.get('담보명')} / "
                               f"{amt if amt is None else f'{gtxt(amt)}'} — 원문 확인", src))
            if how == "제외":
                dn = str(r.get("담보명", "")).replace(" ", "")
                # 17회차: 진단 줄만 (상급종합병원 '통합암직접치료' 같은 수술 줄이 암진단금으로 들어가지 않게)
                if "통합암" in dn and "두경부" not in dn and amt and "진단" in str(r.get("보장명", "")):
                    tonghap.append((amt, src))
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "", line))
                continue
            if amt is None:
                review.append((label, target, f"금액을 읽지 못함: {shown_raw(r.get('가입금액(만원)'))}", src))
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), r.get("가입금액(만원)"),
                              "검토 필요", target, line))
                continue
            if how == "합산":
                if target == "깁스치료비" and "신깁스" in str(r.get("담보명", "")).replace(" ", ""):
                    new_gips += amt   # 아래에서 '50(신깁스200)' 표기 (SM님 2026-12-06 '사람 분석표처럼')
                else:
                    acc[target] += amt
                sp = SPECIAL_INPATIENT.search(re.sub(r"\s", "", str(r.get("담보명", ""))))
                if target in ("질병입원", "상해입원") and sp:
                    # 26회차: 상급종합병원·1인실·중환자실·간병 입원일당은 보장명이 따로 있으면 빼는데(매핑사전),
                    # 일반 입원일당 보장명으로 오면 말없이 더해졌다 → 넣되 알린다
                    review.append((label, target, f"'{sp.group(0)}' 입원일당으로 보이는데 보장명이 일반 입원일당이라 넣음: "
                                   f"{r.get('담보명')} / {gtxt(amt)} — 특수 입원일당이면 빼 주세요 (원문 확인)", src))
            elif how == "대체":   # 같은 칸을 합산하는 다른 담보가 없을 때만 (아래 '대체'에서 정함)
                alt[target] += amt
            elif how == "최대":
                maxv[target] = max(maxv[target], amt)
            elif how == "묶음최대":
                k = (target, bundle_key(target, r.get("담보명", "")))
                bmax[k] = max(bmax.get(k, 0), amt)
                bnames[k].append((bkey(r.get("담보명", "")), amt, src))
            elif how == "Y(금액)":
                acc[target] += amt
                flags[target] = "Y(금액)"
            elif how == "1~5종":
                kind_ = GRADE_BOJANG.get(bkey(r.get("보장명", "")), "질병")
                ratios = prod.get("비율")
                # 22회차: 상품 비율표가 있어도 8종 같은 다른 분류표 줄이나 종 번호가 둘인 줄은 비율로 나누지 않고 검토
                # (전에는 비율 상품이면 '재해8종수술'도 1~5종 칸에 말없이 나눠 넣었다)
                if other_grade_table(r.get("담보명", "")):
                    review.append((label, "1~5종 수술", f"1~5종이 아닌 분류표(예: 8종·1~3종) 수술: {r.get('담보명')} / {gtxt(amt)}", src))
                    trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "검토 필요", target, line))
                    continue
                dn = re.sub(r"\s", "", str(r.get("담보명", "")))
                # 71회차: '1-5종' 표시 없이 '(2종·3종)'처럼 번호가 둘 이상이어도 같다 (전에는 5종 한 줄로 관례표에 넣거나,
                # 같은 종류 종별 줄이 있으면 말없이 뺐다)
                if (GRADE_MARK.search(dn) and grade_numbers(dn)) or len(grade_numbers(dn)) > 1:
                    # 20회차: '1-5종' 표시와 종 번호가 있는데 번호가 둘 이상이라 하나로 못 읽음 → 5종으로 넣지 않고 검토
                    review.append((label, "1~5종 수술", f"1~5종 수술인데 종 번호를 하나로 읽지 못함"
                                   f"({'·'.join(sorted(grade_numbers(dn)))}종): {r.get('담보명')} / {gtxt(amt)} — 직접 넣어 주세요", src))
                    trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "검토 필요", target, line))
                    continue
                # 종 번호 없는 한 줄: 금액을 5종으로 보고 1~4종은 관례표로, 상품사전 비율이 있으면 비율로
                # (같은 계약에 종별 줄이 있으면 그것을 씀). 56회차: 전에는 비율 상품이면 종별 줄이 있어도 비율 값을
                # 또 더해 두 번 셌다(비율 없는 상품은 14회차부터 뺌) → 아래에서 같은 기준으로 정한다.
                nograde.append((kind_, amt, src, r, line, ratios))
                continue
            else:
                review.append((label, target, f"알 수 없는 처리 방법: {how}", src))
                continue
            trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, how, target, line))

        sil_acc = defaultdict(float)
        fine_kinds = defaultdict(set)
        for r in c["silson"]:
            line, rule = match_silson(s_rules, r)
            src = f"실손 {r['_행']}행"
            amt_won = num(r.get("가입금액"))
            amt = round(amt_won / 10000, 2) if amt_won is not None else None
            st = status_of(r)
            if st in LAPSED_STATUS:
                lapsed[st][1] += 1
                trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), amt, "제외", "", f"상태 {st} (정상 담보만 기입)"))
                continue
            if st not in ACTIVE_STATUS:
                review.append((label, "-", f"상태가 '{st}'인 실손 담보라 넣지 않음: {r.get('보장내용')} / {amt}만원", src))
                trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), amt, "검토 필요", "", f"상태 {st}"))
                continue
            desc = f"{r.get('보장내용')} / {r.get('담보특성')}"
            if rule is None:
                review.append((label, "-", f"실손규칙에 없는 담보: {desc} / {amt}만원", src))
                trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), amt, "검토 필요", "", ""))
                continue
            how, target = rule["처리"], rule["분석표 칸"]
            if how == "제외":
                trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), amt, "제외", "", line))
                continue
            if amt is None and how != "Y":
                # 16회차: 전에는 못 읽은 금액을 0으로 더해 칸에 0이 적히고 안내도 없었다 (정액은 검토로 감)
                review.append((label, target, f"실손 금액을 읽지 못함: {shown_raw(r.get('가입금액'))} ({desc})", src))
                trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), r.get("가입금액"),
                              "검토 필요", target, line))
                continue
            # 분석표 칸을 쉼표로 여러 개 적으면 모두에 넣음 (예: '상해+질병' 통합 실손 → 상해실손·질병실손 둘 다)
            for t in [x.strip() for x in str(target or "").split(",") if x.strip()]:
                if how == "합산":
                    sil_acc[t] += amt
                elif how == "최대":   # 같은 담보가 급여·비급여 등 두 줄로 와도 한 번만
                    maxv[t] = max(maxv[t], amt)
                elif how == "대체":
                    alt[t] += amt
                elif how == "Y":
                    flags[t] = "Y"
                    if t == "운전자특약" and "벌금" in str(r.get("보장내용", "")):
                        # SM님 2026-12-06 (여쭐 것 2번): 사람 분석표처럼 'Y(대인,대물)' — 벌금 담보의 대인·대물 종류를 함께
                        fine_kinds[t] |= {w for w in ("대인", "대물") if w in str(r.get("보장내용", ""))}
            trace.append((src, c["회사"], c["상품"], r.get("보장내용"), r.get("담보특성"), amt, how, target, line))
        # 16회차: 같은 계약·같은 실손 칸에 '합산' 줄(입원의료비)과 '최대' 줄(입원+통원)이 함께 있으면
        # 전에는 최대 값이 합산 값을 말없이 덮었다(합산이 더 커도). 같은 실손을 두 모양으로 적은 것으로 보고
        # 큰 값 하나를 넣고 검토로 알린다. 칸별 대조도 이 칸은 '합산 줄 합과 최대 줄 중 큰 값'으로 본다.
        for t, v in sil_acc.items():
            if t in maxv:
                big = max(v, maxv[t])
                review.append((label, t, f"같은 계약에 실손 입원의료비 줄(합 {gtxt(v)})과 입원+통원 줄(최대 {gtxt(maxv[t])})이 함께 있어 "
                               f"큰 값 {gtxt(big)}을 넣음 — 원문 확인", ""))
                maxv[t] = big
                sil_bigger.add((c["회사"], c["상품"], t))
            else:
                acc[t] += v
        for st, (nj, ns) in lapsed.items():
            parts = [f"정액 {nj}줄"] * bool(nj) + [f"실손 {ns}줄"] * bool(ns)
            review.append((label, "-", f"상태가 '{st}'인 담보 {'·'.join(parts)}은 넣지 않았습니다 — 정상 담보만 기입 "
                           f"(줄마다는 검토리포트 '원문추적'에 있음)", ""))

        # 생명보험 사망: 일반사망 = 질병사망 합, 재해사망 = 상해사망 합 − 질병사망 합 (재해일 때 더 받는 몫, 0 이하면 비움)
        if life_death:
            dis_rows, acc_rows = life_death
            dis = sum(num(r.get("가입금액(만원)")) or 0 for r in dis_rows)
            extra = sum(num(r.get("가입금액(만원)")) or 0 for r in acc_rows) - dis
            acc["일반사망"] += dis
            if extra > 0:
                acc["재해사망"] += extra
            for r in dis_rows:
                line = match_jeongaek(j_rules, r, sect)[0] or "-"
                trace.append((f"정액 {r['_행']}행", c["회사"], c["상품"], r.get("담보명"), r.get("보장명"),
                              num(r.get("가입금액(만원)")), "합산", "일반사망", f"{line} {LIFE_DIS_NOTE}"))
            for r in acc_rows:
                line = match_jeongaek(j_rules, r, sect)[0] or "-"
                # '재해 추가분': 칸 값은 (이 줄들 합 − 질병사망 합). '합산'으로 적으면 칸별 합계 대조가 원문 금액
                # 그대로 더해 불일치로 잡음(1.0.12 문제) → 아래 대조에서 따로 뺄셈해 확인
                trace.append((f"정액 {r['_행']}행", c["회사"], c["상품"], r.get("담보명"), r.get("보장명"),
                              num(r.get("가입금액(만원)")), LIFE_EXTRA if extra > 0 else "제외", "재해사망" if extra > 0 else "",
                              f"{line} (생명 사망: 재해사망 = 상해사망 합 − 질병사망 합 {gtxt(extra)})"))
        # '1-5종' 글자 없이 종 번호만 있는 줄: 같은 종류의 다른 종 줄이 함께 있으면 1~5종 표로 보고 넣고, 혼자면 검토로
        for kind_, g, amt, src, r in lone:
            others = {gg for gg, kinds in grades.items() if kinds.get(kind_)}
            others |= {g2 for k2, g2, _, _, _ in lone if k2 == kind_}
            if len(others - {g}) >= 1:
                grades[g][kind_] = grades[g].get(kind_, 0) + amt
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "1~5종",
                              f"{g}종({kind_})", "담보명의 종 표시 (같은 종류 다른 종 줄 있음)"))
                continue
            review.append((label, "1~5종 수술", f"1~5종 표인지 알 수 없는 수술이라 넣지 않음: {r.get('담보명')} / "
                           f"{gtxt(amt)} ('1-5종' 표시 없이 {g}종 한 줄) — 약관 확인 후 직접 넣어 주세요", src))
            trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "검토 필요", "1~5종",
                          f"{g}종 한 줄, 1~5종 표인지 모름"))
        # 종 번호 없는 종수술 한 줄: 같은 계약에 그 종류(질병/상해)의 종별 줄이 있으면 빼고, 없으면 5종 금액 + 1~4종 관례표
        # 14회차: '종별 줄 있음'은 종 번호 있는 줄만 보고 미리 정한다. 전에는 종 번호 없는 특약이 둘이면
        # 첫 줄이 채운 값을 '종별 줄'로 잘못 보고 둘째 줄을 빼서(안내도 틀림) 금액이 모자랐다. 이제 줄마다 더한다
        # (종 번호 있는 줄을 특약끼리 더하는 것과 같게).
        has_kind = {k for kinds in grades.values() for k, v in kinds.items() if v}
        for kind_, amt, src, r, line, ratios in nograde:
            if not amt:
                # 23회차: 가입금액 0인 줄은 넣을 것이 없다 (전에는 '0을 5종으로 넣고 … (0/0/0/0/0)' 검토가 떴다)
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "",
                              f"{line} (가입금액 0)"))
                continue
            if kind_ in has_kind:
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "제외", "",
                              f"{line} (같은 계약에 {kind_} 종별 줄 있음)"))
                continue
            if ratios:
                for g, ratio in enumerate(ratios, start=1):
                    grades[g][kind_] = grades[g].get(kind_, 0) + round(amt * ratio, 2)
                trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "1~5종",
                              f"1~5종({kind_}) 상품사전 비율", line))
                continue
            for g, v in enumerate(grades_from_5(sect, amt), start=1):
                grades[g][kind_] = grades[g].get(kind_, 0) + v
            review.append((label, "1~5종 수술", f"{kind_}종수술 {gtxt(amt)}을 5종으로 넣고 1~4종은 일반적인 표로 채움 "
                           f"({'/'.join(f'{gtxt(v)}' for v in grades_from_5(sect, amt))}) — 약관 확인 권장", src))
            trace.append((src, c["회사"], c["상품"], r.get("담보명"), r.get("보장명"), amt, "1~5종",
                          f"5종({kind_}) + 1~4종 관례표", line))
        # 종별 줄이 5종 하나뿐이면(예: '[통합간편]상해1~5종수술비(5종)', 메리츠 '[질병5종]') 1~4종도 관례표로
        for kind_ in ("질병", "상해"):
            have = {g for g, kinds in grades.items() if kinds.get(kind_)}
            if have == {5}:
                amt5 = grades[5][kind_]
                for g, v in enumerate(grades_from_5(sect, amt5)[:4], start=1):
                    grades[g][kind_] = v
                review.append((label, "1~5종 수술", f"{kind_} 5종 줄({gtxt(amt5)})만 있어 1~4종은 일반적인 표로 채움 "
                               f"({'/'.join(f'{gtxt(v)}' for v in grades_from_5(sect, amt5))}) — 약관 확인 권장", ""))
            elif have and have != {1, 2, 3, 4, 5}:
                # 14회차: 일부 종만 있으면(예: 3·5종) 나머지 칸이 말없이 비었다 → 값은 원문 그대로, 검토로 알림
                miss = sorted({1, 2, 3, 4, 5} - have)
                review.append((label, "1~5종 수술", f"{kind_} 1~5종 중 일부 종만 있음({'·'.join(map(str, sorted(have)))}종): "
                               f"{'·'.join(map(str, miss))}종 칸은 비움 — 약관 확인 권장", ""))

        # 묶음최대: 같은 특약 안 여러 줄(갑상선·기타피부암…)은 큰 값 하나, 다른 특약끼리는 더한다
        for (target, _), v in bmax.items():
            acc[target] += v
        # 25회차: 부위 글자 없이 이름까지 똑같은 줄이 금액만 달리 여럿이면(교보 '소액암진단특약(갱신형)Ⅲ' 400/800/400)
        # 부위별 줄인지 따로 가입한 것인지 이름으로는 알 수 없다 → 지금처럼 큰 값을 넣되 검토로 알린다 (사람 1건은 더함)
        for (target, _), lst in bnames.items():
            for nm, cnt in Counter(n for n, _, _ in lst).items():
                amts = [a for n, a, _ in lst if n == nm]
                if cnt >= 2 and len(set(amts)) > 1:
                    review.append((label, target, f"이름이 같은 줄 {cnt}개(금액 {'/'.join(f'{gtxt(a)}' for a in amts)})를 "
                                   f"부위별 줄로 보고 큰 값 {gtxt(max(amts))}만 넣음 — 따로 가입한 것이면 더해 주세요 (원문 확인)",
                                   ", ".join(s for n, _, s in lst if n == nm)))

        # 통합암(부위별)만 있고 '암진단' 줄이 없으면 가장 흔한 금액 하나를 암진단금으로 (SM님 2026-12-05)
        if tonghap and not acc.get("암진단금") and not maxv.get("암진단금"):
            cnt = Counter(a for a, _ in tonghap)
            rep = min(cnt, key=lambda a: (-cnt[a], a))
            acc["암진단금"] = rep
            review.append((label, "암진단금", f"'암진단' 줄이 없어 통합암 부위별 금액 중 가장 흔한 {gtxt(rep)}을 넣음 (원문 확인)",
                           ", ".join(s for _, s in tonghap)))
            trace.append((tonghap[0][1], c["회사"], c["상품"], "통합암 대표 금액", "", rep, "합산", "암진단금",
                          TONGHAP_NOTE))

        # 대체: 같은 칸을 합산하는 전용 담보가 있으면 버리고, 없으면 합산으로 쓴다
        for target, v in alt.items():
            use = target not in acc
            if use:
                acc[target] = v
            for i, t in enumerate(trace):
                if t[1:3] == (c["회사"], c["상품"]) and t[6] == "대체" and t[7] == target:
                    trace[i] = t[:6] + (("합산", target, t[8]) if use else
                                        ("제외", "", f"{t[8]} (대체: 전용 담보 있음)"))

        # 상위우선: 넓은 칸이 있으면 좁은 칸은 비움 (원문추적에는 제외로 남김)
        for broad, narrow in hier:
            if (acc.get(broad) or maxv.get(broad)) and narrow in acc:
                del acc[narrow]
                for i, t in enumerate(trace):
                    if t[1:3] == (c["회사"], c["상품"]) and t[6] == "합산" and t[7] == narrow:
                        trace[i] = t[:6] + ("제외", "", f"{t[8]} (상위우선: {broad} 있음)")

        for g, kinds in grades.items():
            # 22회차: 비율·소수 금액을 여러 줄 더하면 0.15000000000000002 같은 찌꺼기가 생겨 질병=상해인데도
            # '(질병,상해)'로 못 묶였다 → 소수 둘째 자리로 맞춘 뒤 비교·기입
            kinds = {k: round(v, 2) for k, v in kinds.items()}
            if ((sect == "생명" or c["회사"] in COMBINED_GRADE_COMPANY)
                    and kinds.get("질병") and kinds.get("질병") == kinds.get("상해")):
                # 생보 1~5종은 질병·재해 같은 표 → 사람 분석표처럼 '10(질병,상해)'
                values[f"{g}종"][col] = f"{gtxt(kinds['질병'])}(질병,상해)"
            else:
                values[f"{g}종"][col] = " ".join(f"{gtxt(kinds[k])}({k})" for k in ("질병", "상해") if kinds.get(k))
            for k, v in kinds.items():
                grade_totals[(g, k)] += v

        for k, v in acc.items():
            values[k][col] = f"Y({gtxt(v)})" if flags.get(k) == "Y(금액)" else v
        for k, v in maxv.items():
            values[k][col] = v
        for k, v in flags.items():
            if v == "Y":
                kinds_ = [w for w in ("대인", "대물") if w in fine_kinds.get(k, ())]
                values[k][col] = f"Y({','.join(kinds_)})" if kinds_ else "Y"
        # 깁스: 일반 깁스와 신깁스가 같이 있으면 사람 분석표처럼 '50(신깁스200)', 신깁스만 있으면 금액 그대로
        if new_gips:
            base = acc.get("깁스치료비")
            values["깁스치료비"][col] = f"{gtxt(base)}(신깁스{gtxt(new_gips)})" if base else new_gips
        # SM님 2026-12-06 (여쭐 것 5번): 칸에 들어간 담보명의 '25%체증형'·'15대특정암'을 금액 옆에 붙여 보인다
        # ('1000(25%체증형)'). 값은 숫자 그대로 두고 표시 형식만 바꿔 합계·대조는 그대로.
        # 칸에 들어간 줄 모두에 같은 설명이 있을 때만 붙인다 (KB 표적항암처럼 '3대특정암'+림프종+나머지 묶음에 한 줄 설명만 붙지 않게)
        words = {}
        for t in trace[t0:]:
            if t[6] in ("합산", "최대", "묶음최대") and t[7]:
                ws = amount_notes(t[3])
                words[t[7]] = ws if t[7] not in words else [w for w in words[t[7]] if w in ws]
        for k, ws in words.items():
            if ws and isinstance(values.get(k, {}).get(col), (int, float)):
                notes[(col, k)] = ",".join(ws)

        # 머리글
        has_death = any(bkey(r.get("보장명")) == "질병사망" for r in c["rows"])
        is_ci = "CI" in c["상품"].upper() or any("CI" in str(r.get("담보명", "")).upper() for r in c["rows"])
        if prod.get("분류"):
            kind = prod["분류"]
        elif "운전자" in c["상품"]:
            kind = "운전자"
        elif sect == "생명" and str(c["종기"]).startswith("9999") and has_death and is_ci:
            kind = "CI종신"
        elif sect == "생명" and "변액" in c["상품"]:
            kind = "변액"
        elif sect == "생명" and "치매" in c["상품"]:
            kind = "치매"
        elif sect == "생명" and str(c["종기"]).startswith("9999") and "종신" in c["상품"]:
            kind = "종신"
        else:
            kind = guess_kind(c["상품"], sect)
        if c["회사"] in MUTUAL:   # 사람 분석표: 새마을금고·우체국 계약은 분류를 '공제회'로 적음
            kind = "공제회"
        _, lump = pay_period(c["납입"])
        starts = sorted({str(r.get("보험시기", ""))[:10] for r in c["rows"] + c["silson"]} - {""})
        if len(starts) > 1:
            review.append((label, "가입일", f"같은 상품에 가입일이 다른 줄이 있음({', '.join(starts)}). "
                           "나중에 붙인 특약이면 그대로, 따로 가입한 계약이면 나눠야 합니다", ""))
        if not str(c["납입"]).strip() and not c["rows"]:
            pass   # 실손 탭에만 있는 계약(실손의료비·재물 등): 납만기 '1년갱신' (사람 분석표 26건 모두 이 표기)
        elif not str(c["납입"]).strip():
            review.append((label, "납만기", "원문에서 납입기간을 찾지 못해 납만기를 비워 둠", ""))
        if not str(c["보험료"]).strip() and not lump and c["rows"]:
            review.append((label, "보험료합계", "원문에서 보험료를 찾지 못해 비워 둠", ""))
        if not str(c["회사"]).strip() or not str(c["상품"]).strip():
            review.append((label, "회사/상품명", "원문에 회사명 또는 상품명이 비어 있음", ""))
        header[col] = {
            "회사": c["회사"],
            "상품명": prod.get("표시명") or short_name(c["상품"], c["회사"]),
            "분류": kind if kind == "공제회" else f"{sect}({kind})" if kind else "",
            "가입일": str(c["시기"])[:10],
            "납만기": (maturity_text(c["시기"], c["종기"], c["납입"], birth, review, label) if c["납입"]
                     else "1년갱신" if not c["rows"] else ""),
            "보험료": premium_text(c),
            "CI": is_ci,
            # SM님 2026-12-07: 실손 의료비가 들어간 계약은 머리글을 파랑으로
            "실손": any(values.get(k, {}).get(col) for k in ("상해실손의료비", "질병실손의료비")),
        }
        if not header[col]["상품명"]:   # 줄이다가 다 지워지면 원문 이름을 그대로
            header[col]["상품명"] = half(c["상품"]).strip()
        # 회사·상품명·가입일·납만기는 빈칸이면 안 된다: 남으면 검토 목록 맨 앞에 올린다
        for k in ("회사", "상품명", "가입일", "납만기"):
            if not str(header[col][k]).strip():
                review.insert(0, (label, k, f"[빈칸] {k}을(를) 채우지 못했습니다. 원문을 보고 직접 적어 주세요", ""))

    # 3) 분석표에 쓰기
    label_row = layout["label_row"]
    r_kind = label_row["구분"]
    rows_hdr = {"회사": r_kind - 2, "상품명": r_kind - 1, "분류": r_kind, "가입일": label_row["가입일"],
                "납만기": label_row["납만기"], "보험료": label_row["보험료합계"]}
    grade_row = {g: label_row[str(g)] for g in range(1, 6)}
    grade_total_row = {g: (grade_row[g] + 1 if g == 1 else grade_row[g]) for g in range(1, 6)}

    written = 0
    for col, h in header.items():
        for k, row in rows_hdr.items():
            wb.set_value(SHEET, f"{col}{row}", h[k])
    set_title(wb, name, birth)
    skipped_rows = []
    for target, percol in values.items():
        m = re.fullmatch(r"(\d)종", target)
        if m:
            row = grade_row[int(m.group(1))]
        else:
            row = label_row.get(target.replace(" ", ""))
            if row is None:
                if target in OPTIONAL_ROWS:   # 다른 양식 버전에만 있는 줄: 사용자 기준 '줄이 없으면 패스'
                    skipped_rows.append(target)
                    continue
                review.append(("전체", target, "분석표에 이 칸 이름이 없음 (매핑사전의 분석표 칸 이름 확인)", ""))
                continue
        for col, v in percol.items():
            wb.set_value(SHEET, f"{col}{row}", v)
            if (col, target) in notes:
                wb.set_number_suffix(SHEET, f"{col}{row}", notes[(col, target)])
            written += 1
            merged = wb.hidden_by_merge(SHEET, f"{col}{row}")
            if merged:
                review.append((f"{col}열 계약", target, f"값 {v}을(를) 적었지만 양식의 병합된 칸({merged}) 아래쪽이라 "
                               "화면에 보이지 않습니다. 양식에서 병합을 풀어 주세요.", ""))
    # 종별 합계: 질병은 종 합계 첫 칸, 상해는 그 오른쪽 칸 (양식의 '질병','상해' 머리글 아래)
    for g in range(1, 6):
        for k, off in (("질병", 0), ("상해", 1)):
            v = grade_totals.get((g, k))
            v = round(v, 2) if v else v   # 22회차: 소수 더하기 찌꺼기 없이
            gc = num_to_col(col_to_num(layout["grade_col"]) + off)
            wb.set_value(SHEET, f"{gc}{grade_total_row[g]}", v if v else None)
    # 글자색 (SM님 기준): 양식에 남아 있던 열별 파랑·빨강을 지우고 계약 칸은 모두 검정,
    # CI 계약만 머리글(회사~납만기)을 빨강으로. 보험료차액 줄(양식의 빨강)은 그대로 둔다.
    paint_contract_colors(wb, layout, header)
    # Y/N 합계 칸: 하나라도 있으면 Y
    for name in ["운전자특약", "변호사선임비용", "교통사고처리지원금", "자동차부상치료비", "가족일상배상책임",
                 "상해실손의료비", "질병실손의료비"]:
        row = label_row.get(name)
        if row:
            wb.set_value(SHEET, f"{layout['total_col']}{row}", "Y" if values.get(name) else "N")
    # SM님 2026-12-07: 결과를 열면 계약 수만큼만 계약 칸이 보이게 (남는 빈 계약 칸은 숨김. 지우면 합계 수식이 깨질 수 있어 숨긴다)
    unused = CONTRACT_COLS[len(clist):]
    if unused:
        wb.hide_cols(SHEET, unused)
    wb.recalc()   # 한셀 등에서 다시 계산하지 않아도 합계가 보이도록 결과값을 미리 저장
    wb.save(out_path)

    # 4) 검증: 정액·실손 원문 모든 행이 기입/제외/검토 중 하나로 처리됐는지
    total_rows = len(jeong) + len(sil)
    row_trace = [t for t in trace if t[8] != TONGHAP_NOTE]   # 통합암 대표값은 원문 줄을 한 번 더 적은 것 (누락 -1로 보이던 문제)
    traced = len(row_trace)
    checks = [
        ("원문 행 수", total_rows),
        ("처리된 행 수 (기입+제외+검토)", traced),
        ("누락된 행", total_rows - traced),
        ("자동 기입 행", sum(1 for t in row_trace if t[6] not in ("제외", "검토 필요"))),
        ("규칙상 제외 행", sum(1 for t in trace if t[6] == "제외")),
        ("검토 필요 항목", len(review)),
        ("기입한 칸 수", written),
        ("추가한 계약 칸", review_note or "없음"),
        ("양식에 줄이 없어 건너뛴 칸", ", ".join(skipped_rows) or "없음"),
    ]
    # 칸별 합계 대조: 원문 추적 금액 합 == 기입 값
    mismatch = []
    by_cell = defaultdict(float)
    bundles = {}
    for t in trace:
        if t[6] == "합산" and t[7]:
            # 16회차: 실손 '상해실손의료비,질병실손의료비'처럼 쉼표로 여러 칸이면 칸마다 대조 (전에는 대조에서 빠짐)
            for tt in [x.strip() for x in str(t[7]).split(",") if x.strip()]:
                by_cell[(t[1], t[2], tt)] += t[5] or 0
        elif t[6] == "묶음최대" and t[7]:
            bk = (t[1], t[2], t[7], bundle_key(t[7], t[3]))
            bundles[bk] = max(bundles.get(bk, 0), t[5] or 0)
    for (co, pr, target, _), v in bundles.items():
        by_cell[(co, pr, target)] += v
    # 실손 합산 줄과 최대 줄이 같은 칸에 함께 있던 계약(16회차): 칸 값 = 합산 줄 합과 최대 줄 중 큰 값
    if sil_bigger:
        top = defaultdict(float)
        for t in trace:
            if t[6] == "최대" and t[7] and str(t[0]).startswith("실손"):
                for tt in [x.strip() for x in str(t[7]).split(",") if x.strip()]:
                    top[(t[1], t[2], tt)] = max(top[(t[1], t[2], tt)], t[5] or 0)
        for k in sil_bigger:
            by_cell[k] = max(by_cell[k], top[k])
    # 생명보험 재해사망 = 상해사망 줄 합 − 질병사망 합 (위 life_death와 같은 계산을 원문추적만으로 다시 해 대조)
    life_acc, life_dis = defaultdict(float), defaultdict(float)
    for t in trace:
        if t[6] == LIFE_EXTRA:
            life_acc[(t[1], t[2])] += t[5] or 0
        elif t[6] == "합산" and LIFE_DIS_NOTE in str(t[8]):
            life_dis[(t[1], t[2])] += t[5] or 0
    for (co, pr), a in life_acc.items():
        by_cell[(co, pr, "재해사망")] += a - life_dis[(co, pr)]
    # 같은 회사·상품을 따로 가입해 열이 둘 이상이면(9회차 split_by_start) 그 열들의 합으로 대조한다
    by_written = defaultdict(float)
    numeric = set()
    for idx, c in enumerate(clist[:len(CONTRACT_COLS)]):
        col = CONTRACT_COLS[idx]
        for (co, pr, target) in by_cell:
            if (co, pr) == (c["회사"], c["상품"]):
                v = values.get(target, {}).get(col)
                m = re.fullmatch(r"([\d.]+)\(신깁스([\d.]+)\)", v) if isinstance(v, str) else None
                if m:   # '50(신깁스200)' → 두 금액 합으로 대조
                    v = float(m.group(1)) + float(m.group(2))
                if isinstance(v, (int, float)):
                    by_written[(co, pr, target)] += v
                    numeric.add((co, pr, target))
    for k in numeric:
        if abs(by_written[k] - by_cell[k]) > 1e-6:
            mismatch.append((k[1], k[2], by_written[k], by_cell[k]))
    checks.append(("칸별 합계 불일치", len(mismatch)))

    write_report(out_path, checks, review, trace)
    return checks, review


# 검토 항목 종류 (화면 문구·검토리포트 '분석표에' 칸). 2026-12-05: 값을 넣은 항목에도
# "자동으로 넣지 않았습니다"가 떠서 헷갈림 → 셋으로 나눈다.
FILLED_MARKS = ("일반적인 표로 채움", "가장 흔한", "'년'으로 적음", "을(를) 적었지만", "가입일이 다른 줄", "만기 나이가", "일부 종만 있음",
                "입원+통원 줄(최대", "부위별 줄로 보고 큰 값", "보장명이 일반 입원일당이라 넣음")
NOTE_MARKS = ("지나서 분석표에서 뺐습니다", "정상 담보가 없는 계약", "정액 탭 아래에 붙은 실손 표", "넣지 않았습니다 — 정상 담보만 기입",
              "계약 전체를 분석표에서 뺐습니다", "담보가 아니라 건너뛰었습니다")
REVIEW_KIND_NAME = {"filled": "넣음 · 확인", "skipped": "안 넣음", "note": "참고"}


def review_kind(item):
    """검토 항목 하나: 'filled'(넣었지만 확인) / 'note'(뺀 이유 안내) / 'skipped'(넣지 않음 → 직접 넣기)."""
    text = str(item[2]) if len(item) > 2 else ""
    if any(m in text for m in FILLED_MARKS):
        return "filled"
    if any(m in text for m in NOTE_MARKS):
        return "note"
    return "skipped"


def review_counts(review):
    out = {"filled": 0, "skipped": 0, "note": 0}
    for r in review:
        out[review_kind(r)] += 1
    return out


def write_report(out_path, checks, review, trace):
    rp = os.path.splitext(out_path)[0] + "_검토리포트.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "요약"
    ws.append(["검증 항목", "값", "판정"])
    for k, v in checks:
        bad = (k in ("누락된 행", "칸별 합계 불일치") and v) or (k == "검토 필요 항목" and v)
        ws.append([k, v, "확인 필요" if bad else "정상"])
    ws2 = wb.create_sheet("검토목록")
    ws2.append(["분석표에", "계약", "분석표 칸", "내용", "원문 위치"])
    for r in review:
        ws2.append([REVIEW_KIND_NAME[review_kind(r)]] + list(r))
    ws3 = wb.create_sheet("원문추적")
    ws3.append(["원문 위치", "회사", "상품명", "담보명/보장내용", "보장명/담보특성", "금액(만원)", "처리", "분석표 칸", "매핑사전 행"])
    for t in trace:
        ws3.append(list(t))
    for w in wb.worksheets:
        for c in w[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="44546A")
        for col in w.columns:
            w.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col) * 1.6))
        w.freeze_panes = "A2"
    wb.save(rp)
    return rp


def parse_birth(s):
    if not s:
        return None
    s = re.sub(r"\D", "", s)
    if len(s) == 6:
        yy = int(s[:2])
        year = 1900 + yy if yy > date.today().year % 100 else 2000 + yy
        return date(year, int(s[2:4]), int(s[4:6]))
    if len(s) == 8:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    raise ValueError("생년월일은 6자리(예: 720315) 또는 8자리로 입력하세요")


# ---------- OneDrive 밖에 저장 ----------
# OneDrive 폴더(바탕화면·문서가 OneDrive로 연결된 경우 포함)의 파일은 인터넷(클라우드)에 올라간다.
# 고객 결과 파일이 올라가지 않도록, 원본이 OneDrive 안이면 결과를 아래 폴더에 저장한다.
SAFE_DIRS = (r"C:\보장분석_결과", os.path.join(os.path.expanduser("~"), "보장분석_결과"))


def _norm(p):
    return os.path.normcase(os.path.abspath(p)).rstrip("\\/") + os.sep


def in_onedrive(path, env=None):
    """path가 OneDrive 동기화 폴더 안이면 True."""
    env = os.environ if env is None else env
    p = _norm(path)
    for key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        root = env.get(key)
        if root and p.startswith(_norm(root)):
            return True
    # 환경 변수가 없을 때: 경로 중간에 'OneDrive' 또는 'OneDrive - 회사이름' 폴더가 있으면 OneDrive로 본다
    parts = os.path.normcase(os.path.abspath(path)).replace("/", "\\").split("\\")
    return any(x == "onedrive" or x.startswith("onedrive - ") for x in parts[:-1])


def safe_dir(dirs=SAFE_DIRS):
    """OneDrive 밖 결과 폴더를 만들어 돌려준다. 만들 수 없으면 OSError."""
    last = None
    for d in dirs:
        try:
            os.makedirs(d, exist_ok=True)
            if not in_onedrive(os.path.join(d, "x")):
                return d
        except OSError as e:
            last = e
    raise OSError(f"OneDrive 밖 결과 폴더를 만들 수 없습니다: {last}")


def result_dir(src, dirs=SAFE_DIRS):
    """(결과 폴더, OneDrive라서 옮겼는지). 원본이 OneDrive 밖이면 원본과 같은 폴더."""
    if in_onedrive(src):
        return safe_dir(dirs), True
    return os.path.dirname(os.path.abspath(src)), False


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("template")
    ap.add_argument("--birth", default="")
    ap.add_argument("--name", default="", help="고객 이름 (분석표 제목 칸에만 들어감)")
    ap.add_argument("--rules", default=os.path.join(here, "매핑사전.xlsx"))
    ap.add_argument("--out", default="")
    a = ap.parse_args()
    if a.out:
        out = a.out
    else:
        folder, moved = result_dir(a.input)
        out = os.path.join(folder, os.path.splitext(os.path.basename(a.input))[0] + "_분석표.xlsx")
        if moved:
            print("[주의] 원본이 OneDrive 안에 있어 결과를 OneDrive 밖에 저장합니다:", folder)
    checks, review = run(a.input, a.template, a.rules, out, parse_birth(a.birth), a.name)
    print("결과:", out)
    for k, v in checks:
        print(f"  {k}: {v}")
    for r in review:
        print("  [검토]", " | ".join(str(x) for x in r))
