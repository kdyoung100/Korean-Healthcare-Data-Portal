#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
새 자료 접수 → 검수 대기 → (사람 승인) → 원본 엑셀 반영 → 사이트 올리기

  흐름
    ① 사람        신규자료_링크접수.xlsx 에 홈페이지 링크를 적는다 (상태: 접수)
    ② 조사 에이전트 링크를 읽고 1차 자료집 + 2차 데이터 리스트 초안 JSON 을 만든다
    ③ 검수 에이전트 공식 출처와 대조해 고친 뒤  python newdata.py add <json>
                  → 신규자료_검수대기.xlsx 에 들어간다 (상태: 검수대기)
    ④ 사람        검수대기 엑셀 '자료집' 시트의 '담당자 승인' 칸에 승인/반려
    ⑤ 사람        업데이트.bat 더블클릭 = python newdata.py update
                  → 승인된 것만 자료입력양식·데이터 리스트에 들어가고(자료집ID·데이터셋ID 발급)
                    build.py 로 확인한 뒤 GitHub 에 올린다 → Actions 가 사이트에 배포

  명령
    python newdata.py init                  빈 접수·검수대기 엑셀 만들기 (없을 때만)
    python newdata.py todo                  처리할 링크(상태: 접수) 보기
    python newdata.py status R001 조사중 [메모]   접수 상태 바꾸기
    python newdata.py add <json> [...]      검수 끝난 초안 → 검수대기 엑셀
    python newdata.py waiting               승인 기다리는 묶음 보기
    python newdata.py preview               승인 전 자료를 사이트 모양으로 내 컴퓨터에서 보기 (미리보기.bat)
    python newdata.py apply [--dry]         승인된 묶음 → 원본 엑셀 2개 (--dry: 목록만 보기)
    python newdata.py update [--no-push]    apply → build.py → git 커밋·push

  에이전트는 '담당자 승인' 칸을 절대 쓰지 않는다. 승인은 사람만 한다.
"""
import json, os, re, shutil, subprocess, sys
from copy import copy
from datetime import datetime
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    print("[오류] openpyxl 이 없습니다.  pip install openpyxl")
    sys.exit(1)

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

BASE = Path(__file__).resolve().parent
# 공유 드라이브로 옮기면 아래 두 경로만 바꾸면 된다.
INTAKE = BASE / "신규자료_링크접수.xlsx"
QUEUE = BASE / "신규자료_검수대기.xlsx"
FORM = BASE / "자료입력양식.xlsx"
LIST_GLOB = "중개포털_데이터_리스트*.xlsx"
IDS = BASE / "자료집ID.json"
BACKUP_DIR = BASE / "산출물" / "자료추가검토" / "백업"

# ── 열 정의 ────────────────────────────────────────────────────────
INTAKE_COLS = ["접수번호", "접수일", "요청자", "홈페이지 링크", "자료 이름", "메모",
               "상태", "처리일", "결과", "처리 메모"]
STATES = ["접수", "조사중", "검수대기", "반영됨", "보류", "제외"]

FORM_COLS = ["순번", "분류", "기관", "사업", "제목", "난이도", "개요", "데이터 범위 및 최신성",
             "데이터 형태 및 분석 환경", "데이터 획득", "데이터 결합", "구성", "관련 연구", "메모", "자료집ID"]
DS_COLS = ["데이터셋ID", "기관명", "데이터명", "제공유형", "수집 시작연도", "수집 종료연도", "데이터 수집기간",
           "데이터 항목정보(Item)", "데이터 소개", "환자 수", "테이블 수", "컬럼 수", "데이터 파일 수",
           "최종 업데이트 일자", "업데이트 주기", "주요 키워드", "데이터 샘플정보(Sample)", "데이터 신청절차",
           "비고", "자료집ID"]
TB_COLS = ["데이터셋ID", "제공 데이터셋", "테이블명(영문)", "테이블명(국문)", "결합 제공", "단독 제공",
           "시작연도", "종료연도", "비고"]

G_META = ["대기번호", "접수번호", "출처링크", "에이전트 판정", "검수 요약", "담당자 승인", "반영 상태", "반영일",
          "확인한 출처"]

# ── HealthDCAT-KR (https://kdyoung100.github.io/HealthDCAT-KR/) ─────
# 데이터 리스트 2차 수집은 이 항목으로 모은다. 사이트에 보이는 칸(DS_COLS)은 여기서 채운다(dcat_to_list).
# (JSON 키, 엑셀 머리글). 데이터셋 26 + 배포 5 + 포털 확장(사이트 화면이 쓰는 칸).
DCAT_FIELDS = [
    ("title", "제목 (dct:title)"),
    ("description", "설명 (dct:description)"),
    ("theme", "주제 (dcat:theme)"),                         # 어떤 데이터인지 — DATA_KINDS 에서
    ("accessRights", "접근 권한 (dct:accessRights)"),       # PUBLIC / RESTRICTED / NON_PUBLIC
    ("identifier", "식별자 (dct:identifier)"),              # = 데이터셋ID (반영 때 자동)
    ("admsIdentifier", "보조식별자 (adms:identifier)"),     # DOI 등. 없으면 비움
    ("contactPoint", "담당자 연락처 (dcat:contactPoint)"),
    ("keyword", "키워드 (dcat:keyword)"),
    ("distribution", "배포방식 (dcat:distribution)"),
    ("publisher", "데이터 발행기관 (dct:publisher)"),
    ("custodian", "데이터 관리기관 (dct:publisher)"),
    ("spatial", "지리적 범위 (dct:spatial)"),
    ("temporal", "기간 (dct:temporal)"),                    # YYYY-MM-DD ~ YYYY-MM-DD (연도만 알면 YYYY ~ YYYY)
    ("hasPurpose", "목적 (dpv:hasPurpose)"),
    ("populationCoverage", "인구범위 (healthdcatap:populationCoverage)"),
    ("numberOfUniqueIndividuals", "고유 개인 수 (healthdcatap:numberOfUniqueIndividuals)"),
    ("numberOfRecords", "전체 데이터 행 개수 (healthdcatap:numberOfRecords)"),
    ("maxTypicalAge", "최대 연령 (healthdcatap:maxTypicalAge)"),
    ("minTypicalAge", "최소 연령 (healthdcatap:minTypicalAge)"),
    ("hasPersonalData", "개인정보 포함 여부 (dpv:hasPersonalData)"),
    ("hasLegalBasis", "법적 근거 (dpv:hasLegalBasis)"),
    ("retentionPeriod", "데이터 보관 기간 (healthdcatap:retentionPeriod)"),
    ("hasCodingSystem", "코딩 체계 (healthdcatap:hasCodingSystem)"),
    ("healthTheme", "보건의료 주제 (healthdcatap:healthTheme)"),  # 어떤 질환·건강 주제인지
    ("hasCodeValues", "코드 값 (healthdcatap:hasCodeValues)"),
    ("qualityAnnotation", "품질 정보 (dqv:hasQualityAnnotation)"),
    # 배포 (dcat:Distribution) — 데이터셋 1행 = 신청 창구 1개라 배포도 1개
    ("distDescription", "배포 설명 (dct:description)"),
    ("accessURL", "접근 URL (dcat:accessURL)"),
    ("availability", "가용성 (dcatap:availability)"),
    ("format", "파일 형식 (dct:format)"),
    ("license", "라이선스 (dct:license)"),
    # 포털 확장 — HealthDCAT-KR 에는 없지만 사이트 화면·검색이 쓰는 칸
    ("modified", "[포털] 최종 업데이트 일자 (dct:modified)"),
    ("accrualPeriodicity", "[포털] 업데이트 주기 (dct:accrualPeriodicity)"),
    ("tableCount", "[포털] 테이블 수"),
    ("columnCount", "[포털] 컬럼 수"),
    ("fileCount", "[포털] 데이터 파일 수"),
    ("itemInfo", "[포털] 데이터 항목정보"),
    ("sampleInfo", "[포털] 데이터 샘플정보"),
]
DCAT_KEYS = [k for k, _ in DCAT_FIELDS]
DCAT_HEAD = dict(DCAT_FIELDS)
DCAT_COLS = [h for _, h in DCAT_FIELDS]
DCAT_SHEET = "DCAT"
ACCESS_RIGHTS = ["PUBLIC", "RESTRICTED", "NON_PUBLIC"]
# 주제(dcat:theme) = 어떤 데이터인지. HealthDCAT-AP 의 healthCategory(EHDS 제51조 데이터 범주)를 포털 말로 줄인 것
DATA_KINDS = ["진료기록(EHR)", "청구·자격·처방(행정)", "건강검진", "질병·사망 등록자료", "조사·설문·코호트",
              "유전체·오믹스", "의료영상", "생체신호·의료기기", "임상시험·임상연구", "바이오뱅크",
              "건강영향요인(사회경제·환경·행태)", "보건의료 자원·이용 통계", "병원체·감염병", "기타"]

Q_SHEETS = {
    "자료집": G_META + FORM_COLS,
    "데이터리스트": ["대기번호", "담당자 승인"] + DS_COLS,
    DCAT_SHEET: ["대기번호", "데이터셋ID"] + DCAT_COLS,
    "데이터_테이블": ["대기번호"] + TB_COLS,
    "검수포인트": ["대기번호", "대상", "칸", "값", "근거"],
}


def _years(t):
    ys = re.findall(r"(19\d{2}|20\d{2})", s(t))
    return (int(ys[0]), int(ys[-1])) if ys else (None, None)


def dcat_to_list(d, row, overwrite=False):
    """HealthDCAT-KR 값으로 사이트 표시 칸(데이터 리스트)을 채운다.
    overwrite=False(초안 들어올 때): 비어 있는 표시 칸만 채움.
    overwrite=True(반영·미리보기 때): DCAT 값이 있으면 표시 칸을 그 값으로 다시 맞춤 → 사람은 DCAT 시트만 고치면 된다.
    단 '데이터 신청절차'는 화면용 형식(난이도·IRB…)이 따로 있어 비어 있을 때만 채운다."""
    def put(col, v):
        if v not in (None, "") and (overwrite or not s(row.get(col))):
            row[col] = v
    put("데이터명", d.get("title"))
    put("데이터 소개", d.get("description"))
    put("기관명", d.get("publisher") or d.get("custodian"))
    put("주요 키워드", d.get("keyword"))
    ys, ye = _years(d.get("temporal"))
    put("수집 시작연도", ys)
    put("수집 종료연도", ye)
    put("데이터 수집기간", d.get("temporal"))
    n = d.get("numberOfUniqueIndividuals")
    if n not in (None, ""):
        try:
            n = f"{int(str(n).replace(',', '')):,}명"
        except ValueError:
            pass
        pop = s(d.get("populationCoverage"))
        put("환자 수", f"{n} ({pop})" if pop else n)
    put("테이블 수", d.get("tableCount"))
    put("컬럼 수", d.get("columnCount"))
    put("데이터 파일 수", d.get("fileCount"))
    put("데이터 항목정보(Item)", d.get("itemInfo"))
    put("데이터 샘플정보(Sample)", d.get("sampleInfo"))
    put("최종 업데이트 일자", d.get("modified"))
    put("업데이트 주기", d.get("accrualPeriodicity"))
    if not s(row.get("데이터 신청절차")) and (d.get("distDescription") or d.get("accessURL")):
        parts = [s(d.get("distDescription"))] if d.get("distDescription") else []
        if d.get("accessURL"):
            parts.append(f"경로: {s(d.get('accessURL'))}")
        row["데이터 신청절차"] = " | ".join(parts)
    return row


def dcat_check(d):
    """필수 항목 비었는지·값 형식 확인 → [(칸, 문제)]  (보조식별자는 없으면 비워 두기로 함)"""
    out = []
    for k in ("title", "description", "theme", "accessRights"):
        if not s(d.get(k)):
            out.append((DCAT_HEAD[k], "필수 항목이 비어 있음"))
    if s(d.get("accessRights")) and s(d.get("accessRights")).upper() not in ACCESS_RIGHTS:
        out.append((DCAT_HEAD["accessRights"], f"값은 {'/'.join(ACCESS_RIGHTS)} 중 하나"))
    if not s(d.get("accessURL")):
        out.append((DCAT_HEAD["accessURL"], "배포 필수 항목이 비어 있음"))
    for k in ("numberOfUniqueIndividuals", "numberOfRecords", "maxTypicalAge", "minTypicalAge"):
        v = s(d.get(k)).replace(",", "")
        if v and not v.isdigit():
            out.append((DCAT_HEAD[k], "숫자 하나로 (설명은 인구범위 칸에)"))
    for t in [x.strip() for x in s(d.get("theme")).split(",") if x.strip()]:
        if t not in DATA_KINDS:
            out.append((DCAT_HEAD["theme"], f"'{t}' 는 주제 목록에 없음"))
    return out
APPROVALS = ["승인", "반려"]          # 자료집 시트 '담당자 승인'
ROW_EXCLUDE = "제외"                  # 데이터리스트 시트 '담당자 승인' — 이 행만 빼고 올림

# 기존 신청 창구 ID (index.html platformById 와 같은 규칙). CD 는 우리가 매기는 번호라 반영 때 새로 발급.
EXTERNAL_ID = re.compile(r"^(DS[-_ ]?\d+|K[-_ ]?\d+|\d+\s*-\s*\d+)$", re.I)

HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
HUMAN_FILL = PatternFill("solid", fgColor="B45309")
WRAP = Alignment(wrap_text=True, vertical="top")


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def today():
    return datetime.now().strftime("%Y-%m-%d")


def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def die(msg):
    print(msg)
    sys.exit(1)


def latest_list():
    hits = [p for p in BASE.glob(LIST_GLOB) if not p.name.startswith("~$")]
    if not hits:
        die(f"[오류] 데이터 리스트 엑셀({LIST_GLOB})이 없습니다.")
    def key(p):
        nums = [int(n) for n in re.findall(r"\d{6,}", p.stem)]
        return (max(nums) if nums else -1, p.name)
    return sorted(hits, key=key)[-1]


def writable(path):
    """엑셀이 열려 있으면 윈도우가 파일을 잠근다 → 쓰기 전에 미리 확인."""
    if not path.exists():
        return True
    try:
        with open(path, "r+b"):
            return True
    except PermissionError:
        return False


def need_closed(*paths):
    busy = [p.name for p in paths if p and not writable(p)]
    if busy:
        die("[멈춤] 엑셀이 열려 있어 저장할 수 없습니다. 아래 파일을 닫고 다시 실행하세요:\n       "
            + "\n       ".join(busy))


# ── 시트 읽기/쓰기 도우미 ──────────────────────────────────────────

def header(ws):
    return [s(c.value) for c in ws[1]]


def last_row(ws):
    """값이 있는 마지막 줄 (서식만 있는 빈 줄은 무시)."""
    for r in range(ws.max_row, 1, -1):
        if any(s(c.value) for c in ws[r]):
            return r
    return 1


def records(ws):
    """[(행번호, {머리글: 값})]"""
    hdr = header(ws)
    out = []
    for r in range(2, last_row(ws) + 1):
        vals = [c.value for c in ws[r]]
        if any(s(v) for v in vals):
            out.append((r, dict(zip(hdr, vals))))
    return out


def set_cell(ws, row, col_name, value):
    hdr = header(ws)
    if col_name not in hdr:
        return
    ws.cell(row, hdr.index(col_name) + 1).value = value


def append_row(ws, rec, copy_style=True):
    """머리글 이름으로 맞춰 마지막 줄 다음에 넣는다. 윗줄 서식을 따라간다."""
    hdr = header(ws)
    prev = last_row(ws)
    r = prev + 1
    for i, h in enumerate(hdr, start=1):
        if not h:
            continue
        c = ws.cell(r, i)
        v = rec.get(h)
        c.value = None if v in ("", None) else v
        if copy_style and prev >= 2:
            p = ws.cell(prev, i)
            if p.has_style:
                c._style = copy(p._style)
    return r


def style_sheet(ws, cols, human_cols=(), widths=None):
    for i, h in enumerate(cols, start=1):
        c = ws.cell(1, i, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HUMAN_FILL if h in human_cols else HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        w = (widths or {}).get(h, 14)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "B2"


def add_list_validation(ws, col_name, values, last=2000):
    hdr = header(ws)
    if col_name not in hdr:
        return
    col = openpyxl.utils.get_column_letter(hdr.index(col_name) + 1)
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
    dv.add(f"{col}2:{col}{last}")
    ws.add_data_validation(dv)


# ── init: 빈 엑셀 2개 ─────────────────────────────────────────────

def make_intake():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "접수"
    style_sheet(ws, INTAKE_COLS, human_cols=("홈페이지 링크",),
                widths={"홈페이지 링크": 45, "자료 이름": 25, "메모": 35, "결과": 25, "처리 메모": 40})
    add_list_validation(ws, "상태", STATES)
    g = wb.create_sheet("안내")
    lines = [
        "새 보건의료데이터 링크 접수",
        "",
        "1) '접수' 시트에 한 줄씩: 접수일, 요청자, 홈페이지 링크(필수), 아는 경우 자료 이름·메모. 접수번호·상태는 비워 둬도 됩니다.",
        "2) 담당자가 에이전트로 처리합니다: 링크 → 자료집(상세 페이지) + 데이터 리스트(검색) 초안 → 검수.",
        "3) 검수가 끝나면 상태가 '검수대기'가 되고, 신규자료_검수대기.xlsx 에서 담당자가 승인합니다.",
        "4) 승인 후 업데이트.bat 을 누르면 사이트에 올라가고 상태가 '반영됨'이 됩니다.",
        "",
        "상태: 접수 → 조사중 → 검수대기 → 반영됨  (그 밖에 보류·제외)",
    ]
    for i, t in enumerate(lines, start=1):
        g.cell(i, 1, t).font = Font(bold=(i == 1), size=14 if i == 1 else 11)
    g.column_dimensions["A"].width = 120
    wb.save(INTAKE)


def make_queue():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    g = wb.create_sheet("안내")
    lines = [
        "새 자료 검수 대기함 — 담당자 승인용",
        "",
        "• 에이전트가 조사·검수한 초안이 여기에 쌓입니다. 원본 엑셀(자료입력양식·데이터 리스트)은 아직 그대로입니다.",
        "• '자료집' 시트 한 줄 = 한 묶음(대기번호). 같은 대기번호의 데이터리스트·데이터_테이블 행이 같이 올라갑니다.",
        "• 확인 후 '자료집' 시트 주황색 '담당자 승인' 칸에  승인  또는  반려  를 고르세요. 에이전트는 이 칸을 쓰지 않습니다.",
        "• 데이터리스트 중 몇 줄만 빼고 올리려면 그 줄의 '담당자 승인' 칸에  제외.",
        "• 보는 순서: ① 검수포인트(확인 못 한 점·자동 경고) ② 자료집(판정·요약·상세 내용) ③ 데이터리스트(사이트에 보일 칸) ④ DCAT(HealthDCAT-KR 값).",
        "• 사이트 모양으로 보려면 미리보기.bat 더블클릭 (원본은 안 바뀜, 끝낼 때 창 닫기).",
        "• 고칠 때: 데이터명·소개·기관명·수집 기간·환자 수·키워드·테이블 수 등은 DCAT 시트에서 고치세요. 반영 때 DCAT 값으로 보이는 칸이 다시 채워집니다.",
        "  제공유형·데이터 신청절차·비고는 데이터리스트 시트에서, 상세 페이지 내용은 자료집 시트에서 고칩니다.",
        "• 승인 후 엑셀 저장·닫기 → 업데이트.bat → 원본 엑셀에 들어가고(자료집ID·데이터셋ID 자동 발급) 사이트에 올라갑니다.",
        "• 데이터셋ID 의 N001-1 같은 값은 임시 번호입니다. 반영 때 CD 번호로 바뀝니다.",
    ]
    for i, t in enumerate(lines, start=1):
        g.cell(i, 1, t).font = Font(bold=(i == 1), size=14 if i == 1 else 11)
    g.column_dimensions["A"].width = 130
    wide = {"개요": 50, "데이터 범위 및 최신성": 40, "데이터 형태 및 분석 환경": 40, "데이터 획득": 50,
            "데이터 결합": 30, "구성": 40, "관련 연구": 40, "검수 요약": 40, "출처링크": 30, "확인한 출처": 40,
            "제목": 30, "데이터명": 30, "데이터 소개": 50, "데이터 신청절차": 50, "데이터 항목정보(Item)": 40,
            "비고": 30, "근거": 60, "값": 30, "대상": 25, "테이블명(국문)": 25, "테이블명(영문)": 25}
    for name, cols in Q_SHEETS.items():
        ws = wb.create_sheet(name)
        style_sheet(ws, cols, human_cols=("담당자 승인",), widths=wide)
    add_list_validation(wb["자료집"], "담당자 승인", APPROVALS)
    add_list_validation(wb["데이터리스트"], "담당자 승인", [ROW_EXCLUDE])
    add_list_validation(wb[DCAT_SHEET], DCAT_HEAD["accessRights"], ACCESS_RIGHTS)
    wb.move_sheet("안내", offset=len(wb.sheetnames))
    wb.active = 0
    wb.save(QUEUE)


def ensure_dcat_sheet(wb, lead_cols):
    """예전에 만든 엑셀에 DCAT 시트가 없으면 만든다."""
    if DCAT_SHEET in wb.sheetnames:
        return wb[DCAT_SHEET]
    ws = wb.create_sheet(DCAT_SHEET)
    style_sheet(ws, lead_cols + DCAT_COLS, widths={DCAT_HEAD["description"]: 50, DCAT_HEAD["title"]: 30})
    add_list_validation(ws, DCAT_HEAD["accessRights"], ACCESS_RIGHTS)
    return ws


def cmd_init():
    made = []
    if not INTAKE.exists():
        make_intake(); made.append(INTAKE.name)
    if not QUEUE.exists():
        make_queue(); made.append(QUEUE.name)
    print("[완료] 만들었습니다: " + ", ".join(made) if made else "[안내] 두 엑셀 모두 이미 있습니다.")


def ensure_files():
    if not INTAKE.exists():
        make_intake(); print(f"[안내] {INTAKE.name} 을 새로 만들었습니다.")
    if not QUEUE.exists():
        make_queue(); print(f"[안내] {QUEUE.name} 을 새로 만들었습니다.")


# ── 접수 ──────────────────────────────────────────────────────────

def number_intake(wb):
    """접수번호가 빈 줄에 R001… 을 매기고, 상태가 비면 '접수'."""
    ws = wb["접수"]
    recs = records(ws)
    nums = [int(m.group(1)) for _, r in recs if (m := re.match(r"R(\d+)$", s(r.get("접수번호"))))]
    n = max(nums, default=0)
    changed = False
    for row, r in recs:
        if not s(r.get("홈페이지 링크")):
            continue
        if not s(r.get("접수번호")):
            n += 1
            set_cell(ws, row, "접수번호", f"R{n:03d}")
            changed = True
        if not s(r.get("상태")):
            set_cell(ws, row, "상태", "접수")
            changed = True
    return changed


def cmd_todo():
    ensure_files()
    wb = openpyxl.load_workbook(INTAKE)
    if number_intake(wb):
        need_closed(INTAKE)
        wb.save(INTAKE)
    rows = [r for _, r in records(wb["접수"]) if s(r.get("홈페이지 링크"))]
    todo = [r for r in rows if s(r.get("상태")) in ("접수", "조사중")]
    if not todo:
        print("[안내] 처리할 링크가 없습니다.")
        return
    print(f"[처리할 링크] {len(todo)}건")
    for r in todo:
        print(f"  {s(r.get('접수번호'))}  [{s(r.get('상태'))}]  {s(r.get('홈페이지 링크'))}"
              f"  {s(r.get('자료 이름'))}  {s(r.get('메모'))}".rstrip())


def update_intake(no, state=None, memo=None, result=None):
    """접수번호 줄의 상태/메모/결과를 바꾼다. 접수 엑셀이 없거나 번호가 없으면 조용히 넘어간다."""
    if not no or not INTAKE.exists():
        return False
    wb = openpyxl.load_workbook(INTAKE)
    number_intake(wb)
    ws = wb["접수"]
    for row, r in records(ws):
        if s(r.get("접수번호")) == no:
            if state:
                set_cell(ws, row, "상태", state)
                set_cell(ws, row, "처리일", today())
            if memo:
                set_cell(ws, row, "처리 메모", memo)
            if result:
                set_cell(ws, row, "결과", result)
            need_closed(INTAKE)
            wb.save(INTAKE)
            return True
    print(f"[경고] 접수 엑셀에 {no} 가 없습니다.")
    return False


def cmd_status(args):
    if len(args) < 2 or args[1] not in STATES:
        die(f"사용법: python newdata.py status R001 <{'|'.join(STATES)}> [메모]")
    ensure_files()
    if update_intake(args[0], args[1], " ".join(args[2:]) or None):
        print(f"[완료] {args[0]} → {args[1]}")


# ── add: 검수 끝난 초안 JSON → 검수대기 ───────────────────────────

def main_list_index():
    wb = openpyxl.load_workbook(latest_list(), read_only=True, data_only=True)
    ws = wb["데이터셋"]
    rows = list(ws.iter_rows(values_only=True))
    hdr = [s(h) for h in rows[0]]
    i_id, i_nm = hdr.index("데이터셋ID"), hdr.index("데이터명")
    ids = {s(r[i_id]).upper() for r in rows[1:] if r and s(r[i_id])}
    names = {re.sub(r"\s+", "", s(r[i_nm])).lower(): s(r[i_id]) for r in rows[1:] if r and s(r[i_nm])}
    wb.close()
    return ids, names


def norm(t):
    return re.sub(r"\s+", "", s(t)).lower()


def cmd_add(args):
    force = "--force" in args
    files = [a for a in args if not a.startswith("--")]
    if not files:
        die("사용법: python newdata.py add <초안.json> [...]   (검수 안 된 초안은 --force 없이는 거부)")
    ensure_files()
    need_closed(QUEUE, INTAKE)
    wb = openpyxl.load_workbook(QUEUE)
    wg, wl, wt, wr = wb["자료집"], wb["데이터리스트"], wb["데이터_테이블"], wb["검수포인트"]
    wd = ensure_dcat_sheet(wb, ["대기번호", "데이터셋ID"])
    have = records(wg)
    nums = [int(m.group(1)) for _, r in have if (m := re.match(r"N(\d+)$", s(r.get("대기번호"))))]
    n = max(nums, default=0)
    pend_links = {norm(r.get("출처링크")) for _, r in have if not s(r.get("반영 상태")) and s(r.get("출처링크"))}
    pend_titles = {norm(r.get("제목")) for _, r in have if not s(r.get("반영 상태"))}
    main_ids, main_names = main_list_index()

    added, skipped, intake_updates = [], [], []
    for f in files:
        data = json.load(open(f, encoding="utf-8"))
        for b in (data if isinstance(data, list) else [data]):
            inp = b.get("input") or {}
            title = s(inp.get("제목")) or s(b.get("key"))
            rv = b.get("검수") or {}
            if not rv.get("판정") and not force:
                skipped.append((title, "검수 판정 없음 (data-reviewer 검수 후 다시)"))
                continue
            link = s(b.get("출처링크")) or (b.get("sources") or [""])[0]
            if (link and norm(link) in pend_links) or norm(title) in pend_titles:
                skipped.append((title, "이미 검수대기에 같은 링크/제목이 있음"))
                continue
            n += 1
            qid = f"N{n:03d}"
            g = {h: inp.get(h) for h in FORM_COLS}
            g["제목"] = title
            g["자료집ID"] = None
            g.update({"대기번호": qid, "접수번호": s(b.get("접수번호")) or None, "출처링크": link or None,
                      "에이전트 판정": rv.get("판정"), "검수 요약": rv.get("요약"),
                      "확인한 출처": "\n".join(rv.get("확인한 출처") or b.get("sources") or []) or None})
            append_row(wg, g)

            lst = b.get("list") or []
            lst = [lst] if isinstance(lst, dict) else lst
            temp = []                                    # 행 순서대로 임시/실제 ID
            for i, row in enumerate(lst, start=1):
                rid = s(row.get("데이터셋ID"))
                if not EXTERNAL_ID.match(rid):
                    rid = f"{qid}-{i}"                   # CD·빈칸·'(새 번호)' → 반영 때 발급
                dc = {k: (", ".join(map(str, v)) if isinstance(v, list) else v)
                      for k, v in (row.get("dcat") or {}).items()}
                rec = {h: row.get(h) for h in DS_COLS}
                if dc:
                    dcat_to_list(dc, rec)                # 화면 칸은 HealthDCAT-KR 값에서
                rec.update({"대기번호": qid, "데이터셋ID": rid, "자료집ID": None})
                append_row(wl, rec)
                if dc:
                    drow = {DCAT_HEAD[k]: v for k, v in dc.items() if k in DCAT_HEAD}
                    drow.update({"대기번호": qid, "데이터셋ID": rid, DCAT_HEAD["identifier"]: rid})
                    append_row(wd, drow)
                    for col, why in dcat_check(dc):
                        append_row(wr, {"대기번호": qid, "대상": f"{rid} {s(rec.get('데이터명'))}", "칸": col,
                                        "근거": f"[자동·HealthDCAT-KR] {why}"})
                else:
                    append_row(wr, {"대기번호": qid, "대상": rid, "칸": "HealthDCAT-KR",
                                    "근거": "[자동] dcat 항목 없이 들어온 옛 형식 초안 — DCAT 시트가 비어 있음"})
                temp.append((rid, s(row.get("데이터명"))))
                if rid.upper() in main_ids:
                    append_row(wr, {"대기번호": qid, "대상": rid, "칸": "데이터셋ID", "값": rid,
                                    "근거": "[자동] 이 ID 가 이미 데이터 리스트에 있음 — 중복이면 그 줄을 '제외'"})
                if norm(row.get("데이터명")) in main_names:
                    append_row(wr, {"대기번호": qid, "대상": s(row.get("데이터명")), "칸": "데이터명",
                                    "값": main_names[norm(row.get("데이터명"))],
                                    "근거": "[자동] 같은 이름의 데이터셋이 이미 포털에 있음 (중복 의심)"})
            if not temp:
                append_row(wr, {"대기번호": qid, "대상": title, "칸": "데이터리스트",
                                "근거": "[자동] 데이터 리스트 행이 없음 → 이대로 올리면 상세만 생기고 검색에는 안 나옴"})

            for t in b.get("tables") or []:
                ref = t.get("데이터셋")
                rid = temp[0][0] if temp else None
                if isinstance(ref, int) and 1 <= ref <= len(temp):
                    rid = temp[ref - 1][0]
                elif ref:
                    for tid, nm in temp:
                        if norm(ref) in (norm(nm), norm(tid)):
                            rid = tid
                            break
                ds_name = next((nm for tid, nm in temp if tid == rid), None)
                append_row(wt, {"대기번호": qid, "데이터셋ID": rid, "제공 데이터셋": t.get("제공 데이터셋") or ds_name,
                                "테이블명(영문)": t.get("테이블명(영문)", t.get("영문")),
                                "테이블명(국문)": t.get("테이블명(국문)", t.get("국문")),
                                "결합 제공": t.get("결합 제공"), "단독 제공": t.get("단독 제공"),
                                "시작연도": t.get("시작연도"), "종료연도": t.get("종료연도"), "비고": t.get("비고")})

            for r in b.get("review") or []:
                append_row(wr, {"대기번호": qid, "대상": s(r.get("대상")) or title, "칸": r.get("칸"),
                                "값": r.get("값"), "근거": r.get("근거")})

            pend_links.add(norm(link)); pend_titles.add(norm(title))
            added.append((qid, title, len(temp), rv.get("판정") or "(검수 없음)"))
            if s(b.get("접수번호")):
                intake_updates.append((s(b.get("접수번호")), qid))

    if added:
        wb.save(QUEUE)
        for no, qid in intake_updates:
            update_intake(no, "검수대기", result=f"검수대기 {qid}")
    for qid, t, k, v in added:
        print(f"[추가] {qid}  {t}  (데이터 리스트 {k}행, 판정 {v})")
    for t, why in skipped:
        print(f"[건너뜀] {t} — {why}")
    if added:
        print(f"→ {QUEUE.name} '자료집' 시트에서 담당자 승인 후 업데이트.bat")


# ── waiting ───────────────────────────────────────────────────────

def cmd_waiting():
    if not QUEUE.exists():
        print("[안내] 검수대기 엑셀이 아직 없습니다.")
        return
    wb = openpyxl.load_workbook(QUEUE, read_only=True, data_only=True)
    lst = [r for _, r in records(wb["데이터리스트"])]
    rows = [r for _, r in records(wb["자료집"]) if not s(r.get("반영 상태"))]
    if not rows:
        print("[안내] 승인 기다리는 묶음이 없습니다.")
        return
    print(f"[승인 대기] {len(rows)}묶음")
    for r in rows:
        q = s(r.get("대기번호"))
        k = sum(1 for x in lst if s(x.get("대기번호")) == q and s(x.get("담당자 승인")) != ROW_EXCLUDE)
        print(f"  {q}  {s(r.get('제목'))}  | 리스트 {k}행 | 에이전트 {s(r.get('에이전트 판정'))}"
              f" | 담당자 {s(r.get('담당자 승인')) or '-'}")


# ── apply: 승인 묶음 → 원본 엑셀 ──────────────────────────────────

def cmd_apply(args=()):
    dry = "--dry" in args
    if not QUEUE.exists():
        print("[반영] 검수대기 엑셀이 없어 넘어갑니다.")
        return 0
    lpath = latest_list()
    qwb = openpyxl.load_workbook(QUEUE)
    wg, wl, wt = qwb["자료집"], qwb["데이터리스트"], qwb["데이터_테이블"]
    wd = qwb[DCAT_SHEET] if DCAT_SHEET in qwb.sheetnames else None
    pend =[(row, r) for row, r in records(wg) if not s(r.get("반영 상태"))]
    ok = [(row, r) for row, r in pend if s(r.get("담당자 승인")) == "승인"]
    rej = [(row, r) for row, r in pend if s(r.get("담당자 승인")) == "반려"]
    if not ok and not rej:
        print(f"[반영] 승인된 새 자료 없음 (대기 {len(pend)}묶음)")
        return 0
    if not dry:
        need_closed(QUEUE, FORM, lpath, INTAKE)

    fwb = openpyxl.load_workbook(FORM)
    fws = fwb["자료입력"]
    lwb = openpyxl.load_workbook(lpath)
    lds, ltb = lwb["데이터셋"], lwb["데이터_테이블"]
    ldc = None                                    # 원본 리스트의 DCAT 시트 — 반영할 게 있을 때 만든다
    ledger = json.load(open(IDS, encoding="utf-8")) if IDS.exists() else {}

    used_g = set(ledger) | {s(r.get("자료집ID")).upper() for _, r in records(fws) if s(r.get("자료집ID"))}
    used_ds = {s(r.get("데이터셋ID")).upper() for _, r in records(lds) if s(r.get("데이터셋ID"))}
    cd_max = max([int(m.group(1)) for i in used_ds if (m := re.match(r"CD[-_ ]?(\d+)$", i))], default=0)

    def next_g():
        n = 1
        while f"G{n:02d}" in used_g:
            n += 1
        used_g.add(f"G{n:02d}")
        return f"G{n:02d}"

    list_recs = records(wl)
    tb_recs = records(wt)
    dc_recs = records(wd) if wd else []
    dc_by = dcat_index(dc_recs)
    stamp = today()
    done = []
    for row, g in ok:
        qid = s(g.get("대기번호"))
        title = s(g.get("제목"))
        if not title:
            print(f"[건너뜀] {qid} — 제목이 비어 있음")
            continue
        gid = next_g()
        fws_row = {h: g.get(h) for h in FORM_COLS}
        fws_row["자료집ID"] = gid
        append_row(fws, fws_row)
        ledger[gid] = {"title": title, "aliases": []}

        idmap, ds_out, skipped = {}, [], []
        for lrow, lr in list_recs:
            if s(lr.get("대기번호")) != qid:
                continue
            tmp = s(lr.get("데이터셋ID"))
            if s(lr.get("담당자 승인")) == ROW_EXCLUDE:
                skipped.append(tmp)
                continue
            if EXTERNAL_ID.match(tmp):
                if tmp.upper() in used_ds:
                    print(f"[건너뜀] {qid} {tmp} — 이미 데이터 리스트에 있는 ID")
                    skipped.append(tmp)
                    continue
                fid = tmp
            else:
                cd_max += 1
                fid = f"CD{cd_max:03d}"
            used_ds.add(fid.upper())
            idmap[tmp] = fid
            rec = {h: lr.get(h) for h in DS_COLS}
            if (qid, tmp) in dc_by:                 # DCAT 시트에서 고친 값이 표시 칸에도 들어가게
                dcat_to_list(dc_by[(qid, tmp)], rec, overwrite=True)
            rec.update({"데이터셋ID": fid, "자료집ID": gid})
            append_row(lds, rec)
            for h in DS_COLS:
                set_cell(wl, lrow, h, rec.get(h))
            ds_out.append(fid)
        for trow, tr in tb_recs:
            if s(tr.get("대기번호")) != qid:
                continue
            fid = idmap.get(s(tr.get("데이터셋ID")))
            if not fid:
                continue
            rec = {h: tr.get(h) for h in TB_COLS}
            rec["데이터셋ID"] = fid
            append_row(ltb, rec)
            set_cell(wt, trow, "데이터셋ID", fid)
        for drow, dr in dc_recs:
            if s(dr.get("대기번호")) != qid:
                continue
            fid = idmap.get(s(dr.get("데이터셋ID")))
            if not fid:
                continue
            if ldc is None:
                ldc = ensure_dcat_sheet(lwb, ["데이터셋ID", "자료집ID"])
            rec = {h: dr.get(h) for h in DCAT_COLS}
            rec.update({"데이터셋ID": fid, "자료집ID": gid, DCAT_HEAD["identifier"]: fid})
            append_row(ldc, rec, copy_style=False)
            set_cell(wd, drow, "데이터셋ID", fid)
            set_cell(wd, drow, DCAT_HEAD["identifier"], fid)

        set_cell(wg, row, "자료집ID", gid)
        set_cell(wg, row, "반영 상태", "반영됨")
        set_cell(wg, row, "반영일", stamp)
        result = f"{gid} / " + (", ".join(ds_out) if ds_out else "리스트 없음(검색 안 됨)")
        done.append((qid, title, gid, ds_out, skipped, s(g.get("접수번호")), result))

    for row, g in rej:
        set_cell(wg, row, "반영 상태", "반려")
        set_cell(wg, row, "반영일", stamp)

    for qid, title, gid, ds_out, skipped, _, _ in done:
        print(f"[반영] {qid} → {gid}  {title}  | 데이터셋 {', '.join(ds_out) or '없음'}"
              + (f"  (제외 {', '.join(skipped)})" if skipped else ""))
    for _, g in rej:
        print(f"[반려] {s(g.get('대기번호'))}  {s(g.get('제목'))}")
    if dry:
        print("[미리보기] --dry 라 저장하지 않았습니다.")
        return 0

    bdir = BACKUP_DIR / datetime.now().strftime("%Y%m%d_%H%M%S")
    bdir.mkdir(parents=True, exist_ok=True)
    for p in (FORM, lpath, IDS, QUEUE):
        if p.exists():
            shutil.copy2(p, bdir / p.name)
    if done:
        fwb.save(FORM)
        lwb.save(lpath)
        json.dump(ledger, open(IDS, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    qwb.save(QUEUE)
    for *_, no, result in done:
        update_intake(no, "반영됨", result=result)
    for _, g in rej:
        update_intake(s(g.get("접수번호")), "제외", memo="담당자 반려")
    print(f"       (반영 전 원본 백업: {bdir.relative_to(BASE)})")
    return len(done)


def dcat_index(dc_recs):
    """DCAT 시트 행 → {(대기번호, 데이터셋ID): {JSON 키: 값}}"""
    rev = {h: k for k, h in DCAT_FIELDS}
    out = {}
    for _, r in dc_recs:
        out[(s(r.get("대기번호")), s(r.get("데이터셋ID")))] = {
            rev[h]: v for h, v in r.items() if h in rev and v not in (None, "")}
    return out


# ── preview: 승인 전 자료를 사이트 모양으로 미리 보기 ─────────────

PREVIEW_DIR = BASE / "_preview"
PREVIEW_PORT = 8765


def cmd_preview(args=()):
    """대기 중(반영 전, 반려 아님) 묶음을 지금 사이트 데이터에 더해 내 컴퓨터에서 띄운다. 원본은 안 바뀐다."""
    if not QUEUE.exists():
        die("[안내] 검수대기 엑셀이 없습니다.")
    sys.path.insert(0, str(BASE))
    import build                                   # 같은 규칙으로 상세 본문·목록을 만든다
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    print("[미리보기] 지금 원본으로 사이트 데이터를 만듭니다 (build.py)…")
    if subprocess.run([sys.executable, str(BASE / "build.py")], cwd=BASE, env=env,
                      capture_output=True).returncode != 0:
        die("[멈춤] build.py 실패 — 업데이트.bat 을 먼저 확인하세요.")
    data = json.load(open(BASE / "data.json", encoding="utf-8"))

    qwb = openpyxl.load_workbook(QUEUE, data_only=True)
    pend = [r for _, r in records(qwb["자료집"])
            if not s(r.get("반영 상태")) and s(r.get("담당자 승인")) != "반려"]
    if not pend:
        die("[안내] 미리 볼 대기 묶음이 없습니다.")
    lst = records(qwb["데이터리스트"])
    tbs = records(qwb["데이터_테이블"])
    dc_by = dcat_index(records(qwb[DCAT_SHEET])) if DCAT_SHEET in qwb.sheetnames else {}
    fields = [h for h in FORM_COLS if h not in build.SKIP]

    shown = []
    for g in pend:
        qid = s(g.get("대기번호"))
        rec_g = {h: g.get(h) for h in FORM_COLS}
        rec_g["제목"] = s(g.get("제목"))
        gkey = f"PREVIEW-{qid}"
        data["guides"][gkey] = build.to_md(rec_g, fields, gkey)
        for _, lr in lst:
            if s(lr.get("대기번호")) != qid or s(lr.get("담당자 승인")) == ROW_EXCLUDE:
                continue
            tmp = s(lr.get("데이터셋ID"))
            raw = {h: lr.get(h) for h in DS_COLS}
            if (qid, tmp) in dc_by:
                dcat_to_list(dc_by[(qid, tmp)], raw, overwrite=True)
            rec = {key: build.cell(raw.get(col)) for col, key in build.COLMAP.items()}
            rec["id"] = tmp
            rec.pop("guideId", None)
            rec["guideId"] = rec["guideFile"] = gkey
            rec["tables"] = [{"en": build.cell(t.get("테이블명(영문)")), "ko": build.cell(t.get("테이블명(국문)")),
                              "combined": build.cell(t.get("결합 제공")).upper() == "O",
                              "solo": build.cell(t.get("단독 제공")).upper() == "O",
                              "startYear": build.cell(t.get("시작연도")), "endYear": build.cell(t.get("종료연도")),
                              "note": build.cell(t.get("비고"))}
                             for _, t in tbs if s(t.get("대기번호")) == qid and s(t.get("데이터셋ID")) == tmp]
            if not rec["tableCount"] and rec["tables"]:
                rec["tableCount"] = str(len(rec["tables"]))
            rec["note"] = ("[미리보기 · 승인 전] " + rec.get("note", "")).strip()
            build.fill_period(rec)
            build.finish_years(rec)
            data["datasets"].insert(0, rec)
            shown.append((qid, tmp, rec["name"]))
    data["count"] = len(data["datasets"])

    PREVIEW_DIR.mkdir(exist_ok=True)
    for f in ("index.html", "chatbot-icon.png"):
        if (BASE / f).exists():
            shutil.copy2(BASE / f, PREVIEW_DIR / f)
    json.dump(data, open(PREVIEW_DIR / "data.json", "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))

    print(f"[미리보기] 승인 전 데이터셋 {len(shown)}개를 더했습니다 (데이터셋ID 의 N001-1 같은 값은 임시 번호):")
    for qid, tmp, nm in shown:
        print(f"       {tmp}  {nm}")
    if "--no-serve" in args:
        print(f"       파일만 만들었습니다: {PREVIEW_DIR}")
        return
    import http.server, functools, threading, webbrowser
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=str(PREVIEW_DIR))
    handler.log_message = lambda *a, **k: None
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", PREVIEW_PORT), handler)
    first = shown[0][1] if shown else ""
    url = f"http://localhost:{PREVIEW_PORT}/#/dataset/{first}" if first else f"http://localhost:{PREVIEW_PORT}/"
    print(f"\n       브라우저에서 엽니다: {url}")
    print(f"       다른 것은 검색창에 이름을 치면 됩니다. 끝내려면 이 창에서 Ctrl+C (또는 창 닫기).")
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


# ── update: apply → build → git push ──────────────────────────────

def git(*a, check=False):
    p = subprocess.run(["git", "-c", "core.quotepath=false", *a], cwd=BASE,
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if check and p.returncode != 0:
        raise RuntimeError((p.stderr or p.stdout).strip())
    return p


def git_ok():
    try:
        return git("rev-parse", "--is-inside-work-tree").returncode == 0 and bool(git("remote").stdout.strip())
    except FileNotFoundError:
        return False


def sync_before():
    """원격에 새 커밋(다른 사람 수정, Actions 의 자료집ID 자동 커밋)이 있으면 먼저 받는다."""
    if git("fetch", "--quiet").returncode != 0:
        print("[경고] GitHub 연결 실패 — 최신본 확인 없이 진행합니다.")
        return True
    behind = git("rev-list", "--count", "HEAD..@{u}").stdout.strip()
    if behind and behind != "0":
        print(f"[동기화] GitHub 에 새 커밋 {behind}개 → 먼저 받습니다.")
        p = git("pull", "--rebase", "--autostash")
        if p.returncode != 0:
            git("rebase", "--abort")
            print((p.stderr or p.stdout).strip())
            print("[멈춤] 최신본을 받지 못했습니다(같은 엑셀을 양쪽에서 고쳤을 수 있음). 담당자에게 문의하세요.")
            return False
    return True


def publish(applied):
    paths = [FORM, latest_list(), IDS]
    names = [str(p.relative_to(BASE)) for p in paths if p.exists()]
    git("add", "--", *names)
    if git("diff", "--cached", "--quiet", "--", *names).returncode == 0:
        print("[올리기] 바뀐 원본이 없어 올릴 것이 없습니다.")
        return True
    msg = f"업데이트: 자료 반영 ({now()})"
    if applied:
        msg += f" — 새 자료집 {applied}건"
    p = git("commit", "-m", msg, "--", *names)
    if p.returncode != 0:
        print((p.stderr or p.stdout).strip())
        print("[멈춤] 커밋 실패.")
        return False
    print(f"[올리기] 커밋: {msg}")
    for attempt in (1, 2):
        p = git("push")
        if p.returncode == 0:
            print("[올리기] GitHub 에 올렸습니다. 몇 분 뒤 Actions 가 사이트에 배포합니다.")
            return True
        if attempt == 1:
            print("[올리기] 원격이 앞서 있어 받아서 다시 올립니다.")
            q = git("pull", "--rebase", "--autostash")
            if q.returncode != 0:
                git("rebase", "--abort")
                print((q.stderr or q.stdout).strip())
                break
    print((p.stderr or p.stdout).strip())
    print("[멈춤] push 실패. 커밋은 내 컴퓨터에 남아 있습니다 — 담당자에게 문의하세요.")
    return False


def cmd_update(args):
    no_push = "--no-push" in args
    use_git = not no_push and git_ok()
    if not no_push and not use_git:
        print("[경고] git 저장소/원격을 찾지 못해 내 컴퓨터에서만 갱신합니다.")
    if use_git and not sync_before():
        return 1
    print("── 1/3 승인된 새 자료 반영 ──")
    applied = cmd_apply()
    print("\n── 2/3 data.json 만들기 (build.py) ──")
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    if subprocess.run([sys.executable, str(BASE / "build.py")], cwd=BASE, env=env).returncode != 0:
        print("[멈춤] build.py 실패 — 사이트에 올리지 않았습니다.")
        return 1
    print("\n── 3/3 사이트에 올리기 ──")
    if not use_git:
        print("[안내] 올리기 생략 (내 컴퓨터의 data.json 만 갱신).")
        return 0
    return 0 if publish(applied) else 1


def main():
    a = sys.argv[1:]
    if not a or a[0] in ("-h", "--help", "help"):
        print(__doc__)
        return 0
    c, rest = a[0], a[1:]
    if c == "init":
        cmd_init()
    elif c == "todo":
        cmd_todo()
    elif c == "status":
        cmd_status(rest)
    elif c == "add":
        cmd_add(rest)
    elif c == "waiting":
        cmd_waiting()
    elif c == "apply":
        cmd_apply(rest)
    elif c == "preview":
        cmd_preview(rest)
    elif c == "update":
        return cmd_update(rest)
    else:
        die(f"모르는 명령: {c}\n" + __doc__)
    return 0


if __name__ == "__main__":
    sys.exit(main() or 0)
