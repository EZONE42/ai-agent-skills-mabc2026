import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 스타일 정의
hdr_font = Font(bold=True, size=11, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="2F5496")
sub_hdr_fills = {
    "①": "1F4E79", "②": "2E75B6", "③": "548235",
    "④": "BF8F00", "⑤": "7030A0", "⑥": "C55A11", "⑦": "7030A0",
}
miss_font = Font(italic=True, color="C00000")
miss_fill = PatternFill("solid", fgColor="FFF2CC")
est_font = Font(italic=True, color="7F6000")
est_fill = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

def style_header(ws, row, ncols, fill=None):
    fill = fill or hdr_fill
    for c in range(1, ncols+1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = hdr_font
        cell.alignment = center
        cell.border = border

def write_data_row(ws, row, vals, miss_cols=None, est_cols=None):
    miss_cols = miss_cols or set()
    est_cols = est_cols or set()
    for i, v in enumerate(vals, start=1):
        cell = ws.cell(row=row, column=i, value=v)
        cell.alignment = wrap
        cell.border = border
        s = str(v)
        if i in miss_cols and "[원본 확인 필요]" in s:
            cell.font = miss_font
            cell.fill = miss_fill
        if i in est_cols and ("LLM 추정" in s or "[명명 확인 필요]" in s or "[isomer 원본 확인 필요]" in s):
            cell.font = est_font
            cell.fill = est_fill

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def add_title_row(ws, row, text, ncols):
    ws.cell(row=row, column=1, value=text).font = Font(bold=True, size=13)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    ws.cell(row=row, column=1).alignment = wrap

# ===== 데이터 =====
REC = "REC-001"
TITLE = "Phase-change properties of GeSbTe thin films deposited by plasma-enhanced atomic layer deposition"
AUTHORS = "Song et al. (2015)"
DOI = "10.1186/s11671-015-0815-5"
FIELD_MATERIAL = "반도체·메모리 / GST, GeSb8Te phase-change thin film (plasma-enhanced ALD)"

# 그룹① 메타데이터
A = REC
B = "Song2015_GST_01"
C = TITLE
D = AUTHORS
E = DOI
F = FIELD_MATERIAL

# 그룹②
G = ("Ge[(CH3)2N]4 (tetrakis(dimethylamido)germanium — LLM 추정 풀네임, [명명 확인 필요]); "
     "Sb[(CH3)2N]3 (tris(dimethylamido)antimony(III) — LLM 추정 풀네임, [명명 확인 필요]); "
     "Te(C4H9)2 (dibutyltelluride 계열 — [isomer 원본 확인 필요]); "
     "H2 플라즈마 (환원제)")
H = "[원본 확인 필요]"
I = "[원본 확인 필요]"
J = "[원본 확인 필요]"
K = "[구조적 N/A: 기상 ALD 공정 — 용매 없음]"
L = "[원본 확인 필요] (H2 플라즈마는 환원제 역할, 촉매 아님)"
M = "plasma-enhanced ALD reactor (Beneq TFS 500 ALD system)"
N = "H2 플라즈마 (rf power 150 W, rf frequency 13.56 MHz)"
O = "1: ALD 사이클 (Sb-Te-Ge 전구체 펄스 순서, 각 사이클 4펄스: 전구체 펄스 → 퍼지 → H2 플라즈마 노출 → 퍼지)"

# 그룹③
P = "190–250 ℃ (wafer temperature range)"
Q = "[원본 확인 필요]"
R = ("각 전구체 증착 사이클은 4개의 연속 펄스로 구성: "
     "(i) 전구체 증기 펄스 → (ii) 퍼지 펄스 → (iii) H2 플라즈마 노출 펄스 → (iv) 또 다른 퍼지 펄스. "
     "전구체 펄스 순서: Sb-Te-Ge. 양이온 조성비 제어를 위해 전구체 사이클 비율 변경.")
S = "[원본 확인 필요]"
T = "[원본 확인 필요]"
U = "[원본 확인 필요]"
V = "[원본 확인 필요]"
W = "plasma-enhanced ALD"
X = "박막 (thin film)"
Y = "[원본 확인 필요]"
Z = "[원본 확인 필요]"

# 그룹④ (모두 구조적 N/A)
AA = "[구조적 N/A: ALD 박막 공정 — Quench 해당 없음]"
AB = "[구조적 N/A: ALD 박막 공정 — 추출 해당 없음]"
AC = "[구조적 N/A: ALD 박막 공정 — 농축·여과 해당 없음]"
AD = "[구조적 N/A: ALD 박막 공정 — 건조제 해당 없음]"
AE = "[구조적 N/A: ALD 박막 공정 — 정제 해당 없음]"
AF = "[구조적 N/A: ALD 박막 공정 — 정제 상세 해당 없음]"
AG = "[구조적 N/A: ALD 박막 공정 — 산물량·수율 해당 없음]"

# 그룹⑤
AH = "[원본 확인 필요]"
AI = "[원본 확인 필요]"
AJ = "[원본 확인 필요]"
AK = "XRD, SEM (FESEM) 수행 — 상세 데이터 [원본 확인 필요]"
AL = "[원본 확인 필요]"
AM = "[구조적 N/A: 비키랄 소재]"

# 그룹⑥
AN = "SI 통일: ○ (온도 ℃ 통일, 압력 미기재로 일부 N/A)"
AO = ("H(시약량), I(순도), J(출처), Q(가열방식), S(반응시간), T(압력), U(반응외관), "
      "V(모니터링), Y(위해물질), Z(스케일), AH~AL 대부분, AM(N/A) — [원본 확인 필요]")
AP = "p.2 Methods, p.3~5 Results and discussion, p.5 Conclusions"
AQ = "AI 1차 추출 완료 / 사람 검토 필요"
AR = "CC-BY 4.0 (원문 참고문헌 참조)"
AS = ("GST/GeSb8Te 박막 ALD 증착 논문. 선행 연구에서는 PVD GST와 비교. "
      "GeSb8Te가 GST 대비 빠른 스위칭 속도, 낮은 reset 전압 특성을 보임.")

# 반도체_박막_확장필드 (11항목)
SEMI_SUBS = "Si3N4/Si 기판"
SEMI_METHOD = "plasma-enhanced ALD"
SEMI_PRECURSOR_FLOW = "Ge[(CH3)2N]4, Sb[(CH3)2N]3, Te(C4H9)2 (전구체 펄스); H2 플라즈마 (환원제)"
SEMI_CHAMBER_P = "[원본 확인 필요]"
SEMI_RF = "150 W (rf power), 13.56 MHz (rf frequency)"
SEMI_PROC_TEMP_TIME = "190–250 ℃ (wafer temperature); cycle 수 미기재"
SEMI_THICKNESS = "GST ~60 nm, Sb2Te3 ~70 nm, GeSb8Te ~70 nm (FESEM 측정)"
SEMI_ANNEAING = "[원본 확인 필요]"
SEMI_CLEAN_ETCH = "[원본 확인 필요]"
SEMI_TOOL = "Beneq TFS 500 ALD system"
SEMI_METROLGY = "FESEM, XRD"

# 성능지표_확장필드 (반도체·메모리)
SET_V_GST = "[원본 확인 필요] (threshold voltage 6.1 V 언급, set 전압 별도 미기재)"
SET_V_GeSb8Te = "[원본 확인 필요]"
RESET_V_GST = "약 6.7 V (ALD GST 기반 PCM 셀)"
RESET_V_GeSb8Te = "약 2.1 V (ALD GeSb8Te 기반 PCM 셀)"
SWITCH_SPEED_GST = "set 속도: 1,000 ns (ALD GST set 프로그래밍에 필요)"
SWITCH_SPEED_GeSb8Te = "GST 대비 10배 이상 빠른 스위칭 속도 (정확한 수치 [원본 확인 필요])"
ENDURANCE = "[원본 확인 필요]"
RETENTION = "[원본 확인 필요]"
ONOFF_RATIO = "[원본 확인 필요]"

# 검증_테스트로그 데이터 (a/b/c/d)
a_count = 21
b_count = 15
c_count = 9
d_count = 0
accuracy = a_count / (a_count + d_count) * 100  # 100%
checklist = (a_count + b_count) / (a_count + b_count + d_count) * 100  # 100%
reviewer_comment = (
    f"(b) {b_count}건 — 원문 미기재이므로 [원본 확인 필요]로 정상 플래그 "
    f"(예: 시약량·순도·출처·반응시간·압력 등 논문에 미기재). "
    f"(c) {c_count}건 — 분야/공정상 구조적 N/A이므로 정상 처리 "
    f"(예: 기상 ALD 공정이라 용매·추출·건조·NMR·정제·산물량이 해당 없음, 비키랄 소재라 광학순도 N/A). "
    f"(d) {d_count}건 — AI 자체 판정이며 사람 대조 전 값(잠정)."
)

# ===== 워크북 생성 =====
wb = openpyxl.Workbook()

# ---------- 시트 1: 실험기록_표준양식 (45컬럼) ----------
ws1 = wb.active
ws1.title = "실험기록_표준양식"
cols1 = [
    "A: Record ID","B: Sample ID","C: 논문제목","D: 저자/연도","E: DOI(PID)","F: 연구분야·대상소재",
    "G: 전구체/시약 명칭","H: 시약량","I: 순도","J: 시약 출처","K: 용매","L: 촉매·첨가제","M: 장치/기구",
    "N: 분위기·환경","O: 합성단계",
    "P: 온도","Q: 가열/냉각 방식","R: 첨가 순서·시간·방법","S: 반응 시간","T: 압력","U: 반응 외관",
    "V: 모니터링","W: 합성 접근법","X: 형태/형상","Y: 위해물질","Z: 스케일",
    "AA: Quench","AB: 추출","AC: 농축·여과","AD: 건조제","AE: 정제 방법","AF: 정제 상세","AG: 최종 산물량·수율",
    "AH: 외관·안정성","AI: 융점/끓는점","AJ: 분광데이터","AK: XRD·SEM·UV-vis·FTIR·Raman","AL: 순도","AM: 광학순도",
    "AN: 단위(SI)·통일여부","AO: 누락변수","AP: 원문위치","AQ: 추출신뢰도·검증상태","AR: 데이터 라이선스","AS: 비고·특이사항"
]
add_title_row(ws1, 1, "[연구실 표준 기록 양식] Song2015_GST_GeSb8Te_ALD_추출결과_표준기록양식", 45)
for i, h in enumerate(cols1, start=1):
    ws1.cell(row=3, column=i, value=h)
style_header(ws1, 3, 45, hdr_fill)
data1 = [A,B,C,D,E,F,G,H,I,J,K,L,M,N,O,P,Q,R,S,T,U,V,W,X,Y,Z,AA,AB,AC,AD,AE,AF,AG,AH,AI,AJ,AK,AL,AM,AN,AO,AP,AQ,AR,AS]
miss1 = {8,9,10,15,17,18,19,20,21,22,23,24,28,29,30,31,32,33,34,36,37}  # H,I,J,S,T,U,V,Y,Z,AA,AF,AI,AJ,AL 등
est1 = {7}  # G
write_data_row(ws1, 5, data1, miss_cols=miss1, est_cols=est1)
set_widths(ws1, [10,18,30,22,22,30,45,16,14,16,18,18,28,28,14,16,16,16,16,16,16,16,26,14,16,16,24,24,24,24,24,24,24,18,14,18,18,14,14,20,24,18,16,16,30,38])
ws1.row_dimensions[5].height = 240
ws1.freeze_panes = "B5"

# ---------- 시트 2: AI_Output_Long_Format (12컬럼) ----------
ws2 = wb.create_sheet("AI_Output_Long_Format")
add_title_row(ws2, 1, "AI 1차 출력 (Long Format) — REC-001", 12)
long_headers = ["Record ID","Standard Section","Field Name","Required/Optional",
                "Extracted Value","Standardized Value","Unit","Source Page/Section",
                "Evidence Sentence","Applied Rule","Confidence","Validation Status"]
for i, h in enumerate(long_headers, start=1):
    ws2.cell(row=2, column=i, value=h)
style_header(ws2, 2, 12)
# 필드별 행 생성 (45개)
fields = [
    ("①","A: Record ID", A, A, "", "", "", "p.1", f"논문 첫 페이지 기록", "메타데이터 자동 채번", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("①","B: Sample ID", B, B, "", "", "", "p.1", "논문 제목+DOI 기반 생성", "메타데이터 자동 생성", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("①","C: 논문제목", C, C, "", "", "", "p.1", "Title: Phase-change properties of GeSbTe thin films deposited by plasma-enhanced atomic layer deposition", "원문 제목 그대로", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("①","D: 저자/연도", D, D, "", "", "", "p.1", "Song et al. (2015)", "원문 저자/연도", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("①","E: DOI(PID)", E, E, "", "", "", "p.1", "DOI 10.1186/s11671-015-0815-5", "원문 DOI", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("①","F: 연구분야·대상소재", F, F, "", "", "", "p.1, Abstract", "Phase-change memory; ALD; GST, GeSb8Te", "키워드 기반 판단", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","G: 전구체/시약 명칭", G, G, "", "", "", "p.2 Methods, Abstract", "Ge[(CH3)2N]4, Sb[(CH3)2N]3, Te(C4H9)2 as precursors; H2 plasma as reducing agent", "약어 3층 처리 + 금속-리간드 복합체 가드레일(§2-B')", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","H: 시약량", H, H, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","I: 순도", I, I, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","J: 시약 출처", J, J, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","K: 용매", K, K, "", "", "", "—", "[구조적 N/A: 기상 ALD 공정 — 용매 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","L: 촉매·첨가제", L, L, "", "", "", "p.2 Methods", "H2 plasma as reducing agent (촉매 아님)", "원문 기반 판단", "중간", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","M: 장치/기구", M, M, "", "", "", "p.2 Methods", "plasma-enhanced ALD reactor (Beneq TFS 500 ALD system)", "원문 장치명", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","N: 분위기·환경", N, N, "W, MHz", "150 W, 13.56 MHz", "", "p.2 Methods", "rf plasma applied (rf power of 150 W, rf frequency of 13.56 MHz)", "원문 값 + 단위 병기", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("②","O: 합성단계", O, O, "", "", "", "p.2 Methods", "각 전구체 증착 사이클은 4펄스 구성, 전구체 펄스 순서 Sb-Te-Ge", "원문 공정 설명", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","P: 온도", P, P, "℃", "190–250 ℃", "", "p.2 Methods", "wafer temperatures ranging from 190 to 250°C", "℃ 통일", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","Q: 가열/냉각 방식", Q, Q, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","R: 첨가 순서·시간·방법", R, R, "", "", "", "p.2 Methods", "각 사이클 4펄스: 전구체 증기 펄스 → 퍼지 → H2 플라즈마 노출 → 퍼지; 전구체 펄스 순서 Sb-Te-Ge", "원문 공정 상세", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","S: 반응 시간", S, S, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","T: 압력", T, T, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","U: 반응 외관", U, U, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","V: 모니터링", V, V, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","W: 합성 접근법", W, W, "", "", "", "p.2 Methods", "plasma-enhanced ALD", "원문 합성 접근법", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","X: 형태/형상", X, X, "", "", "", "p.3 Results", "박막 (thin film), 두께 ~60–70 nm", "원문 형태", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","Y: 위해물질", Y, Y, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("③","Z: 스케일", Z, Z, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AA: Quench", AA, AA, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — Quench 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AB: 추출", AB, AB, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 추출 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AC: 농축·여과", AC, AC, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 농축·여과 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AD: 건조제", AD, AD, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 건조제 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AE: 정제 방법", AE, AE, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 정제 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AF: 정제 상세", AF, AF, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 정제 상세 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("④","AG: 최종 산물량·수율", AG, AG, "", "", "", "—", "[구조적 N/A: ALD 박막 공정 — 산물량·수율 해당 없음]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AH: 외관·안정성", AH, AH, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AI: 융점/끓는점", AI, AI, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AJ: 분광데이터", AJ, AJ, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AK: XRD·SEM·UV-vis·FTIR·Raman", AK, AK, "", "", "", "p.3~4 Results", "XRD patterns, SEM surface micrographs (FESEM) 수행", "원문 특성분석 방법", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AL: 순도", AL, AL, "", "", "", "—", "[원본 확인 필요]", "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑤","AM: 광학순도", AM, AM, "", "", "", "—", "[구조적 N/A: 비키랄 소재]", "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AN: 단위(SI)·통일여부", AN, AN, "", "", "", "—", "SI 통일: ○ (온도 ℃ 통일, 압력 미기재로 일부 N/A)", "단위 규칙 요약", "중간", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AO: 누락변수", AO, AO, "", "", "", "—", "H,I,J,Q,S,T,U,V,Y,Z,AH~AL 대부분,AM(N/A) — [원본 확인 필요]", "누락변수 목록", "중간", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AP: 원문위치", AP, AP, "", "", "", "—", "p.2 Methods, p.3~5 Results and discussion, p.5 Conclusions", "원문 위치", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AQ: 추출신뢰도·검증상태", AQ, AQ, "", "", "", "—", "AI 1차 추출 완료 / 사람 검토 필요", "검증상태 기본값", "중간", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AR: 데이터 라이선스", AR, AR, "", "", "", "p.1 Copyright", "CC-BY 4.0", "원문 라이선스", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    ("⑥","AS: 비고·특이사항", AS, AS, "", "", "", "—", "GST/GeSb8Te 박막 ALD 증착 논문; GeSb8Te가 GST 대비 빠른 스위칭 속도, 낮은 reset 전압", "원문 내용 요약", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
]
for r, row_vals in enumerate(fields, start=3):
    # 필드명 행: Record ID, Standard Section, Field Name, Required/Optional, Extracted Value, Standardized Value, Unit, Source, Evidence, Rule, Confidence, Validation Status
    section, fname, ext_val, std_val, unit, _, _, src, ev, rule, conf, val_status = row_vals
    rec_id = REC
    req_opt = "Required" if section in ("①","②","③","④","⑤") else "Required"
    row_data = [rec_id, section, fname, req_opt, ext_val, std_val, unit, src, ev, rule, conf, val_status]
    miss = {4,5,6,7,8,9} if ("[원본 확인 필요]" in str(ext_val) or "[구조적 N/A" in str(ext_val)) else set()
    est = {5,6} if ("LLM 추정" in str(ext_val) or "[명명 확인 필요]" in str(ext_val) or "[isomer 원본 확인 필요]" in str(ext_val)) else set()
    write_data_row(ws2, r, row_data, miss_cols=miss, est_cols=est)
set_widths(ws2, [10,12,22,12,32,26,12,18,38,22,8,18])
ws2.freeze_panes = "A3"

# ---------- 시트 3: 추출근거·검증로그 (8컬럼) ----------
ws3 = wb.create_sheet("추출근거·검증로그")
add_title_row(ws3, 1, "추출근거·검증로그 (FAIR Provenance) — REC-001", 8)
log_headers = ["Record ID","필드명","AI 추출값","원문 위치","근거 문장","적용 규칙","신뢰도","사람 검토 결과"]
for i, h in enumerate(log_headers, start=1):
    ws3.cell(row=2, column=i, value=h)
style_header(ws3, 2, 8)
log_rows = [
    (REC, "G: 전구체/시약 명칭", G, "p.2 Methods, Abstract",
     "Ge[(CH3)2N]4, Sb[(CH3)2N]3, Te(C4H9)2 as precursors; H2 plasma as reducing agent",
     "약어 3층 처리 + 금속-리간드 복합체 가드레일(§2-B')", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "P: 온도", P, "p.2 Methods",
     "wafer temperatures ranging from 190 to 250°C", "℃ 통일", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "R: 첨가 순서·시간·방법", R, "p.2 Methods",
     "Each precursor deposition cycle is composed of four consecutive pulses: (i) a pulse of precursor vapor, (ii) a purge pulse, (iii) a pulse for exposure to H2 plasma, and (iv) another purge pulse. The sequence of precursor pulses was Sb-Te-Ge.",
     "원문 공정 상세 인용", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "N: 분위기·환경", N, "p.2 Methods",
     "During the H2 plasma pulse period, a radio frequency (rf) plasma was applied (rf power of 150 W, rf frequency of 13.56 MHz) to the reaction chamber.",
     "원문 값 + 단위 병기", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "M: 장치/기구", M, "p.2 Methods",
     "The Sb2Te3 and Ge-Sb-Te films were deposited on Si3N4/Si substrates using a plasma-enhanced ALD reactor (Beneq TFS 500 ALD system)",
     "원문 장치명", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "W: 합성 접근법", W, "p.2 Methods",
     "deposited by plasma-enhanced atomic layer deposition (ALD) method", "원문 합성 접근법", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "AK: XRD·SEM·UV-vis·FTIR·Raman", AK, "p.3~4 Results",
     "XRD patterns of GeSb8Te thin film deposited on Si3N4/Si substrate at substrate temperature of 200°C are shown in Figure 2. SEM surface micrographs...",
     "원문 특성분석 방법", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "AS: 비고·특이사항", AS, "p.4~5 Results, Conclusions",
     "Compared with GST-based device, GeSb8Te-based device exhibits a faster switching speed and reduced reset voltage...",
     "원문 내용 요약", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "H: 시약량", "[원본 확인 필요]", "—", "[원본 확인 필요]",
     "누락처리 규칙", "낮음", "AI 1차 추출 완료 / 사람 검토 필요"),
    (REC, "K: 용매", "[구조적 N/A: 기상 ALD 공정 — 용매 없음]", "—", "[구조적 N/A: 기상 ALD 공정 — 용매 없음]",
     "구조적 N/A 처리", "높음", "AI 1차 추출 완료 / 사람 검토 필요"),
]
for r, row_vals in enumerate(log_rows, start=3):
    miss = {3,4,5} if "[원본 확인 필요]" in str(row_vals[2]) or "[구조적 N/A" in str(row_vals[2]) else set()
    est = {3,5} if ("LLM 추정" in str(row_vals[2]) or "[명명 확인 필요]" in str(row_vals[2]) or "[isomer 원본 확인 필요]" in str(row_vals[2])) else set()
    write_data_row(ws3, r, list(row_vals), miss_cols=miss, est_cols=est)
set_widths(ws3, [10,22,32,18,40,22,8,18])
ws3.freeze_panes = "A3"

# ---------- 시트 4: 반도체_박막_확장필드 (11항목) ----------
ws4 = wb.create_sheet("반도체_박막_확장필드")
add_title_row(ws4, 1, "반도체·박막 확장필드 — REC-001", 11)
semi_headers = ["substrate/wafer","deposition method","precursor/gas flow","chamber pressure",
                "RF power","process temp/time","thickness","annealing","clean/etch","tool/chamber ID","metrology"]
for i, h in enumerate(semi_headers, start=1):
    ws4.cell(row=2, column=i, value=h)
style_header(ws4, 2, 11)
data4 = [SEMI_SUBS, SEMI_METHOD, SEMI_PRECURSOR_FLOW, SEMI_CHAMBER_P, SEMI_RF,
         SEMI_PROC_TEMP_TIME, SEMI_THICKNESS, SEMI_ANNEAING, SEMI_CLEAN_ETCH, SEMI_TOOL, SEMI_METROLGY]
miss4 = {4,8,9}
write_data_row(ws4, 3, data4, miss_cols=miss4)
set_widths(ws4, [16,20,30,16,18,18,18,16,16,16,18])
ws4.freeze_panes = "A3"

# ---------- 시트 5: 성능지표_확장필드 ----------
ws5 = wb.create_sheet("성능지표_확장필드")
add_title_row(ws5, 1, "성능지표_확장필드 (반도체·메모리) — REC-001", 6)
perf_headers = ["소재","set 전압 (V)","reset 전압 (V)","switching speed","endurance (cycles)","retention","on/off ratio"]
for i, h in enumerate(perf_headers, start=1):
    ws5.cell(row=2, column=i, value=h)
style_header(ws5, 2, 7)
# GST 행
data5_gst = [SET_V_GST, RESET_V_GST, SWITCH_SPEED_GST, ENDURANCE, RETENTION, ONOFF_RATIO]
# GeSb8Te 행
data5_ge = [SET_V_GeSb8Te, RESET_V_GeSb8Te, SWITCH_SPEED_GeSb8Te, ENDURANCE, RETENTION, ONOFF_RATIO]
write_data_row(ws5, 3, ["GST (ALD)"]+data5_gst, miss_cols={2,3,4,5,6,7}, est_cols={2,3,4,5,6,7})
ws5.cell(row=3, column=1).value = "GST (ALD)"
write_data_row(ws5, 4, ["GeSb8Te (ALD)"]+data5_ge, miss_cols={2,3,4,5,6,7}, est_cols={2,3,4,5,6,7})
ws5.cell(row=4, column=1).value = "GeSb8Te (ALD)"
set_widths(ws5, [16,14,16,24,18,12,14])
ws5.freeze_panes = "A3"

# ---------- 시트 6: 검증_테스트로그 ----------
ws6 = wb.create_sheet("검증_테스트로그")
add_title_row(ws6, 1, "검증_테스트로그 (4분류) — T-01 Song2015_GST_GeSb8Te_ALD", 13)
test_headers = ["Test ID","논문명","수작업 시간","AI 추출 시간",
                "정확 추출/총 필드 (a/d)","(a) 근거 기반 추출 성공","(b) 원문 미기재 → [원본 확인 필요]",
                "(c) 분야/공정상 구조적 N/A","(d) 오류 또는 재검토 필요",
                "정확 추출률(%)","체크리스트 충족률(%)","단위변환 성공","검토자 의견"]
for i, h in enumerate(test_headers, start=1):
    ws6.cell(row=2, column=i, value=h)
style_header(ws6, 2, 13)
data6 = [ "T-01", "첫번째테스트논문.pdf (Song et al. 2015, DOI 10.1186/s11671-015-0815-5)",
          "[원본 확인 필요]", "약 2 min",
          f"{a_count}/{a_count + d_count} (a/d 기준, 잠정)",
          a_count, b_count, c_count, d_count,
          "[사람 검토 후 입력]", "[사람 검토 후 입력]", "O", reviewer_comment ]
write_data_row(ws6, 3, data6, miss_cols={3}, est_cols=set())
set_widths(ws6, [8,40,14,14,16,18,20,18,16,12,14,10,60])
ws6.row_dimensions[3].height = 80
ws6.freeze_panes = "A3"

# ---------- 시트 7: 출처·참고문헌 ----------
ws7 = wb.create_sheet("출처·참고문헌")
add_title_row(ws7, 1, "출처·참고문헌", 3)
ref_headers = ["표준/출처","출처"]
for i, h in enumerate(ref_headers, start=1):
    ws7.cell(row=2, column=i, value=h)
style_header(ws7, 2, 2)
refs = [
    ("DOI", DOI),
    ("논문 제목", TITLE),
    ("저자/연도", AUTHORS),
    ("라이선스", "CC-BY 4.0 (원문 참고문헌 참조)"),
    ("재현가능 합성 프로토콜 (금표준)", "Organic Syntheses — Author Checklist"),
    ("FAIR 데이터 원칙", "Wilkinson et al., The FAIR Guiding Principles, Sci. Data 3:160018 (2016)"),
    ("재료과학 FAIR 메타데이터", "Shared metadata for data-centric materials science, Nat. Sci. Data (2023)"),
]
for r, (k, v) in enumerate(refs, start=3):
    ws7.cell(row=r, column=1, value=k).border = border
    ws7.cell(row=r, column=2, value=v).border = border
    ws7.cell(row=r, column=1).alignment = wrap
    ws7.cell(row=r, column=2).alignment = wrap
set_widths(ws7, [30,60])
ws7.freeze_panes = "A3"

# ---------- 시트 8: 사용가이드_Timely ----------
ws8 = wb.create_sheet("사용가이드_Timely")
add_title_row(ws8, 1, "사용가이드_Timely (적용 9단계 요약)", 2)
guide_headers = ["단계","설명"]
for i, h in enumerate(guide_headers, start=1):
    ws8.cell(row=2, column=i, value=h)
style_header(ws8, 2, 2)
guide = [
    ("1","논문 PDF 업로드 (+ 선택: abbreviations.csv 약어 매핑 파일)"),
    ("2","\"이 논문의 합성 조건을 연구실 표준 양식으로 추출해줘\" 요청"),
    ("3","pdf-tools로 PDF 텍스트 추출 (페이지별 텍스트 + 위치 정보 확보)"),
    ("4","SKILL.md 매뉴얼 규칙 적용하여 45컬럼 구조로 추출 (그룹 ①→⑥)"),
    ("5","AI_Output_Long_Format (12컬럼) → 실험기록_표준양식 (45컬럼)으로 정리·변환"),
    ("6","추출근거·검증로그에 원문 위치·근거 문장 기록 (FAIR Provenance)"),
    ("7","분야별 확장필드 자동 활성화 (반도체_박막_확장필드, 성능지표_확장필드 등)"),
    ("8","[원본 확인 필요] / [구조적 N/A] / [명명 확인 필요] 항목 별도 표시"),
    ("9","엑셀(.xlsx) 파일 자동 생성 → share_file로 공유"),
]
for r, (k, v) in enumerate(guide, start=3):
    ws8.cell(row=r, column=1, value=k).border = border
    ws8.cell(row=r, column=2, value=v).border = border
    ws8.cell(row=r, column=1).alignment = wrap
    ws8.cell(row=r, column=2).alignment = wrap
set_widths(ws8, [8,80])
ws8.freeze_panes = "A3"

# ---------- 시트 9: 단위·규칙_정의서 ----------
ws9 = wb.create_sheet("단위·규칙_정의서")
add_title_row(ws9, 1, "단위·규칙_정의서 (이번 추출 적용 규칙 요약)", 4)
rule_headers = ["항목","원문 단위","변환 식 / 출력 포맷","적용 대상"]
for i, h in enumerate(rule_headers, start=1):
    ws9.cell(row=2, column=i, value=h)
style_header(ws9, 2, 4)
rules = [
    ("온도", "°C (원문: 190 to 250°C)", "℃로 통일, 원문 병기: \"190–250 ℃\"", "P3 (온도)"),
    ("압력", "미기재", "[원본 확인 필요]", "T3 (압력)"),
    ("시간", "미기재 (cycle 수 미기재)", "[원본 확인 필요]", "S3 (반응 시간)"),
    ("질량/몰", "미기재", "[원본 확인 필요]", "H3 (시약량)"),
    ("rf 전력", "150 W, 13.56 MHz", "W, MHz 그대로 병기", "N3 (분위기)"),
    ("두께", "nm (원문: 60-nm, 70-nm 등)", "nm 통일, 원문 병기", "반도체_박막 확장"),
    ("전압", "V (원문: 6.7 V, 2.1 V 등)", "V 그대로, 기준 전극 명시", "성능지표_확장필드"),
    ("시간 (set speed)", "ns (원문: 1,000 ns, 100 ns 등)", "ns 그대로", "성능지표_확장필드"),
    ("SI 원칙", "모든 수치", "key:value에 units 명시 (예: temperature: 190–250 # degC)", "전 수치 필드"),
    ("누락 변수", "원문 미기재", "빈칸 금지 → [원본 확인 필요]", "모든 필드"),
    ("구조적 N/A", "ALD 박막 공정", "[구조적 N/A: ALD 박막 공정 — 해당 없음]", "그룹④, AM 등"),
    ("약어 3층 처리", "Ge[(CH3)2N]4 등", "Layer1(CSV) → Layer2(템플릿DB+LLM) → Layer3(API). 금속-리간드 복합체는 LLM 추정 확정 금지(§2-B')", "G3 (전구체)"),
]
for r, (k, v1, v2, v3) in enumerate(rules, start=3):
    ws9.cell(row=r, column=1, value=k).border = border
    ws9.cell(row=r, column=2, value=v1).border = border
    ws9.cell(row=r, column=3, value=v2).border = border
    ws9.cell(row=r, column=4, value=v3).border = border
    for c in range(1,5):
        ws9.cell(row=r, column=c).alignment = wrap
set_widths(ws9, [16,24,40,22])
ws9.freeze_panes = "A3"

outfile = "Song2015_GST_GeSb8Te_ALD_추출결과_표준기록양식.xlsx"
wb.save(outfile)
print("saved:", outfile)
