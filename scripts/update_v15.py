# -*- coding: utf-8 -*-
"""v15: KPX 「2026년 9월 수요자원거래시장 현황 및 운영정보」(2026.11.23 게시, 참여현황 2026.11월 기준) 반영.
7·8월분(2026.9.21·10.21 게시)은 9월분 누적·월별표에 포함되므로 9월분 하나로 갱신.
DR_수요반응 시트 값 갱신 + H절 키 1행(국민DR_RBP_비수도권) 추가 + 출처 S40 + 변경이력.
일회성 스크립트. 실행 후 python scripts/build.py --all."""
import openpyxl, shutil, os
from copy import copy

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
X = os.path.join(ROOT, 'data', '한전_전기요금_2026_HEMS정리.xlsx')
TODAY = '2026-12-01'
VER = 'v15'
shutil.copy(X, os.path.join(ROOT, 'archive', f'{TODAY}_v14.xlsx'))
wb = openpyxl.load_workbook(X)
ws = wb['DR_수요반응']
log = []  # (cell, before, after, why, src)


def setv(addr, val, why, src='S40'):
    c = ws[addr]
    if isinstance(c.value, str) and c.value.startswith('='):
        raise SystemExit(f'수식 셀 수정 금지: {addr}')
    if c.value == val:
        return
    log.append((f'DR_수요반응!{addr}', c.value, val, why, src)); c.value = val


def repl(addr, old, new, why, src='S40'):
    v = ws[addr].value
    if old not in v:
        raise SystemExit(f'{addr}: 바꿀 문구 없음 — {old}')
    setv(addr, v.replace(old, new), why, src)


# 머리말 근거
repl('A2', '「2026년 6월 수요자원거래시장 현황 및 운영정보」(2026.9.9 게시, 참여현황 2026.8월 기준, S39; 이전 2025.12월분 S33)',
     '「2026년 9월 수요자원거래시장 현황 및 운영정보」(2026.11.23 게시, 참여현황 2026.11월 기준, S40; 이전 6월분 S39·2025.12월분 S33)', '근거 보고서 갱신')

# A절
setv('F5', '2026.11 참여 규모', '기준월 갱신')
setv('F6', '국민DR 103,089고객 · 육지 플러스DR 42,485고객 · 제주 플러스DR 1,300고객 (2026.11)', '참여현황 갱신')
setv('G6', 'S35 제12.1.3조 · S40 p.5', '근거 갱신')
setv('F7', '28개 사업자 · 81자원 · 4,034고객 · 4,218MW / 휴일DR 8자원 · 116고객 · 962MW (2026.11)', '참여현황 갱신')
setv('G7', 'S35 제12.2.2조 · S40 p.3', '근거 갱신')

# B절
setv('B23', '2026년 RBP 1~6월 육지 65,760원/kW(1월 65,871)·제주 74,771원/kW → 7월~ 수도권 66,395 / 비수도권 64,251 / 제주 74,822원/kW (육지를 수도권·비수도권으로 나눠 공표). 실적 평균 2025 ≈ 1,625원/kWh, 2026 1~9월 ≈ 1,585원/kWh (18.16억 ÷ 1,145,375kWh)', '2026.7~ RBP 지역 분리·실적 갱신')
setv('C23', '육지 50원/kWh. 단, 2026.4.16~ 봄·가을철 공휴일·토요일 및 설·추석 연휴는 별표26 산식 단가 — 4~5월 61.35, 9월 61.38원/kWh (규칙 26-긴급4차). 제주 2026.1~3월 96.2 → 4월 96 → 5월 97 → 6~8월 75.66 → 9월 76.49원', '7~9월 단가 반영')
setv('D23', '고정기본정산금 2026.7~ 수도권·비수도권 분리: 9월 수도권 2,357 / 비수도권 2,227원/kW-월 (2026.1~9: 744~3,319). ※ 9월 수도권은 보고서 요약표 2,657 vs 월별표·붙임 2,357 불일치', '7~9월 단가 반영')
setv('F23', '2,899원/kW-월 (2026.9; 2026.1~9: 907~3,862)', '7~9월 단가 반영')
setv('G23', '224~972원/kW-월 (2026.2~5), 9월 750', '9월 단가 반영')
setv('H23', '39,009원/kW-10m (2026.7~; 1~6월 39,519)', '7월 단가 반영')
setv('A24', '2026.11 참여 현황', '기준월 갱신')
setv('B24', '12개 사업자 · 221자원 · 103,089고객 (2026.2 89,973 → 8월 100,789 → 11월 103,089)', '참여현황')
setv('C24', '육지 10사업자·175자원·42,485고객·2,110MW / 제주 7사업자·25자원·1,300고객', '참여현황')
setv('D24', '수도권 609MW·556고객, 비수도권 3,167MW·1,266고객', '참여현황')
setv('E24', '수도권 188MW·829고객, 비수도권 237MW·1,315고객', '참여현황')
setv('F24', '18MW·68고객', '참여현황')
setv('G24', '표준 수도권 142MW·13고객, 비수도권 820MW·103고객 (휴일 합계 962MW·116고객)', '참여현황')
setv('A25', '실적 (2025 / 2026 1~9월)', '기간 갱신')
setv('B25', '2025: 45시간 · 798,187kWh · 12.97억원 / 2026 1~9월: 52시간 · 1,145,375kWh · 18.16억원 (7~9월 14시간 · 462,750kWh · 7.57억). 누적 2020~26.9: 358시간, 약 2,124MWh, 34.2억', '2026.7~9 실적')
setv('C25', '육지 2025: 16일 63시간 30,725MWh 13.1억 → 2026: 3~6월 26일 104시간 47,561MWh 21.6억 + 9월 5일 16시간 8,180MWh 4.3억 (7·8월 발령 없음) = 31일 120시간 55,741MWh 26.0억. 제주: 2024.1~2026.9 실적 없음(붙임 통계 0, 마지막 실적 2023.10)', '2026.9 실적·제주 실적 확인')
repl('A28', '(2025 1,625 / 2026 상반기 1,552원/kWh)', '(2025 1,625 / 2026 1~9월 1,585원/kWh)', '주석 갱신')

# C절
setv('B41', '2025년: 1,297,300천원 ÷ 798,187kWh ≈ 1,625원/kWh. 2026년 1~9월: 1,815,932천원 ÷ 1,145,375kWh ≈ 1,585원/kWh (1~6월 ≈ 1,552 / 7~9월 756,832천원 ÷ 462,750kWh ≈ 1,635). 2026.9.28 18시 발령: 33,118kWh → 51,651천원(1,560원/kWh)', '2026.7~9 실적 역산')
setv('C41', 'S33 p.18~19 · S40 p.17~18 (역산)', '근거 갱신')
setv('B43', '2025: 45시간, 798,187kWh, 12.97억원. 2026 1~9월: 52시간, 1,145,375kWh, 18.16억원. 참여고객 2025.12 85,011 → 2026.8 100,789 → 2026.11 103,089 (12개 사업자, 221자원)', '2026.7~9 실적·참여')
setv('C43', 'S40 p.5·6·17·18', '근거 갱신')

# D절
setv('B52', '육지 50원/kWh (2025 연중, 2026 평일). 2026.4.16부터 봄·가을철 공휴일·토요일 및 설·추석 연휴는 별표26 산식 단가 — 4~5월 61.35, 9월 61.38원/kWh (규칙 26-긴급4차). 제주 2025 95~97 → 2026.1~5월 96~97 → 6~8월 75.66 → 9월 76.49원/kWh. 증대량 × 단가', '7~9월 단가 반영')
setv('C52', 'S40 p.10', '근거 갱신')
setv('A53', '실적 (2025 → 2026 1~9월)', '기간 갱신')
setv('B53', '육지 2025: 3~6월 16일 63시간 30,725MWh 13.1억. 2026: 3월 4일13h 7,085MWh, 4월 7일33h 19,409MWh, 5월 10일42h 15,481MWh, 6월 5일16h 5,586MWh, 7·8월 없음, 9월 5일16h 8,180MWh (9/20·24~27, 추석 연휴·주말 11~14시대) = 31일 120시간 55,741MWh 26.0억 — 봄·가을 주말·연휴 낮 집중. 제주 2024.1~2026.9 실적 없음. 참여고객 육지 42,485 / 제주 1,300 (2026.11), 육지 증대가능용량 2,110MW', '2026.9 실적')
setv('C53', 'S40 p.5·17·19, 붙임 통계', '근거 갱신')

# F절
setv('B67', '수도권/비수도권 자원. RBP 2026.1~6 65,760 → 7월~ 수도권 66,395 / 비수도권 64,251원/kW (2025 67,277 단일)', 'RBP 지역 분리')
setv('C67', '제주권 자원. RBP 2026.7~ 74,822원/kW (1~6월 74,771) — 육지보다 13~16% 높음', '7월 단가')
setv('D67', 'S40 p.10', '근거 갱신')
setv('B68', '2024.3.28 신설. 증대필요량 = 태양광이용률·수요구간 기준(KPX 매월 공지). 평일 50원/kWh, 봄·가을 휴일·명절 61.35~61.38원/kWh(2026.4.16~). 42,485고객. 2026 1~9월 120시간 발령', '2026.9 반영')
setv('C68', '2021.1 신설, 2022.5 시장 분리. 출력제어량 기준 낙찰, 실시간(당일) 시장 병행. 2026.1~5월 96~97 → 6~8월 75.66 → 9월 76.49원/kWh. 1,300고객. 2024~2026.9 실적 없음', '2026.9 반영')
setv('D68', 'S35 제12.7.3.6~3.8조, S40', '근거 갱신')
repl('B70', '(104시간)', '(1~9월 120시간)', '2026.9 반영')
repl('B70', '휴일 단가 61.35원', '휴일 단가 61.35~61.38원', '2026.9 반영')

# G절
setv('B75', '가정이 1시간에 1kWh 줄이면 KPX 정산 ≈ 1,550~1,650원(2025 1,625 / 2026 1~9월 1,585). 2026은 9월까지 52시간 발령 — 전부 참여·매회 1kWh 감축 시 KPX 정산 ≈ 8만원, 사업자 배분 후 가정 수령은 그 일부', '2026.9 반영')
setv('B76', 'EV 30kWh 충전을 잉여 시간으로 옮기면 육지 평일 50원 × 30 = 1,500원/회, 봄·가을 휴일 61.38 × 30 = 1,841원/회, 제주 76~97원 × 30 = 2,280~2,910원/회 (KPX 정산 기준). 2026 1~9월 육지 발령 120시간이므로 연 수만 원 규모. 요금 측면 이득이 DR 정산보다 큼', '2026.9 반영')
setv('B78', '사업자별 고객 배분율·보상 방식, 61.35/61.38원 적용 산식(별표26) 원문, 2026.9 수도권 고정기본정산금 표기 불일치(요약표 2,657 vs 월별표 2,357). RBP·MRT·플러스DR 단가는 KPX 월간 현황 보고서로 매월 갱신', '미확인 목록 갱신')
setv('C78', 'S33·S35·S40', '근거 갱신')

# H절 현황판 키값
KV = {
    '기준월': ('2026.11', None, 'S40 p.5', None),
    '국민DR_참여고객': (103089, None, 'S40 p.5', None),
    '국민DR_사업자': (12, None, 'S40 p.5', None),
    '국민DR_자원': (221, None, 'S40 p.5', None),
    '국민DR_RBP_육지': (66395, '원/kW (2026.7~ 수도권; 1~6월 육지 단일 65,760)', 'S40 p.10', None),
    '국민DR_RBP_제주': (74822, '원/kW (2026.7~; 1~6월 74,771)', 'S40 p.10', None),
    '국민DR_실적평균단가': (1585, '원/kWh (2026 1~9월 역산)', 'S40 p.18', None),
    '국민DR_실적문구': ('2026 1~9월 52시간 · 1,145MWh (2025 45시간 · 798MWh)', None, 'S40 p.18', None),
    '플러스DR_단가_육지_평일': (50, None, 'S40 p.10', None),
    '플러스DR_단가_육지_휴일': (61.38, '원/kWh (2026.9 가을 휴일·추석; 4~5월 봄 61.35)', 'S40 p.10', None),
    '플러스DR_단가_제주': (76.49, '원/kWh (2026.9; 6~8월 75.66, 1~5월 96~97)', 'S40 p.10', None),
    '플러스DR_고객_육지': (42485, None, 'S40 p.5', None),
    '플러스DR_고객_제주': (1300, None, 'S40 p.5', None),
    '플러스DR_용량_육지': (2110, None, 'S40 p.5', None),
    '플러스DR_실적문구_육지': ('2026 1~9월 31일 120시간 55,741MWh (2025 63시간)', None, 'S40 p.17·19', None),
    '플러스DR_실적문구_제주': ('2024~2026.9 실적 없음 (마지막 2023.10)', None, 'S40 붙임 통계', '확정'),
    '사업장DR_요약': ('28사업자 · 81자원 · 4,034고객 · 4,218MW / 휴일DR 962MW·116고객', None, 'S40 p.3', None),
}
rows = {}
on = False
for r in range(1, ws.max_row + 1):
    a = ws.cell(r, 1).value
    if a and str(a).startswith('H. 현황판 키값'):
        on = True; continue
    if on and a and a != '키':
        rows[str(a)] = r
missing = set(KV) - set(rows)
if missing:
    raise SystemExit(f'H절 키 없음: {missing}')
for k, (val, unit, src, state) in KV.items():
    r = rows[k]
    setv(f'B{r}', val, f'현황판 키 {k}')
    if unit: setv(f'C{r}', unit, f'현황판 키 {k} 설명')
    setv(f'D{r}', src, '근거 갱신')
    if state:
        setv(f'E{r}', state, '상태 갱신')
        if state == '확정':
            ws[f'B{r}'].fill = copy(ws[f'B{rows["플러스DR_고객_제주"]}'].fill)

# 새 키: 국민DR_RBP_비수도권 — H절 맨 끝(시트 마지막 행 다음)에 추가 (중간 삽입 아님)
last = max(rows.values())
if '국민DR_RBP_비수도권' not in rows:
    nr = last + 1
    assert all(ws.cell(nr, i).value in (None, '') for i in range(1, 6)), '추가할 행이 비어 있지 않음'
    vals = ['국민DR_RBP_비수도권', 64251, '원/kW (2026.7~; 1~6월 육지 단일 65,760)', 'S40 p.10', '확정']
    for i, v in enumerate(vals, 1):
        s = ws.cell(last, i); d = ws.cell(nr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    ws.row_dimensions[nr].height = ws.row_dimensions[last].height
    log.append((f'DR_수요반응!A{nr}:E{nr}', '—', '국민DR_RBP_비수도권 64251 (키 추가)', '2026.7~ 육지 RBP 수도권·비수도권 분리 공표', 'S40'))

# 출처 S40
O = wb['출처']
if not any(O.cell(r, 1).value == 'S40' for r in range(1, O.max_row + 1)):
    src_row = max(r for r in range(1, O.max_row + 1) if O.cell(r, 1).value == 'S39')
    rr = O.max_row + 1
    vals = ['S40', '2026년 9월 수요자원거래시장 현황 및 운영정보 (2026.11.23 게시; 참여현황 2026.11월, 단가 2026.1~9월, 실적 2026.9월·누적, 붙임 상세 통계 xlsx)', '전력거래소', '2026-11-23', 'A',
            'https://kpx.or.kr/board.es?mid=a10102000000&bid=0088&act=view&list_no=78570 (evidence/KPX_2026-09_수요자원시장현황.pdf)']
    for i, v in enumerate(vals, 1):
        s = O.cell(src_row, i); d = O.cell(rr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    O.row_dimensions[rr].height = O.row_dimensions[src_row].height

# 변경이력
H = wb['변경이력']
before_ver = H['C1'].value
tpl = H.max_row
hr = tpl + 1
for cell, before, after, why, src in log:
    row = [VER, TODAY, cell, (str(before)[:120] if before not in (None, '') else '—'), str(after)[:160], why, src, 'Claude', '']
    for i, v in enumerate(row, 1):
        s = H.cell(tpl, i); d = H.cell(hr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    H.row_dimensions[hr].height = H.row_dimensions[tpl].height
    hr += 1
H['C1'] = VER; H['E1'] = TODAY
S = wb['의사결정요약']
a2 = S['A2'].value
import re
S['A2'] = re.sub(r'기준일 \d{4}-\d{2}-\d{2}', f'기준일 {TODAY}', a2, count=1)
wb.calculation.fullCalcOnLoad = True
wb.save(X)
print(f'{before_ver} -> {VER} saved; changes: {len(log)}')
