# -*- coding: utf-8 -*-
"""v16: KPX 「2026년 10월 수요자원거래시장 현황 및 운영정보」(2026.12.24 게시) 반영.
13차(2026.12월) 등록 갱신으로 참여현황 집계방식 변경(EV충전자원이 중소형·제주DR 참여고객에 포함)
— 국민DR·플러스DR 참여고객 수가 등록 갱신으로 큰 폭 변동(증가/감소)했음에 주의.
단가(가격지표)는 2026.10월 기준, 실적은 2026.10월·누적 반영.
추가: 연료비조정단가 2027년 1분기 +5원 유지(한전 공지 2026.12.18) 반영,
산업용 지역별 차등요금 시행일 2027.4.1 확정(언론 보도, 할인폭 수치는 확인필요로 유지).
DR_수요반응 시트 값 갱신 + 요금구성_공통·의사결정요약 문구 갱신 + 출처 S41·S42·S43 추가 + 변경이력.
일회성 스크립트. 실행 후 python scripts/build.py --all."""
import openpyxl, shutil, os
from copy import copy

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
X = os.path.join(ROOT, 'data', '한전_전기요금_2026_HEMS정리.xlsx')
TODAY = '2026-12-28'
VER = 'v16'
shutil.copy(X, os.path.join(ROOT, 'archive', f'{TODAY}_v15.xlsx'))
wb = openpyxl.load_workbook(X)
ws = wb['DR_수요반응']
log = []  # (cell, before, after, why, src)


def setv(addr, val, why='갱신', src='S41'):
    c = ws[addr]
    if isinstance(c.value, str) and c.value.startswith('='):
        raise SystemExit(f'수식 셀 수정 금지: {addr}')
    if c.value == val:
        return
    log.append((f'DR_수요반응!{addr}', c.value, val, why, src)); c.value = val


def repl(addr, old, new, why='갱신', src='S41'):
    v = ws[addr].value
    if old not in v:
        raise SystemExit(f'{addr}: 바꿀 문구 없음 — {old}')
    setv(addr, v.replace(old, new), why, src)


# 머리말 근거
repl('A2', '「2026년 9월 수요자원거래시장 현황 및 운영정보」(2026.11.23 게시, 참여현황 2026.11월 기준, S40; 이전 6월분 S39·2025.12월분 S33)',
     '「2026년 10월 수요자원거래시장 현황 및 운영정보」(2026.12.24 게시, 참여현황 2026.12월=13차 기준, S41; 이전 9월분 S40·6월분 S39·2025.12월분 S33). '
     '13차부터 EV충전자원이 중소형·제주DR 참여고객에 포함되어 집계방식이 바뀌었으므로 국민DR·플러스DR·중소형DR 참여고객 수를 이전 차수와 직접 비교하지 말 것', '근거 보고서 갱신(13차 집계방식 변경 주의)')

# A절
setv('F5', '2026.12 참여 규모', '기준월 갱신')
setv('F6', '국민DR 44,265고객 · 육지 플러스DR 33,955고객 · 제주 플러스DR 957고객 (2026.12, 13차 등록 갱신 — 11월 대비 국민DR -58,824명 등 등록 차수 갱신에 따른 변동, 실제 이탈과 다름)', '참여현황 갱신(13차)')
setv('G6', 'S35 제12.1.3조 · S41 p.5', '근거 갱신')
setv('F7', '24개 사업자 · 61자원(EV충전자원 포함) · 30,283고객 · 3,985MW / 휴일DR 8자원 · 10,315고객 · 1,000MW (2026.12, 13차. 참여고객 급증은 EV충전자원 포함 집계방식 변경 때문)', '참여현황 갱신(13차)')
setv('G7', 'S35 제12.2.2조 · S41 p.2·3', '근거 갱신')

# B절
setv('B23', '2026년 RBP 1~6월 육지 65,760원/kW(1월 65,871)·제주 74,771원/kW → 7월~ 수도권 66,395 / 비수도권 64,251 / 제주 74,822원/kW (10월까지 동일). 실적 평균 2025 ≈ 1,625원/kWh, 2026 1~10월 ≈ 1,585원/kWh (18.78억 ÷ 1,185,319kWh)')
setv('C23', '육지 50원/kWh. 단, 2026.4.16~ 봄·가을철 공휴일·토요일 및 설·추석 연휴는 별표26 산식 단가 — 4~5월 61.35, 9~10월 61.38원/kWh (규칙 26-긴급4차). 제주 2026.1~3월 96.2 → 4월 96 → 5월 97 → 6~8월 75.66 → 9~10월 76.49원')
setv('D23', '고정기본정산금 수도권·비수도권 분리(2026.7~): 10월 수도권 1,208 / 비수도권 1,141원/kW-월 (2026.1~10 범위 744~3,319원, 9월 2,357/2,227에서 하락)')
setv('F23', '1,404원/kW-월 (2026.10; 2026.1~10월 범위 744~3,862)')
setv('G23', '224~972원/kW-월 (2026.2~6), 9월 750, 10월 825')
setv('A24', '2026.12 참여 현황 (13차)')
setv('B24', '9개 사업자 · 103자원 · 44,265고객 (2026.2 89,973 → 8월 100,789 → 11월 103,089 → 12월 44,265 — 13차 등록 갱신, 참여자원·사업자 수 감소. 등록 주기는 2025.12.1~2027.11.30 전체 전력거래기간 중 반기 등록 갱신)')
setv('C24', '육지 8사업자·187자원·33,955고객·2,277MW / 제주 5사업자·18자원·957고객 (2026.12, 13차)')
setv('D24', '수도권 588MW·11자원·518고객, 비수도권 3,197MW·18자원·1,199고객 (2026.12)')
setv('E24', '수도권 96MW·15자원·14,362고객, 비수도권 92MW·15자원·14,172고객 (2026.12 — EV충전자원 포함으로 참여고객 급증, 11월 829·1,315명과 집계기준 다름)')
setv('F24', '12MW·2자원·32고객 (2026.12)')
setv('G24', '표준 수도권 124MW·1자원·14고객, 비수도권 860MW·5자원·104고객 / 중소형 수도권 8MW·5,762고객, 비수도권 7MW·4,435고객 (휴일 합계 1,000MW·8자원·10,315고객, EV충전자원 포함)')
setv('A25', '실적 (2025 / 2026 1~10월)')
setv('B25', '2025: 45시간 · 798,187kWh · 12.97억원 / 2026 1~10월: 53시간 · 1,185,319kWh · 18.78억원 (10월 1회·1시간 · 39,944kWh · 6,232만원). 누적 2020~26.10: 359회, 2,163,279kWh, 34.86억')
setv('C25', '육지 2025: 16일 63시간 30,725MWh 13.1억 → 2026: 3~6월 26일 104시간 47,561MWh 21.6억 + 9월 5일 16시간 8,179MWh 4.3억 + 10월 4일 12시간 5,989MWh 2.7억 (7·8월 발령 없음) = 35일 132시간 61,729MWh 28.7억. 제주: 2024.1~2026.10 실적 없음(붙임 통계 0, 마지막 실적 2023.10)')
setv('D25', '자발적DR 2026 1~6월 낙찰 6,963~17,899MWh/월, 감축 10,735~25,612MWh/월. 7~10월 낙찰 1,014~23,429MWh/월, 감축 1,795~34,555MWh/월(10월: 입찰 103,158MWh·낙찰 1,014MWh·감축 1,795MWh·이행률 176.9%). 미세먼지DR은 규칙 26-정기1차로 폐지')
repl('A28', '(2025 1,625 / 2026 1~9월 1,585원/kWh)', '(2025 1,625 / 2026 1~10월 1,585원/kWh)', '주석 갱신')

# C절
setv('B41', '2025년: 1,297,300천원 ÷ 798,187kWh ≈ 1,625원/kWh. 2026년 1~10월: 1,878,248천원 ÷ 1,185,319kWh ≈ 1,585원/kWh. 2026.10.29 19시 발령: 39,944kWh → 62,317천원(1,560원/kWh)')
setv('C41', 'S33 p.18~19 · S41 p.17 (역산)')
setv('B43', '2025: 45시간, 798,187kWh, 12.97억원. 2026 1~10월: 53시간, 1,185,319kWh, 18.78억원. 참여고객 2025.12 85,011 → 2026.8 100,789 → 2026.11 103,089 → 2026.12 44,265 (13차, 9개 사업자·103자원 — 등록 갱신에 따른 변동)')
setv('C43', 'S41 p.5·6·17')

# D절
repl('B52', '제주 2025 95~97 → 2026.1~5월 96~97 → 6~8월 75.66 → 9월 76.49원/kWh. 증대량 × 단가',
     '제주 2025 95~97 → 2026.1~5월 96~97 → 6~8월 75.66 → 9~10월 76.49원/kWh. 증대량 × 단가')
setv('A53', '실적 (2025 → 2026 1~10월)')
setv('B53', '육지 2025: 3~6월 16일 63시간 30,725MWh 13.1억. 2026: 3월 4일13h 7,085MWh, 4월 7일33h 19,409MWh, 5월 10일42h 15,481MWh, 6월 5일16h 5,586MWh, 7·8월 없음, 9월 5일16h 8,179MWh, 10월 4일12h 5,989MWh(10/4·9·17·31) = 35일 132시간 61,729MWh 28.7억 — 봄·가을 주말·연휴 낮 집중. 제주 2024.1~2026.10 실적 없음. 참여고객 육지 33,955 / 제주 957 (2026.12, 13차), 육지 증대가능용량 2,277MW')
setv('C53', 'S41 p.5·17')

# F절
setv('B68', '2024.3.28 신설. 증대필요량 = 태양광이용률·수요구간 기준(KPX 매월 공지). 평일 50원/kWh, 봄·가을 휴일·명절 61.35~61.38원/kWh(2026.4.16~). 33,955고객(2026.12, 13차 등록). 2026 1~10월 132시간 발령')
setv('C68', '2021.1 신설, 2022.5 시장 분리. 출력제어량 기준 낙찰, 실시간(당일) 시장 병행. 2026.1~5월 96~97 → 6~8월 75.66 → 9~10월 76.49원/kWh. 957고객(2026.12, 13차 등록). 2024~2026.10 실적 없음')
setv('D68', 'S35 제12.7.3.6~3.8조, S41')
repl('B70', '(1~9월 120시간)', '(1~10월 132시간)')

# G절
setv('B75', '가정이 1시간에 1kWh 줄이면 KPX 정산 ≈ 1,550~1,650원(2025 1,625 / 2026 1~10월 1,585). 2026은 10월까지 53시간(53회) 발령 — 전부 참여·매회 1kWh 감축 시 KPX 정산 ≈ 8.4만원, 사업자 배분 후 가정 수령은 그 일부')
repl('B76', '2026 1~9월 육지 발령 120시간이므로', '2026 1~10월 육지 발령 132시간이므로')
setv('B78', '사업자별 고객 배분율·보상 방식, 61.35/61.38원 적용 산식(별표26) 원문. 2026.12(13차)부터 EV충전자원이 중소형·제주DR 참여고객에 포함되어 집계방식이 바뀌어 과거 수치와 직접 비교 불가 — 등록 차수별 추이는 KPX 월간 현황 보고서로 확인. RBP·MRT·플러스DR 단가는 KPX 월간 현황 보고서로 매월 갱신')
setv('C78', 'S33·S35·S41')

# H절 현황판 키값
KV = {
    '기준월': ('2026.12', None, 'S41 p.2', None),
    '국민DR_참여고객': (44265, None, 'S41 p.4', None),
    '국민DR_사업자': (9, None, 'S41 p.4', None),
    '국민DR_자원': (103, None, 'S41 p.4', None),
    '국민DR_RBP_육지': (66395, '원/kW (2026.7~ 수도권; 10월까지 동일; 1~6월 육지 단일 65,760)', 'S41 p.9', None),
    '국민DR_RBP_제주': (74822, '원/kW (2026.7~; 10월까지 동일; 1~6월 74,771)', 'S41 p.9', None),
    '국민DR_실적평균단가': (1585, '원/kWh (2026 1~10월 역산)', 'S41 p.17', None),
    '국민DR_실적문구': ('2026 1~10월 53시간 · 1,185MWh (2025 45시간 · 798MWh)', None, 'S41 p.17', None),
    '플러스DR_단가_육지_평일': (50, None, 'S41 p.9', None),
    '플러스DR_단가_육지_휴일': (61.38, '원/kWh (2026.9~10 가을 휴일·추석; 4~5월 봄 61.35)', 'S41 p.9', None),
    '플러스DR_단가_제주': (76.49, '원/kWh (2026.9~10; 6~8월 75.66, 1~5월 96~97)', 'S41 p.9', None),
    '플러스DR_고객_육지': (33955, '명 (2026.12, 13차 등록)', 'S41 p.4', None),
    '플러스DR_고객_제주': (957, '명 (2026.12, 13차 등록)', 'S41 p.4', None),
    '플러스DR_용량_육지': (2277, 'MW (증대가능용량, 2026.12)', 'S41 p.4', None),
    '플러스DR_실적문구_육지': ('2026 1~10월 35일 132시간 61,729MWh (2025 16일 63시간 30,725MWh)', None, 'S41 p.17', None),
    '플러스DR_실적문구_제주': ('2024~2026.10 실적 없음 (마지막 2023.10)', None, 'S41 붙임 통계', None),
    '사업장DR_요약': ('24사업자 · 61자원(EV충전자원 포함) · 30,283고객 · 3,985MW / 휴일DR 1,000MW·10,315고객', None, 'S41 p.2', None),
    '국민DR_RBP_비수도권': (64251, '원/kW (2026.7~; 10월까지 동일; 1~6월 육지 단일 65,760)', 'S41 p.9', None),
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

# 출처 S41 (DR 보고서)
O = wb['출처']
def add_source(sid, after_id, name, org, date, grade, url):
    if any(O.cell(r, 1).value == sid for r in range(1, O.max_row + 1)):
        return
    src_row = max(r for r in range(1, O.max_row + 1) if O.cell(r, 1).value == after_id)
    rr = O.max_row + 1
    vals = [sid, name, org, date, grade, url]
    for i, v in enumerate(vals, 1):
        s = O.cell(src_row, i); d = O.cell(rr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    O.row_dimensions[rr].height = O.row_dimensions[src_row].height

add_source('S41', 'S40',
    '2026년 10월 수요자원거래시장 현황 및 운영정보 (2026.12.24 게시; 참여현황 2026.12월=13차, 단가 2026.1~10월, 실적 2026.10월·누적, 붙임 상세 통계 xlsx)',
    '전력거래소', '2026-12-24', 'A',
    'https://kpx.or.kr/board.es?mid=a10102000000&bid=0088&act=view&list_no=78754 (evidence/KPX_2026-10_수요자원시장현황.pdf)')
add_source('S42', 'S41',
    "2027년 1분기 연료비조정단가 산정내역 (공지)",
    '한국전력공사', '2026-12-18', 'A',
    'https://www.kepco.co.kr/home/media/newsroom/notice/boardView.do?boardMngNo=14&boardNo=2872')
add_source('S43', 'S42',
    '산업용 지역요금제(지역별 차등요금) 추진계획 국무회의 보고 — 2027.4.1 시행, 11개 지역 구분 (언론 종합 보도; 정부 발표 원문 미확인)',
    '뉴시스 외 보도 종합', '2026-12-22', 'B',
    'https://www.newsis.com/view/NISX20261222_0003918859')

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

# 요금구성_공통 — 연료비조정단가 2027.1분기 유지 (값 불변, 문구만 갱신)
T = wb['요금구성_공통']
old_d6 = T['D6'].value
new_d6 = '2026 3분기~2027 1분기 +5원 유지 (19분기 연속, 상한 적용). 약관상 상하한 ±5원/kWh (분기별 결정)'
if old_d6 != new_d6:
    row = ['v16', TODAY, '요금구성_공통!D6', old_d6, new_d6, '2027년 1분기 연료비조정단가 동결 공지 반영(값 불변, 유지기간 문구 갱신)', 'S42', 'Claude', '']
    for i, v in enumerate(row, 1):
        s = H.cell(tpl, i); d = H.cell(hr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    H.row_dimensions[hr].height = H.row_dimensions[tpl].height
    hr += 1
    T['D6'] = new_d6
old_e6 = T['E6'].value
new_e6 = 'A1 별표8·S07·S42 / 확정'
if old_e6 != new_e6:
    row = ['v16', TODAY, '요금구성_공통!E6', old_e6, new_e6, '근거 출처 갱신', 'S42', 'Claude', '']
    for i, v in enumerate(row, 1):
        s = H.cell(tpl, i); d = H.cell(hr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    H.row_dimensions[hr].height = H.row_dimensions[tpl].height
    hr += 1
    T['E6'] = new_e6

# 의사결정요약 — 연료비조정단가 행(34), 산업용 지역별 차등요금 행(42)
S = wb['의사결정요약']
changes_S = [
    ('C34', 'C34', '2027 1분기'),
    ('F34', 'F34', 'S07·S42'),
    ('C42', 'C42', '2027.4.1 (국무회의 보고 2026.12.22, 언론 종합)'),
    ('E42', 'E42', '주택용 제외. 보도 기준 최대 17.4원/kWh — 공식 고시 전까지 확인필요(기존 표기 18원과 차이)'),
    ('F42', 'F42', 'S16·S43'),
]
for addr, _, new in changes_S:
    old = S[addr].value
    if old == new:
        continue
    row = ['v16', TODAY, f'의사결정요약!{addr}', old, new, '2026.12 주간 점검 반영', 'S42/S43', 'Claude', '']
    for i, v in enumerate(row, 1):
        s = H.cell(tpl, i); d = H.cell(hr, i)
        d.font = copy(s.font); d.fill = copy(s.fill); d.alignment = copy(s.alignment); d.border = copy(s.border); d.value = v
    H.row_dimensions[hr].height = H.row_dimensions[tpl].height
    hr += 1
    S[addr] = new

H['C1'] = VER; H['E1'] = TODAY
a2 = S['A2'].value
import re
S['A2'] = re.sub(r'기준일 \d{4}-\d{2}-\d{2}', f'기준일 {TODAY}', a2, count=1)
wb.calculation.fullCalcOnLoad = True
wb.save(X)
print(f'{before_ver} -> {VER} saved; DR changes: {len(log)}; total changelog rows added: {hr - tpl - 1}')
