# -*- coding: utf-8 -*-
"""1차 원문 사이트를 받아 snapshots/YYYY-MM-DD/ 에 텍스트로 저장한다.
GitHub Actions(인터넷 제한 없음)가 매주 월요일 새벽(KST)에 실행 → Claude 루틴은 이 스냅샷을 읽는다.
전력거래소 수요자원거래시장 현황 최신 보고서(PDF·붙임 xlsx)도 받아 evidence/와 kpx_dr_report.txt로 남긴다.
실행: python scripts/collect.py   (requests, openpyxl 필요)
"""
import datetime as dt, html, json, os, re, sys, time
import requests

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KST = dt.timezone(dt.timedelta(hours=9))
TODAY = dt.datetime.now(KST).strftime('%Y-%m-%d')
OUT = os.path.join(ROOT, 'snapshots', TODAY)
os.makedirs(OUT, exist_ok=True)
UA = {'User-Agent': 'Mozilla/5.0 (hems-tariff collector; +https://github.com/heechaneom/hems-tariff)'}

# (파일명, 설명, URL, 종류)  종류: html → 태그 제거 텍스트, rss → 그대로
SOURCES = [
    ('kepco_notice', '한전 공지사항 목록 (연료비조정단가·약관개정·캐시백 공지)', 'https://www.kepco.co.kr/home/media/newsroom/notice/boardList.do?boardMngNo=14', 'html'),
    ('kepco_rule_revision', '한전 약관 개정 사전예고 게시판', 'https://www.kepco.co.kr/home/disclosure/regulations/revision/revision/boardList.do?boardMngNo=69', 'html'),
    ('kepco_internalrule', '한전 기본공급약관·시행세칙 게시판', 'https://www.kepco.co.kr/home/disclosure/regulations/internalrule/boardList.do', 'html'),
    ('koreakr_search_electric', '정책브리핑 검색: 전기요금', 'https://www.korea.kr/news/policyNewsList.do?srchWord=%EC%A0%84%EA%B8%B0%EC%9A%94%EA%B8%88', 'html'),
    ('koreakr_search_dr', '정책브리핑 검색: 수요반응', 'https://www.korea.kr/news/policyNewsList.do?srchWord=%EC%88%98%EC%9A%94%EB%B0%98%EC%9D%91', 'html'),
    ('koreakr_search_cashback', '정책브리핑 검색: 에너지캐시백', 'https://www.korea.kr/news/policyNewsList.do?srchWord=%EC%97%90%EB%84%88%EC%A7%80%EC%BA%90%EC%8B%9C%EB%B0%B1', 'html'),
    ('kpx_predisclosure', '전력거래소 사전정보공표 (수요자원거래시장 현황)', 'https://kpx.or.kr/board.es?mid=a10102000000&bid=0088', 'html'),
    ('kpx_notice', '전력거래소 공지사항', 'https://www.kpx.or.kr/board.es?mid=a10101000000&bid=0026', 'html'),
    ('kpx_rule', '전력거래소 전력시장운영규칙 게시판', 'https://www.kpx.or.kr/board.es?mid=a10403010000&bid=0032', 'html'),
]


def to_text(raw: bytes, resp) -> str:
    enc = resp.encoding or 'utf-8'
    for e in (enc, 'utf-8', 'euc-kr', 'cp949'):
        try:
            t = raw.decode(e)
            if '�' not in t[:5000]:
                break
        except Exception:
            continue
    t = re.sub(r'<script.*?</script>|<style.*?</style>|<!--.*?-->', ' ', t, flags=re.S | re.I)
    t = re.sub(r'<br\s*/?>|</p>|</li>|</tr>|</h\d>|</div>', '\n', t, flags=re.I)
    t = re.sub(r'<[^>]+>', ' ', t)
    t = html.unescape(t).replace('\xa0', ' ')
    t = re.sub(r'[ \t\r]+', ' ', t)
    t = re.sub(r'\n\s*\n+', '\n', t)
    return trim_to_board(t.strip())


DATE_RE = re.compile(r'20\d\d[./-]\s?\d{1,2}[./-]\s?\d{1,2}')


def trim_to_board(t: str) -> str:
    """사이트 메뉴·푸터를 버리고 게시글 목록(날짜가 있는 구간)만 남긴다. 루틴이 읽는 토큰을 절반 이하로."""
    lines = [l for l in t.split('\n') if len(l.strip()) > 1]
    idx = [i for i, l in enumerate(lines) if DATE_RE.search(l)]
    if len(idx) < 2:
        return '\n'.join(lines[:400])
    lo, hi = max(0, idx[0] - 6), min(len(lines), idx[-1] + 4)
    return '\n'.join(lines[lo:hi][:400])


KPX_BASE = 'https://kpx.or.kr/'
KPX_DR_LIST = KPX_BASE + 'board.es?mid=a10102000000&bid=0088'
EVIDENCE = os.path.join(ROOT, 'evidence')


def xlsx_dump(path: str) -> list:
    """붙임 상세 통계 xlsx → '셀 | 셀' 줄 목록 (빈 셀 제외)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        out.append(f'### {ws.title}')
        for row in ws.iter_rows(values_only=True):
            vals = []
            for v in row:
                if v in (None, ''):
                    continue
                if isinstance(v, float):
                    v = round(v, 2)
                    v = int(v) if v == int(v) else v
                vals.append(str(v).strip())
            if vals:
                out.append(' | '.join(vals))
    wb.close()
    return out


def latest_blocks(lines: list) -> list:
    """각 'ㅇ 표'에서 마지막 연도 블록('연 |'으로 시작)만 남긴다 → 최신 월별 수치만 수십 줄."""
    out, head, block = [], None, []

    def flush():
        if head:
            out.append(head); out.extend(block)
    for l in lines:
        if l.startswith('###') or l.lstrip().startswith('ㅇ'):
            flush(); block = []
            head = l
            if l.startswith('###'):
                out.append(l); head = None
        elif l.startswith('연 |'):
            block = [l]
        elif head:
            block.append(l)
    flush()
    return out


def collect_kpx_dr(index: dict):
    """전력거래소 '수요자원거래시장 현황' 최신 게시물의 PDF·붙임 xlsx를 받는다.
    - PDF·전체 통계 텍스트: evidence/KPX_YYYY-MM_수요자원시장현황.{pdf,txt} (보고서가 바뀔 때만 새로 생김)
    - 최신 월별 수치 요약: snapshots/오늘/kpx_dr_report.txt (루틴이 diff·grep으로 읽음)"""
    rec = {'name': 'kpx_dr_report', 'desc': '전력거래소 수요자원거래시장 현황 최신 보고서 (붙임 통계 최신 연도 블록)', 'url': KPX_DR_LIST, 'kind': 'xlsx'}
    try:
        r = requests.get(KPX_DR_LIST, headers=UA, timeout=30)
        page = r.content.decode('utf-8', errors='replace')
        posts = []
        for m in re.finditer(r'list_no=(\d+)[^>]*>(.*?)</a>', page, re.S):
            title = html.unescape(re.sub(r'<[^>]+>|\s+', ' ', m.group(2))).strip()
            if '수요자원거래시장' in title and '현황' in title:
                posts.append((int(m.group(1)), title))
        if not posts:
            raise RuntimeError('목록에서 수요자원거래시장 현황 게시물을 찾지 못함')
        list_no, title = max(posts)
        ym = re.search(r'(20\d\d)\s*년\s*(\d{1,2})\s*월', title)
        tag = f'{ym.group(1)}-{int(ym.group(2)):02d}' if ym else str(list_no)
        view = f'{KPX_BASE}board.es?mid=a10102000000&bid=0088&act=view&list_no={list_no}'
        rec.update(url=view, title=title, list_no=list_no)
        vpage = requests.get(view, headers=UA, timeout=30).content.decode('utf-8', errors='replace')
        seqs = sorted(set(int(s) for s in re.findall(rf'boardDownload\.es\?bid=0088&(?:amp;)?list_no={list_no}&(?:amp;)?seq=(\d+)', vpage)))
        os.makedirs(EVIDENCE, exist_ok=True)
        pdf = os.path.join(EVIDENCE, f'KPX_{tag}_수요자원시장현황.pdf')
        full = os.path.join(EVIDENCE, f'KPX_{tag}_수요자원시장현황.txt')
        summary = None
        for s in seqs:
            f = requests.get(f'{KPX_BASE}boardDownload.es?bid=0088&list_no={list_no}&seq={s}', headers=UA, timeout=60)
            b = f.content
            if b[:4] == b'%PDF' and not os.path.exists(pdf):
                open(pdf, 'wb').write(b)
            elif b[:2] == b'PK':
                import tempfile
                with tempfile.TemporaryDirectory() as td:
                    tmp = os.path.join(td, 'kpx_dr.xlsx')
                    open(tmp, 'wb').write(b)
                    lines = xlsx_dump(tmp)
                if not os.path.exists(full):
                    open(full, 'w', encoding='utf-8').write(f'# {title}\n# {view}\n\n' + '\n'.join(lines))
                summary = latest_blocks(lines)
            time.sleep(1)
        if summary is None:
            raise RuntimeError(f'붙임 xlsx 없음 (seq={seqs})')
        head = (f'# {rec["desc"]}\n# {view}\n# {index["collected_at"]} 게시물: {title} (list_no={list_no})\n'
                f'# PDF: evidence/{os.path.basename(pdf)}  전체 통계: evidence/{os.path.basename(full)}\n\n')
        open(os.path.join(OUT, 'kpx_dr_report.txt'), 'w', encoding='utf-8').write(head + '\n'.join(summary))
        rec['status'] = 200; rec['bytes'] = sum(len(l) for l in summary)
        print(f'ok   kpx_dr_report {title} ({len(summary)} lines)')
    except Exception as e:
        rec['status'] = 'error'; rec['error'] = str(e)[:200]
        print(f'FAIL kpx_dr_report {e}')
    index['items'].append(rec)


KEEP_SNAPSHOTS = 5  # 최근 5주(약 한 달)치만 남김. 루틴은 직전·오늘 2개만 비교하고, 지운 것도 git 이력에는 남아 있다.


def prune_snapshots(keep: int = KEEP_SNAPSHOTS):
    base = os.path.join(ROOT, 'snapshots')
    days = sorted(d for d in os.listdir(base) if re.fullmatch(r'\d{4}-\d{2}-\d{2}', d))
    import shutil
    for d in days[:-keep]:
        shutil.rmtree(os.path.join(base, d))
        print(f'prune snapshots/{d}')


def main():
    index = {'date': TODAY, 'collected_at': dt.datetime.now(KST).strftime('%Y-%m-%d %H:%M KST'), 'items': []}
    for name, desc, url, kind in SOURCES:
        rec = {'name': name, 'desc': desc, 'url': url, 'kind': kind}
        try:
            r = requests.get(url, headers=UA, timeout=30)
            rec['status'] = r.status_code
            body = r.content
            text = body.decode(r.encoding or 'utf-8', errors='replace') if kind == 'rss' else to_text(body, r)
            text = text[:300_000]
            path = os.path.join(OUT, f'{name}.txt')
            open(path, 'w', encoding='utf-8').write(f'# {desc}\n# {url}\n# {index["collected_at"]} status={r.status_code}\n\n{text}')
            rec['bytes'] = len(text)
            m = re.search(r'<title>(.*?)</title>', body.decode(r.encoding or 'utf-8', errors='replace'), re.S | re.I)
            rec['title'] = html.unescape(m.group(1)).strip()[:120] if m else ''
            print(f'ok   {name} {r.status_code} {len(text)}B')
        except Exception as e:  # 한 소스 실패가 전체를 죽이지 않게
            rec['status'] = 'error'; rec['error'] = str(e)[:200]
            print(f'FAIL {name} {e}')
        index['items'].append(rec)
        time.sleep(1)
    collect_kpx_dr(index)
    json.dump(index, open(os.path.join(OUT, 'index.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    ok = sum(1 for i in index['items'] if i.get('status') == 200)
    print(f'collected {ok}/{len(index["items"])} -> {OUT}')
    prune_snapshots()
    return 0


if __name__ == '__main__':
    sys.exit(main())
