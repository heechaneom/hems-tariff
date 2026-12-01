# -*- coding: utf-8 -*-
"""엑셀을 열 때 '내용에 문제가 있습니다… 복구하시겠습니까?'가 뜨지 않게 xlsx 내부를 정리한다.
openpyxl로 저장한 뒤 매번 실행 (build.py --all 이 자동 호출).

고치는 것
1. 하이퍼링크 주소: 웹 주소(http/https)가 아닌 것(예: '프로젝트 문서: …pdf')은 링크만 없애고 글자는 남긴다.
   웹 주소 안의 한글·공백은 %인코딩한다 (Excel은 인코딩 안 된 주소를 손상으로 본다).
2. 행(<row>)에 붙은 스타일 번호(s)가 customFormat 없이 있으면 지운다 (규격상 쓰이지 않는 값, 쓸데없는 경고 원인).
실행: python scripts/xlsx_fix.py [파일]   (기본: data/한전_전기요금_2026_HEMS정리.xlsx)
"""
import os, re, sys, shutil, tempfile, zipfile
from urllib.parse import quote
from xml.sax.saxutils import escape, unescape

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT = os.path.join(ROOT, 'data', '한전_전기요금_2026_HEMS정리.xlsx')
SAFE = ":/?#[]@!$&'()*+,;=%-._~"


def fix_rels(xml: str):
    """반환: (새 rels xml, 지울 rId 집합, 고친 개수)"""
    drop, n = set(), 0

    def one(m):
        nonlocal n
        tag = m.group(0)
        if 'relationships/hyperlink' not in tag or 'TargetMode="External"' not in tag:
            return tag
        rid = re.search(r'\sId="([^"]+)"', tag).group(1)
        tm = re.search(r'\sTarget="([^"]*)"', tag)
        target = unescape(tm.group(1), {'&quot;': '"'})
        if not re.match(r'(?i)(https?|mailto|ftp)://|mailto:', target):
            drop.add(rid); n += 1
            return ''
        fixed = quote(target, safe=SAFE)
        if fixed != target:
            n += 1
            return tag[:tm.start(1)] + escape(fixed, {'"': '&quot;'}) + tag[tm.end(1):]
        return tag
    xml = re.sub(r'<Relationship\b[^>]*/>', one, xml)
    return xml, drop, n


def fix_sheet(xml: str, drop: set):
    n = 0
    for rid in drop:
        xml, k = re.subn(r'<hyperlink\b[^>]*\br:id="%s"[^>]*/>' % re.escape(rid), '', xml)
        n += k
    xml = re.sub(r'<hyperlinks>\s*</hyperlinks>|<hyperlinks/>', '', xml)

    # 빈 글자 셀(<c t="inlineStr"/>): Excel은 <is> 없는 inlineStr을 손상으로 본다 → 빈 셀로
    xml, k = re.subn(r'(<c\b[^>]*?)\s+t="inlineStr"(\s*/>|>\s*</c>)', lambda m: m.group(1) + ('/>' if '/' in m.group(2) else '></c>'), xml)
    n += k

    # "="로 시작하는 글자가 수식으로 저장된 셀(따옴표 밖에 한글이 있는 수식) → 글자 셀로 (Excel '수식 제거' 복구 원인)
    def textish(m):
        nonlocal n
        attrs, f = m.group(1), m.group(2)
        body = re.sub(r"'[^']*'|&quot;.*?&quot;|\"[^\"]*\"", '', unescape(f, {'&quot;': '"'}))
        if not re.search(r'[^\x00-\x7f]', body):
            return m.group(0)
        n += 1
        attrs = re.sub(r'\st="[^"]*"', '', attrs)
        return f'<c{attrs} t="inlineStr"><is><t xml:space="preserve">={f}</t></is></c>'
    xml = re.sub(r'<c\b([^>]*)><f>([^<]*)</f>(?:<v>[^<]*</v>|<v/>)?</c>', textish, xml)

    def row(m):
        nonlocal n
        t = m.group(0)
        if ' s="' in t and 'customFormat=' not in t:
            n += 1
            return re.sub(r'\ss="\d+"', '', t)
        return t
    xml = re.sub(r'<row\b[^>]*>', row, xml)
    return xml, n


def fix(path: str) -> int:
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    data = {i.filename: b for i, b in items}
    total = 0
    for name in list(data):
        m = re.fullmatch(r'xl/worksheets/_rels/(sheet\d+\.xml)\.rels', name)
        if not m:
            continue
        rels, drop, n = fix_rels(data[name].decode('utf-8'))
        total += n
        data[name] = rels.encode('utf-8')
        sheet = 'xl/worksheets/' + m.group(1)
        if drop and sheet in data:
            s, k = fix_sheet(data[sheet].decode('utf-8'), drop)
            data[sheet] = s.encode('utf-8')
    for name in list(data):
        if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name):
            s, k = fix_sheet(data[name].decode('utf-8'), set())
            if k:
                total += k
                data[name] = s.encode('utf-8')
    if total:
        fd, tmp = tempfile.mkstemp(suffix='.xlsx'); os.close(fd)
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
            for i, _ in items:
                z.writestr(i, data[i.filename])
        shutil.move(tmp, path)
    return total


if __name__ == '__main__':
    p = sys.argv[1] if len(sys.argv) > 1 else DEFAULT
    print(f'xlsx_fix: {fix(p)}건 정리 -> {os.path.basename(p)}')
