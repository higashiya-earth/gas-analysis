"""pptxgenjs が書いた pptx を PowerPoint で開ける形に直す

1. 段落の途中に入った <a:pPr>（1つの段落に色違いの文字を並べると出る）を取り除く
2. 日本語フォントの文字セットを中国語（-122）から Shift-JIS（-128）に直す
3. [Content_Types].xml を先頭にし、空のフォルダー項目を除いて詰め直す
"""
import re
import sys
import zipfile
import shutil

PPR = re.compile(r'<a:pPr\b[^>]*?(?:/>|>.*?</a:pPr>)', re.S)
PARA = re.compile(r'<a:p>(.*?)</a:p>', re.S)


def fix_paragraph(m):
    body = m.group(1)
    first = PPR.match(body)
    head = first.group(0) if first else ''
    rest = body[len(head):]
    return '<a:p>' + head + PPR.sub('', rest) + '</a:p>'


def fix_xml(name, data):
    if not name.endswith('.xml'):
        return data
    s = data.decode('utf-8')
    if name.startswith('ppt/slides/slide'):
        s = PARA.sub(fix_paragraph, s)
    s = s.replace('<a:ea typeface="Meiryo UI" pitchFamily="34" charset="-122"/>',
                  '<a:ea typeface="Meiryo UI" pitchFamily="50" charset="-128"/>')
    return s.encode('utf-8')


def main(path):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin:
        names = [n for n in zin.namelist() if not n.endswith('/')]
        names.sort(key=lambda n: (n != '[Content_Types].xml', n))
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for n in names:
                zout.writestr(n, fix_xml(n, zin.read(n)))
    shutil.move(tmp, path)
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('ppt/slides/slide') and n.endswith('.xml'):
                s = z.read(n).decode('utf-8')
                print(n, 'pPr after run:', len(re.findall(r'</a:r>\s*<a:pPr', s)))


if __name__ == '__main__':
    main(sys.argv[1])
