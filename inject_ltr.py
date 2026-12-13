"""
inject_ltr.py  —  Post-processes a pandoc-generated DOCX to enforce paragraph direction.
Usage: python inject_ltr.py <file.docx> [ltr|rtl]
Adds <w:bidi w:val="0"/> (LTR) or <w:bidi w:val="1"/> (RTL) to every paragraph
in word/document.xml so Word displays the document with the requested direction.
"""
import zipfile
import os
import re
import sys


def inject(path, direction='ltr'):
    val = '1' if direction == 'rtl' else '0'
    bidi_tag = f'<w:bidi w:val="{val}"/>'
    tmp = path + '.dir_tmp'

    with zipfile.ZipFile(path, 'r') as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/document.xml':
                    xml = data.decode('utf-8')
                    # Remove any existing <w:bidi .../> to avoid duplicates/conflicts
                    xml = re.sub(r'<w:bidi\b[^>]*/>', '', xml)
                    # Handle self-closing <w:pPr/>
                    xml = re.sub(r'<w:pPr\s*/>', f'<w:pPr>{bidi_tag}</w:pPr>', xml)
                    # Handle opening <w:pPr>
                    xml = xml.replace('<w:pPr>', f'<w:pPr>{bidi_tag}')
                    # Handle <w:p> or <w:p ...> that has no <w:pPr> child
                    xml = re.sub(
                        r'(<w:p(?:\s[^>]*)?>)(?!\s*<w:pPr[\s>/])',
                        rf'\1<w:pPr>{bidi_tag}</w:pPr>',
                        xml,
                    )
                    data = xml.encode('utf-8')
                zout.writestr(item, data)
    os.replace(tmp, path)


if __name__ == '__main__':
    if len(sys.argv) < 2:
        sys.exit(1)
    mode = sys.argv[2] if len(sys.argv) > 2 else 'ltr'
    inject(sys.argv[1], mode)
