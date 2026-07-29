"""Extract a .docx outline into a structured .txt for inspection.

The Read tool cannot parse binary .docx. Run this first to see the outline's
paragraphs (tagged with heading level) and tables (as '--- TABLE N (RxC) ---'
blocks) before writing the build script.

Usage:
    python3 extract_docx.py <input.docx> [output.txt]

If output is omitted, writes <input>_源提取.txt alongside.
"""
import sys
from docx import Document


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 extract_docx.py <input.docx> [output.txt]")
        sys.exit(1)
    fn = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else fn.rsplit('.', 1)[0] + '_源提取.txt'
    d = Document(fn)
    out_lines = []
    out_lines.append('=== PARAGRAPHS ===')
    for i, p in enumerate(d.paragraphs):
        t = p.text.strip()
        if t:
            st = p.style.name
            lvl = ''
            if 'Heading' in st:
                try:
                    lvl = ' H' + st.split()[-1]
                except Exception:
                    lvl = ' [' + st + ']'
            out_lines.append(f'{i:04d}{lvl} {t}')
    out_lines.append('')
    out_lines.append(f'=== TABLES ({len(d.tables)}) ===')
    for ti, t in enumerate(d.tables):
        out_lines.append(f'--- TABLE {ti} ({len(t.rows)}x{len(t.columns)}) ---')
        for r in t.rows:
            out_lines.append(' | '.join(c.text.strip().replace('\n', ' / ') for c in r.cells))
    open(out, 'w', encoding='utf-8').write('\n'.join(out_lines))
    n_para = sum(1 for p in d.paragraphs if p.text.strip())
    print(f'dumped to {out} | paragraphs(with text)={n_para} | tables={len(d.tables)}')


if __name__ == '__main__':
    main()
