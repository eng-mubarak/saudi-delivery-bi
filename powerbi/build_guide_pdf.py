#!/usr/bin/env python3
"""Render the Arabic Power BI build guide to a phone-friendly PDF."""

import html
import io
import os
import re
import subprocess

SRC = '/downloads/saudi-bi/powerbi/BUILD_GUIDE_AR.md'
HTML_OUT = '/tmp/guide_ar.html'
PDF_OUT = '/downloads/saudi-bi/powerbi/BUILD_GUIDE_AR.pdf'


def inline(text):
    text = html.escape(text)
    text = re.sub(r'`([^`]+)`', r'<code>\1</code>', text)
    text = re.sub(r'\*\*([^*]+)\*\*', r'<b>\1</b>', text)
    return text


def convert(md):
    out = []
    lines = md.split('\n')
    i = 0
    in_list = False
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if stripped.startswith('|'):
            rows = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not all(set(c) <= set('-: ') for c in cells):
                    rows.append(cells)
                i += 1
            if rows:
                head = ''.join('<th>%s</th>' % inline(c) for c in rows[0])
                body = ''.join('<tr>%s</tr>' % ''.join('<td>%s</td>' % inline(c) for c in r)
                               for r in rows[1:])
                out.append('<table><thead><tr>%s</tr></thead><tbody>%s</tbody></table>' % (head, body))
            continue

        if stripped.startswith('```'):
            i += 1
            block = []
            while i < len(lines) and not lines[i].strip().startswith('```'):
                block.append(lines[i])
                i += 1
            i += 1
            out.append('<pre>%s</pre>' % html.escape('\n'.join(block)))
            continue

        m = re.match(r'^(#{1,4})\s+(.*)$', stripped)
        if m:
            level = len(m.group(1))
            out.append('<h%d>%s</h%d>' % (level, inline(m.group(2)), level))
            i += 1
            continue

        m = re.match(r'^(\d+)\.\s+(.*)$', stripped)
        if m:
            out.append('<p class="step"><span class="num">%s</span>%s</p>'
                       % (m.group(1), inline(m.group(2))))
            i += 1
            continue

        if stripped.startswith(('- ', '* ')):
            out.append('<p class="bullet">&#8226; %s</p>' % inline(stripped[2:]))
            i += 1
            continue

        if stripped == '---':
            out.append('<hr>')
            i += 1
            continue

        if stripped:
            out.append('<p>%s</p>' % inline(stripped))
        i += 1
    return '\n'.join(out)


def main():
    md = io.open(SRC, encoding='utf-8').read()
    body = convert(md)
    css = """
@page { margin: 14mm 12mm; }
body { direction: rtl; text-align: right; font-family: 'Noto Sans Arabic', 'DejaVu Sans', sans-serif;
       font-size: 12.5pt; line-height: 1.85; color: #1f2937; }
h1 { font-size: 19pt; color: #17324d; margin: 0 0 6pt; }
h2 { font-size: 14.5pt; color: #17324d; margin: 16pt 0 6pt; border-bottom: 1.5pt solid #d7e1ea; padding-bottom: 3pt; }
h3 { font-size: 13pt; color: #0f766e; margin: 12pt 0 4pt; }
p { margin: 3pt 0; }
.step { background: #f4f8fb; border-right: 3pt solid #0f766e; padding: 5pt 8pt; margin: 4pt 0; }
.step .num { display: inline-block; min-width: 18pt; font-weight: bold; color: #0f766e; }
.bullet { padding-right: 10pt; }
code { font-family: 'DejaVu Sans Mono', monospace; background: #eef3f7; padding: 0 2pt; font-size: 11pt; }
pre { direction: ltr; text-align: left; background: #0f172a; color: #e2e8f0; padding: 8pt; font-size: 10pt;
      white-space: pre-wrap; }
table { width: 100%; border-collapse: collapse; margin: 6pt 0; font-size: 11pt; }
th, td { border: 0.5pt solid #d7e1ea; padding: 4pt 6pt; text-align: right; }
th { background: #eef3f7; }
hr { border: 0; border-top: 0.5pt solid #d7e1ea; margin: 12pt 0; }
"""
    doc = ('<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8">'
           '<title>دليل تجميع تقرير FASTREACH في Power BI</title><style>%s</style></head>'
           '<body>%s</body></html>' % (css, body))
    io.open(HTML_OUT, 'w', encoding='utf-8').write(doc)

    # Chrome prints Arabic (RTL) correctly; wkhtmltopdf mangles mixed Arabic/Latin lines.
    chrome = os.environ.get('CHROME', 'google-chrome')
    subprocess.run([chrome, '--headless', '--disable-gpu', '--no-sandbox',
                    '--no-pdf-header-footer', '--print-to-pdf=' + PDF_OUT,
                    'file://' + HTML_OUT], check=True)
    print('wrote', PDF_OUT, os.path.getsize(PDF_OUT), 'bytes')


if __name__ == '__main__':
    main()
