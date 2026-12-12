#!/usr/bin/env python3
"""Print the tabbed dashboard to one PDF with every tab on its own page."""

import io
import os
import subprocess

SRC = '/downloads/saudi-bi/dashboard/FASTREACH_Dashboard.html'
HTML = '/tmp/dashboard_print.html'
PDF = '/downloads/saudi-bi/dashboard/FASTREACH_Dashboard.pdf'

PRINT_CSS = """
<style>
@page { size: A4 landscape; margin: 6mm; }
body { background:#fff; zoom: 0.68; }
nav { display:none !important; }
.page { display:block !important; page-break-before: always; }
#page0 { page-break-before: avoid; }
.card { break-inside: avoid; page-break-inside: avoid; box-shadow:none; }
.head { padding:10px 14px; }
.wrap { max-width:none; padding:8px 0 0 0; }
.grid { grid-template-columns: repeat(4, 1fr) !important; }
.row2 { grid-template-columns: 1.6fr 1fr !important; }
.row3 { grid-template-columns: 1fr 1fr 1fr !important; }
.chart { max-height:190px; }
.chart.donut { max-width:190px; }
.foot { margin-top:8px; }
</style>
</head>"""


def main():
    html = io.open(SRC, encoding='utf-8').read()
    assert '</head>' in html
    html = html.replace('</head>', PRINT_CSS, 1)
    io.open(HTML, 'w', encoding='utf-8').write(html)

    chrome = os.environ.get('CHROME', 'google-chrome')
    subprocess.run([chrome, '--headless', '--disable-gpu', '--no-sandbox',
                    '--no-pdf-header-footer', '--print-to-pdf=' + PDF,
                    'file://' + HTML], check=True)
    print('wrote', PDF, os.path.getsize(PDF), 'bytes')


if __name__ == '__main__':
    main()
