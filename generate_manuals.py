"""매뉴얼 PDF 생성 — static/manuals/*.html 을 그대로 PDF 로 인쇄 (Chrome/Edge headless).

매뉴얼 내용은 HTML 한 곳에서만 관리합니다. HTML 을 고친 뒤 이 스크립트를 실행하면
다운로드용 PDF(kor/eng/jpn/chn/twn.pdf)가 같은 내용으로 다시 만들어집니다.

    python generate_manuals.py            # 5개 언어 전부
    python generate_manuals.py kor eng    # 일부만
"""
import os
import subprocess
import sys
import tempfile
from pathlib import Path

LANGS = ['kor', 'eng', 'jpn', 'chn', 'twn']
MANUAL_DIR = Path(__file__).resolve().parent / 'static' / 'manuals'
BROWSERS = [
    r'C:\Program Files\Google\Chrome\Application\chrome.exe',
    r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
    r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
    r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser',
]


def find_browser():
    for b in BROWSERS:
        if os.path.exists(b):
            return b
    sys.exit('Chrome 또는 Edge 를 찾지 못했습니다.')


def build(browser, lang):
    src = MANUAL_DIR / f'{lang}.html'
    out = MANUAL_DIR / f'{lang}.pdf'
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run([
            browser, '--headless=new', '--disable-gpu', '--no-pdf-header-footer',
            f'--user-data-dir={profile}', f'--print-to-pdf={out}', src.as_uri(),
        ], check=True, capture_output=True, timeout=120)
    print(f'{lang}: {out.stat().st_size // 1024} KB')


if __name__ == '__main__':
    browser = find_browser()
    for lang in (sys.argv[1:] or LANGS):
        build(browser, lang)
