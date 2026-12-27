"""Streamlit Community Cloud 앱이 잠들지 않도록 브라우저로 한 번 열어 둔다.

GitHub Actions(.github/workflows/keep-awake.yml)에서 실행한다.
잠든 상태면 "Yes, get this app back up!" 버튼을 눌러 깨운다.
단순 HTTP 요청은 앱을 깨우지 못하므로 실제 브라우저(Playwright)를 쓴다.
"""
import os
import sys

from playwright.sync_api import TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright

APP_URL = os.environ.get('APP_URL', 'https://gaepochurch-ppt.streamlit.app')
WAKE_BUTTON = 'button:has-text("get this app back up")'


def main() -> int:
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        page.goto(APP_URL, wait_until='domcontentloaded', timeout=60_000)
        page.wait_for_timeout(10_000)
        button = page.locator(WAKE_BUTTON)
        if button.count():
            print('앱이 잠들어 있어 깨웁니다.')
            button.first.click()
            page.wait_for_timeout(90_000)
        # 앱은 iframe 안에서 돈다. 앱 제목이 보이면 깨어 있는 것.
        try:
            frame = page.frame_locator('iframe').first
            frame.get_by_text('PPT 만들기').first.wait_for(timeout=120_000)
            print('앱이 깨어 있습니다.')
        except PlaywrightTimeout:
            print('앱 화면을 확인하지 못했습니다. 다음 실행에서 다시 시도합니다.')
        browser.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
