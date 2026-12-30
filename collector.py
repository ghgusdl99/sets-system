import os
import shutil
from pathlib import Path
from datetime import datetime, timedelta
from playwright.sync_api import sync_playwright

SCHEDULE_URL = "https://www.tradlinx.com/ko/container-terminal-schedule"

def cleanup_old_backups(backup_dir: Path, keep_days: int = 7):
    cutoff = datetime.now() - timedelta(days=keep_days)
    for f in backup_dir.glob("terminal_schedule_*"):
        try:
            if datetime.fromtimestamp(f.stat().st_mtime) < cutoff:
                f.unlink()
        except Exception:
            pass

def looks_like_spreadsheet(path: Path) -> bool:
    with path.open("rb") as f:
        header = f.read(1024)
    trimmed = header.lstrip(b"\xef\xbb\xbf \r\n\t").lower()
    if header.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        return True
    if header.startswith(b"PK\x03\x04"):
        return True
    if trimmed.startswith((b"<html", b"<!doctype html", b"<table")):
        return b"<table" in path.read_bytes()[:100000].lower()
    return False

def is_cloud_env() -> bool:
    return bool(
        os.environ.get("RENDER")
        or os.environ.get("RAILWAY_ENVIRONMENT")
        or os.environ.get("FLY_APP_NAME")
        or os.name != "nt"
    )

def launch_browser(p):
    is_cloud = is_cloud_env()
    headless_mode = True if is_cloud else False
    args = [
        "--disable-blink-features=AutomationControlled",
        "--no-sandbox",
        "--disable-dev-shm-usage",
        "--disable-gpu",
        "--window-size=1440,900",
    ]
    if is_cloud:
        return p.chromium.launch(headless=True, args=args)
    for channel in ("msedge", "chrome", None):
        try:
            if channel:
                return p.chromium.launch(channel=channel, headless=headless_mode, args=args)
            return p.chromium.launch(headless=headless_mode, args=args)
        except Exception:
            continue
    raise RuntimeError("실행 가능한 브라우저(Edge/Chrome/Chromium)를 찾을 수 없습니다.")

def download_tradlinx_schedule(user_id: str, password: str, dest_dir: Path, backup_dir: Path) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    backup_dir.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        browser = launch_browser(p)
        context = browser.new_context(
            accept_downloads=True,
            locale="ko-KR",
            viewport={"width": 1440, "height": 900},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
        )
        context.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        page = context.new_page()
        page.set_default_timeout(45000)

        page.goto(SCHEDULE_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)

        top_login = page.locator("header a:has-text('로그인'), header button:has-text('로그인'), nav a:has-text('로그인')").first
        if top_login.count() > 0 and top_login.is_visible():
            top_login.click()
            page.wait_for_timeout(2000)

            email_input = page.locator("input[type='email'], input[name*='email'], input[placeholder*='이메일'], input[type='text']").first
            email_input.wait_for(state="visible", timeout=15000)
            email_input.fill(user_id)

            pw_input = page.locator("input[type='password']").first
            pw_input.wait_for(state="visible", timeout=15000)
            pw_input.fill(password)
            page.wait_for_timeout(500)

            submit_btn = page.locator("button[type='submit'], button:has-text('로그인')").last
            submit_btn.click()
            page.wait_for_timeout(3500)

            if "container-terminal-schedule" not in page.url:
                page.goto(SCHEDULE_URL, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_timeout(2500)

        excel_btn = page.get_by_role("button", name="Excel 다운로드")
        if excel_btn.count() == 0:
            excel_btn = page.get_by_text("Excel 다운로드", exact=False)
        excel_btn.first.wait_for(state="visible", timeout=20000)

        with page.expect_download(timeout=60000) as info:
            excel_btn.first.click()
        download = info.value
        if download.failure():
            raise RuntimeError("다운로드 실패: " + str(download.failure()))

        orig_name = download.suggested_filename or "terminal_schedule.xls"
        ext = Path(orig_name).suffix.lower() or ".xls"
        tmp = dest_dir / f"incoming_download{ext}"
        download.save_as(str(tmp))

        if tmp.stat().st_size < 100 or not looks_like_spreadsheet(tmp):
            tmp.unlink(missing_ok=True)
            raise RuntimeError("다운로드된 파일이 정상 엑셀 형식으로 확인되지 않았습니다.")

        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        backup_path = backup_dir / f"terminal_schedule_{stamp}{ext}"
        shutil.copy2(str(tmp), str(backup_path))

        for old in dest_dir.glob("latest.*"):
            try:
                old.unlink()
            except Exception:
                pass

        latest_path = dest_dir / f"latest{ext}"
        tmp.replace(latest_path)

        context.close()
        browser.close()

    cleanup_old_backups(backup_dir, keep_days=7)
    return latest_path
