from __future__ import annotations

import logging
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import yaml
except ImportError:
    yaml = None

from playwright.sync_api import (
    Error as PlaywrightError,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

from automation.safety import (
    SafetyStop,
    page_contains_any,
    random_step_wait,
)


def u(text: str) -> str:
    return text.encode("ascii").decode("unicode_escape")


PROJECT_DIR = Path(r"D:\AI-Codex\invoice_auto")
CONFIG_PATH = PROJECT_DIR / "config.yaml"
DEFAULT_DOWNLOAD_DIR = Path("D:/" + u(r"00#\u6536\u96c6\u7bb1"))
DEFAULT_PROFILE_DIR = PROJECT_DIR / ".browser_profile"
LOG_DIR = PROJECT_DIR / "logs"
SCREENSHOT_DIR = LOG_DIR / "screenshots"
LOG_PATH = LOG_DIR / "taobao_download_log.txt"

TXT = {
    "pending_tab": u(r"\u5f85\u5f55\u5165\u5f00\u7968"),
    "search": u(r"\u641c\u7d22"),
    "export": u(r"\u5bfc\u51fa\u7a0e\u5c40\u5f00\u7968\u6a21\u677f"),
    "no_data_1": u(r"\u6682\u65e0\u6570\u636e"),
    "no_data_2": u(r"\u6ca1\u6709\u6570\u636e"),
    "no_data_3": u(r"\u5171\u8ba10\u6761"),
    "no_data_4": u(r"\u5171 0 \u6761"),
}

VERIFICATION_KEYWORDS = [
    "captcha",
    "verify",
    "login",
    "signin",
    "security",
    "risk",
    "sms",
    "qrcode",
    u(r"\u626b\u7801"),
    u(r"\u9a8c\u8bc1\u7801"),
    u(r"\u9a8c\u8bc1"),
    u(r"\u77ed\u4fe1"),
    u(r"\u5b9e\u540d"),
    u(r"\u767b\u5f55"),
    u(r"\u5b89\u5168"),
    u(r"\u98ce\u63a7"),
]

FAILURE_KEYWORDS = [
    u(r"\u5bfc\u51fa\u5931\u8d25"),
    u(r"\u4e0b\u8f7d\u5931\u8d25"),
    u(r"\u7cfb\u7edf\u5f02\u5e38"),
    u(r"\u7f51\u7edc\u5f02\u5e38"),
    u(r"\u9519\u8bef"),
    u(r"\u5931\u8d25"),
]


class TaobaoDownloadError(RuntimeError):
    pass


def setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("taobao_download")
    logger.handlers.clear()
    logger.setLevel(logging.INFO)
    formatter = logging.Formatter("[%(asctime)s] %(levelname)s %(message)s")
    file_handler = logging.FileHandler(LOG_PATH, encoding="utf-8")
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger


def load_config() -> dict[str, Any]:
    defaults = {
        "taobao_invoice_url": "",
        "download_dir": str(DEFAULT_DOWNLOAD_DIR),
        "browser_profile_dir": str(DEFAULT_PROFILE_DIR),
        "use_edge_channel": True,
        "taobao_download_timeout_seconds": 120,
        "taobao_retry_count": 1,
    }
    if not CONFIG_PATH.exists():
        return defaults
    text = CONFIG_PATH.read_text(encoding="utf-8")
    if yaml:
        data = yaml.safe_load(text) or {}
    else:
        data = {}
        for line in text.splitlines():
            if ":" not in line or line.strip().startswith("#"):
                continue
            key, value = line.split(":", 1)
            data[key.strip()] = value.strip().strip("'").strip('"')
    defaults.update(data)
    defaults["download_dir"] = str(Path(defaults["download_dir"]))
    defaults["browser_profile_dir"] = str(Path(defaults["browser_profile_dir"]))
    defaults["use_edge_channel"] = bool(defaults.get("use_edge_channel", True))
    defaults["taobao_download_timeout_seconds"] = int(defaults.get("taobao_download_timeout_seconds", 120))
    defaults["taobao_retry_count"] = min(int(defaults.get("taobao_retry_count", 1)), 1)
    return defaults


def unique_path(folder: Path, filename: str) -> Path:
    safe_name = filename or f"taobao_invoice_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    target = folder / safe_name
    if not target.exists():
        return target
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return folder / f"{target.stem}_{stamp}{target.suffix}"


def screenshot(page: Page | None, logger: logging.Logger, label: str) -> Path | None:
    if not page:
        return None
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    clean = re.sub(r"[^A-Za-z0-9_-]+", "_", label).strip("_") or "screenshot"
    path = SCREENSHOT_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{clean}.png"
    try:
        page.screenshot(path=str(path), full_page=True)
        logger.info("Screenshot path: %s", path)
        return path
    except Exception as exc:
        logger.error("Screenshot failed: %s", exc)
        return None


def fail(page: Page | None, logger: logging.Logger, step: str, message: str) -> None:
    shot = screenshot(page, logger, "failed_" + step)
    logger.error("FAILED at %s: %s", step, message)
    if shot:
        logger.error("Failure screenshot: %s", shot)
    raise TaobaoDownloadError(f"{step}: {message}")


def safe_text(page: Page) -> str:
    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def is_verification_page(page: Page) -> str | None:
    return page_contains_any(page, VERIFICATION_KEYWORDS)


def check_failure_page(page: Page, logger: logging.Logger, step: str) -> None:
    keyword = page_contains_any(page, FAILURE_KEYWORDS)
    if keyword:
        fail(page, logger, step, f"Page shows failure keyword: {keyword}")


def wait_networkidle_optional(page: Page, logger: logging.Logger, timeout: int = 10000) -> None:
    try:
        page.wait_for_load_state("networkidle", timeout=timeout)
    except PlaywrightTimeoutError:
        logger.warning("networkidle was not reached within %sms; continuing after load event.", timeout)


def wait_for_manual_if_needed(page: Page, logger: logging.Logger) -> bool:
    keyword = is_verification_page(page)
    if not keyword:
        return False
    logger.warning("Verification/login detected: %s", keyword)
    screenshot(page, logger, "verification_wait")
    try:
        input("页面需要登录/扫码/验证码/短信/实名/安全验证。请手动完成后回到这里按 Enter 继续...")
    except EOFError as exc:
        raise TaobaoDownloadError(
            "Page requires manual login/verification, but this run is non-interactive. "
            "Run run_taobao_download.bat by double-clicking it and complete verification in the visible browser."
        ) from exc
    logger.info("Manual verification completed by user.")
    return True


def click_first_visible(page: Page, logger: logging.Logger, label: str, locators: list[Any], timeout: int = 5000) -> bool:
    for item in locators:
        try:
            locator = item() if callable(item) else item
            first = locator.first
            first.wait_for(state="visible", timeout=timeout)
            first.click(timeout=timeout)
            logger.info("Clicked: %s", label)
            return True
        except Exception as exc:
            logger.info("Locator fallback failed for %s: %s", label, type(exc).__name__)
    return False


def try_pending_tab(page: Page, logger: logging.Logger) -> None:
    locators = [
        lambda: page.get_by_text(TXT["pending_tab"], exact=True),
        lambda: page.get_by_text(TXT["pending_tab"]),
        lambda: page.locator("text=" + TXT["pending_tab"]),
        lambda: page.locator("[role='tab']").filter(has_text=TXT["pending_tab"]),
    ]
    if click_first_visible(page, logger, TXT["pending_tab"], locators, timeout=6000):
        return
    logger.warning("Pending invoice tab not clicked; continuing because URL may already be on that tab.")


def try_search(page: Page, logger: logging.Logger) -> None:
    locators = [
        lambda: page.get_by_role("button", name=TXT["search"]),
        lambda: page.get_by_text(TXT["search"], exact=True),
        lambda: page.locator("button").filter(has_text=TXT["search"]),
    ]
    if click_first_visible(page, logger, TXT["search"], locators, timeout=4000):
        wait_networkidle_optional(page, logger, timeout=15000)
    else:
        logger.info("Search button not found; continuing.")


def no_data_detected(page: Page) -> bool:
    text = safe_text(page)
    return any(marker in text for marker in (TXT["no_data_1"], TXT["no_data_2"], TXT["no_data_3"], TXT["no_data_4"]))


def has_visible_rows(page: Page) -> bool:
    row_locators = [
        "tbody tr",
        ".ant-table-tbody tr",
        ".next-table-row",
        "[role='row']",
    ]
    for selector in row_locators:
        try:
            if page.locator(selector).count() > 1:
                return True
        except Exception:
            continue
    return False


def select_invoice_rows(page: Page, logger: logging.Logger) -> bool:
    checkbox_locators = [
        "thead input[type='checkbox']",
        ".ant-table-thead input[type='checkbox']",
        ".next-table-header input[type='checkbox']",
        "input[type='checkbox']",
    ]
    for selector in checkbox_locators:
        try:
            locator = page.locator(selector)
            if locator.count() > 0:
                box = locator.first
                box.check(force=True, timeout=5000)
                logger.info("Clicked select-all checkbox: %s", selector)
                return True
        except Exception as exc:
            logger.info("Select-all fallback failed %s: %s", selector, type(exc).__name__)

    row_checkbox_locators = [
        "tbody tr input[type='checkbox']",
        ".ant-table-tbody tr input[type='checkbox']",
        ".next-table-row input[type='checkbox']",
    ]
    checked = 0
    for selector in row_checkbox_locators:
        try:
            boxes = page.locator(selector)
            count = min(boxes.count(), 50)
            for index in range(count):
                try:
                    boxes.nth(index).check(force=True, timeout=3000)
                    checked += 1
                except Exception:
                    continue
            if checked:
                logger.info("Checked visible row checkboxes: %s", checked)
                return True
        except Exception:
            continue
    logger.warning("No selectable checkbox found.")
    return False


def export_locator_candidates(page: Page) -> list[Any]:
    return [
        lambda: page.get_by_role("button", name=TXT["export"]),
        lambda: page.get_by_text(TXT["export"], exact=True),
        lambda: page.get_by_text(TXT["export"]),
        lambda: page.locator("button").filter(has_text=TXT["export"]),
        lambda: page.locator("a").filter(has_text=TXT["export"]),
        lambda: page.locator("[role='button']").filter(has_text=TXT["export"]),
    ]


def find_export_button(page: Page) -> Any | None:
    for candidate in export_locator_candidates(page):
        try:
            locator = candidate().first
            locator.wait_for(state="visible", timeout=5000)
            return locator
        except Exception:
            continue
    return None


def export_once(page: Page, logger: logging.Logger, timeout_seconds: int, download_dir: Path) -> Path:
    button = find_export_button(page)
    if not button:
        fail(page, logger, "find_export_button", "Cannot find export tax-office template button.")
    try:
        if button.is_disabled(timeout=3000):
            if no_data_detected(page):
                logger.info("Export button disabled because no data was detected.")
                return Path()
            fail(page, logger, "export_button_disabled", "Export button is disabled while data appears to exist.")
    except TaobaoDownloadError:
        raise
    except Exception:
        pass

    logger.info("Clicking export tax-office template button once.")
    with page.expect_download(timeout=timeout_seconds * 1000) as download_info:
        button.click(timeout=10000)
    download = download_info.value
    filename = download.suggested_filename
    target = unique_path(download_dir, filename)
    download.save_as(str(target))
    logger.info("Download filename: %s", filename)
    logger.info("Download saved path: %s", target)
    return target


def run() -> int:
    logger = setup_logger()
    page: Page | None = None
    logger.info("========== Taobao download run started ==========")
    config = load_config()
    url = str(config.get("taobao_invoice_url", "")).strip()
    download_dir = Path(str(config["download_dir"]))
    profile_dir = Path(str(config["browser_profile_dir"]))
    timeout_seconds = int(config["taobao_download_timeout_seconds"])
    retry_count = min(int(config["taobao_retry_count"]), 1)
    use_edge = bool(config["use_edge_channel"])

    logger.info("Opened URL config: %s", url)
    logger.info("Reuse browser profile: %s", profile_dir)
    logger.info("Download dir: %s", download_dir)
    logger.info("Use Edge channel: %s", use_edge)

    if not url:
        fail(None, logger, "config", "taobao_invoice_url is empty. Fill config.yaml first.")
    if not download_dir.exists():
        download_dir.mkdir(parents=True, exist_ok=True)
        logger.info("Download dir did not exist and was created: %s", download_dir)
    profile_dir.mkdir(parents=True, exist_ok=True)

    try:
        with sync_playwright() as p:
            launch_args = {
                "user_data_dir": str(profile_dir),
                "headless": False,
                "accept_downloads": True,
                "downloads_path": str(download_dir),
            }
            if use_edge:
                launch_args["channel"] = "msedge"
            context = p.chromium.launch_persistent_context(**launch_args)
            pages = context.pages
            page = pages[0] if pages else context.new_page()
            for extra in context.pages[1:]:
                extra.close()
            logger.info("Browser launched, persistent profile reused.")

            random_step_wait_obj(logger)
            logger.info("Opening URL: %s", url)
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            wait_networkidle_optional(page, logger, timeout=15000)
            logger.info("Current URL after load: %s", page.url)

            if wait_for_manual_if_needed(page, logger):
                wait_networkidle_optional(page, logger, timeout=15000)
            check_failure_page(page, logger, "after_login_check")

            random_step_wait_obj(logger)
            try_pending_tab(page, logger)
            random_step_wait_obj(logger)
            try_search(page, logger)
            random_step_wait_obj(logger)
            check_failure_page(page, logger, "after_search")

            if no_data_detected(page):
                logger.info("No pending invoice data detected. Normal exit.")
                shot = screenshot(page, logger, "no_data")
                print_result(False, None, shot, "No pending invoice data.")
                context.close()
                return 0

            if not has_visible_rows(page):
                logger.warning("No table rows confidently detected; will still try selection/export.")
            logger.info("Pending invoice data appears present.")

            selected = select_invoice_rows(page, logger)
            logger.info("Selected data: %s", selected)
            random_step_wait_obj(logger)

            last_error: Exception | None = None
            downloaded_path = Path()
            for attempt in range(retry_count + 1):
                try:
                    logger.info("Export attempt %s/%s", attempt + 1, retry_count + 1)
                    downloaded_path = export_once(page, logger, timeout_seconds, download_dir)
                    break
                except PlaywrightTimeoutError as exc:
                    last_error = exc
                    logger.error("Download event timed out after %s seconds.", timeout_seconds)
                    screenshot(page, logger, f"download_timeout_attempt_{attempt + 1}")
                    if attempt >= retry_count:
                        raise TaobaoDownloadError("Download did not trigger within timeout.") from exc
                    random_step_wait_obj(logger)
                except Exception as exc:
                    last_error = exc
                    if attempt >= retry_count:
                        raise
                    logger.error("Export attempt failed: %s", exc)
                    random_step_wait_obj(logger)

            if not downloaded_path:
                if no_data_detected(page):
                    shot = screenshot(page, logger, "no_data_after_export_check")
                    print_result(False, None, shot, "No pending invoice data.")
                    context.close()
                    return 0
                raise TaobaoDownloadError(f"Export failed: {last_error}")

            shot = screenshot(page, logger, "download_success")
            logger.info("SUCCESS")
            print_result(True, downloaded_path, shot, "")
            context.close()
            return 0
    except (TaobaoDownloadError, SafetyStop, PlaywrightError, Exception) as exc:
        logger.exception("FAILED: %s", exc)
        shot = screenshot(page, logger, "exception")
        print_result(False, None, shot, str(exc))
        return 1
    finally:
        logger.info("========== Taobao download run finished ==========")


def random_step_wait_obj(logger: logging.Logger) -> None:
    class _Config:
        step_wait_seconds_min = 1
        step_wait_seconds_max = 3

    random_step_wait(_Config(), logger, "taobao_download")


def print_result(success: bool, download_path: Path | None, screenshot_path: Path | None, reason: str) -> None:
    print("")
    print("========== 淘宝自动下载结果 ==========")
    print(f"是否成功下载文件：{'是' if success else '否'}")
    if download_path:
        print(f"下载文件保存路径：{download_path}")
    if screenshot_path:
        print(f"截图路径：{screenshot_path}")
    print(f"日志路径：{LOG_PATH}")
    if reason:
        print(f"失败或退出原因：{reason}")


if __name__ == "__main__":
    raise SystemExit(run())
