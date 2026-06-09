from pathlib import Path

from playwright.sync_api import sync_playwright

from automation.safety import (
    SafetyConfig,
    assert_visible_browser,
    create_logger,
    random_step_wait,
)
from automation.taobao_download import load_config


def u(text: str) -> str:
    return text.encode("ascii").decode("unicode_escape")


PROJECT_DIR = Path(r"D:\AI-Codex\invoice_auto")
USER_DATA_DIR = PROJECT_DIR / ".browser_profile"
DOWNLOADS_DIR = Path("D:/" + u(r"00#\u6536\u96c6\u7bb1"))
LOG_DIR = PROJECT_DIR / "logs"
STORAGE_STATE_PATH = LOG_DIR / "taobao_storage_state.json"


LOGIN_MARKERS = (
    "login",
    "signin",
    "qrcode",
    "passport",
    u(r"\u767b\u5f55"),
    u(r"\u626b\u7801"),
    u(r"\u9a8c\u8bc1"),
    u(r"\u77ed\u4fe1"),
    u(r"\u5b89\u5168"),
)


def looks_like_login_or_verification(page) -> bool:
    current_url = page.url.lower()
    if any(marker.lower() in current_url for marker in LOGIN_MARKERS):
        return True
    try:
        text = page.locator("body").inner_text(timeout=3000).lower()
    except Exception:
        return False
    return any(marker.lower() in text for marker in LOGIN_MARKERS)


def best_logged_in_page(context, fallback_page):
    pages = list(context.pages)
    for candidate in reversed(pages):
        try:
            if not looks_like_login_or_verification(candidate):
                return candidate
        except Exception:
            continue
    return fallback_page


def save_profile_state(context, logger) -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    context.storage_state(path=str(STORAGE_STATE_PATH))
    logger.info("Storage state snapshot saved: %s", STORAGE_STATE_PATH)


def wait_until_login_is_really_saved(page, context, target_url: str, logger) -> None:
    for attempt in range(1, 4):
        input(u(r"\u8bf7\u786e\u8ba4\u9875\u9762\u5df2\u7ecf\u8fdb\u5165\u5356\u5bb6\u53d1\u7968\u9875\uff0c\u7136\u540e\u56de\u5230\u8fd9\u4e2a\u7a97\u53e3\u6309 Enter \u68c0\u67e5\u5e76\u4fdd\u5b58\u767b\u5f55\u6001..."))
        page = best_logged_in_page(context, page)
        try:
            page.wait_for_load_state("domcontentloaded", timeout=10000)
        except Exception:
            pass
        logger.info("Login save check attempt %s, current URL: %s", attempt, page.url)
        if looks_like_login_or_verification(page):
            print(u(r"\u5f53\u524d\u4ecd\u50cf\u767b\u5f55\u6216\u9a8c\u8bc1\u9875\uff0c\u8bf7\u7ee7\u7eed\u5728\u6d4f\u89c8\u5668\u91cc\u5b8c\u6210\u9a8c\u8bc1\u3002"))
            continue
        try:
            page.goto(target_url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(5000)
        except Exception as exc:
            logger.warning("Post-login target URL check failed: %s", exc)
        if not looks_like_login_or_verification(page):
            save_profile_state(context, logger)
            print(u(r"\u5df2\u786e\u8ba4\u4e0d\u5728\u767b\u5f55\u9875\uff0c\u767b\u5f55\u6001\u5df2\u5199\u5165 profile\u3002"))
            return
        print(u(r"\u8df3\u56de\u76ee\u6807\u9875\u540e\u4ecd\u9700\u8981\u767b\u5f55\u6216\u9a8c\u8bc1\uff0c\u8bf7\u7ee7\u7eed\u624b\u52a8\u5904\u7406\u3002"))
    answer = input(u(r"\u811a\u672c\u4ecd\u68c0\u6d4b\u5230\u767b\u5f55\u9875\u3002\u5982\u679c\u4f60\u786e\u8ba4\u6d4f\u89c8\u5668\u91cc\u5df2\u767b\u5f55\u6210\u529f\uff0c\u8f93\u5165 y \u5f3a\u5236\u4fdd\u5b58 profile\uff1b\u5426\u5219\u76f4\u63a5\u6309 Enter \u9000\u51fa\uff1a")).strip().lower()
    if answer == "y":
        save_profile_state(context, logger)
        print(u(r"\u5df2\u6309\u4f60\u786e\u8ba4\u5f3a\u5236\u4fdd\u5b58 profile\u3002\u4e0b\u4e00\u6b65\u53ef\u4ee5\u8fd0\u884c\u81ea\u52a8\u4e0b\u8f7d\u811a\u672c\u9a8c\u8bc1\u662f\u5426\u751f\u6548\u3002"))
        return
    raise RuntimeError(u(r"\u672a\u786e\u8ba4\u767b\u5f55\u6001\uff0c\u672c\u6b21\u4e0d\u5f3a\u5236\u4fdd\u5b58\u3002"))


def wait_for_initial_manual_login(page, logger) -> None:
    if looks_like_login_or_verification(page):
        logger.warning("Login or verification page detected. Waiting for manual completion.")
        print(u(r"\u9875\u9762\u9700\u8981\u767b\u5f55\u6216\u9a8c\u8bc1\u3002\u8bf7\u5728\u6d4f\u89c8\u5668\u91cc\u624b\u52a8\u5b8c\u6210\uff0c\u4e0d\u4f1a\u81ea\u52a8\u7ed5\u8fc7\u3002"))


def main() -> None:
    config = SafetyConfig.load()
    app_config = load_config()
    logger = create_logger("browser_profile")
    assert_visible_browser(config)

    user_data_dir = Path(str(app_config.get("browser_profile_dir", USER_DATA_DIR)))
    downloads_dir = Path(str(app_config.get("download_dir", DOWNLOADS_DIR)))
    url = str(app_config.get("taobao_invoice_url") or "https://www.taobao.com/")
    use_edge = bool(app_config.get("use_edge_channel", True))

    user_data_dir.mkdir(parents=True, exist_ok=True)
    if not downloads_dir.exists():
        downloads_dir.mkdir(parents=True, exist_ok=True)

    logger.info("Browser profile test started.")
    logger.info("User data dir: %s", user_data_dir)
    logger.info("Downloads dir: %s", downloads_dir)
    logger.info("Login URL: %s", url)
    logger.info("Use Edge channel: %s", use_edge)
    print(u(r"\u6d4f\u89c8\u5668\u767b\u5f55\u76ee\u5f55\uff1a") + str(user_data_dir))
    print(u(r"\u4e0b\u8f7d\u76ee\u5f55\uff1a") + str(downloads_dir))
    print(u(r"\u5373\u5c06\u6253\u5f00\u6dd8\u5b9d\u6216\u5343\u725b\u53d1\u7968\u9875\u3002\u8bf7\u5728\u6d4f\u89c8\u5668\u4e2d\u624b\u52a8\u767b\u5f55\u6216\u5b8c\u6210\u9a8c\u8bc1\u3002"))

    with sync_playwright() as p:
        random_step_wait(config, logger, "before launching browser")
        launch_args = dict(
            user_data_dir=str(user_data_dir),
            headless=config.headless,
            accept_downloads=True,
            downloads_path=str(downloads_dir),
        )
        if use_edge:
            launch_args["channel"] = "msedge"
        context = p.chromium.launch_persistent_context(**launch_args)
        page = context.pages[0] if context.pages else context.new_page()
        random_step_wait(config, logger, "before opening Taobao")
        logger.info("Opening login target URL.")
        page.goto(url, wait_until="domcontentloaded")
        wait_for_initial_manual_login(page, logger)
        wait_until_login_is_really_saved(page, context, url, logger)
        logger.info("Closing browser context after confirmed login state.")
        context.close()

    logger.info("Browser profile test finished.")
    print(u(r"\u6d4f\u89c8\u5668\u5df2\u5173\u95ed\uff0c\u767b\u5f55\u72b6\u6001\u5df2\u4fdd\u5b58\u5230 .browser_profile\u3002"))


if __name__ == "__main__":
    main()
