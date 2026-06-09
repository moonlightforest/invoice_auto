from __future__ import annotations

import json
import logging
import random
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable

from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError


PROJECT_DIR = Path(r"D:\AI-Codex\invoice_auto")
AUTOMATION_DIR = PROJECT_DIR / "automation"
LOG_DIR = AUTOMATION_DIR / "logs"
SCREENSHOT_DIR = AUTOMATION_DIR / "screenshots"
SAFETY_CONFIG_PATH = AUTOMATION_DIR / "safety_config.json"


DEFAULT_SAFETY_CONFIG = {
    "headless": False,
    "allow_final_issue": False,
    "max_export_clicks": 1,
    "download_timeout_seconds": 120,
    "max_download_retries": 1,
    "step_wait_seconds_min": 1,
    "step_wait_seconds_max": 3,
    "scheduled_delay_minutes_min": 5,
    "scheduled_delay_minutes_max": 30,
    "max_open_business_pages": 1,
    "verification_keywords": [
        "captcha",
        "verify",
        "verification",
        "login",
        "signin",
        "security",
        "risk",
        "sms",
        "qrcode",
        r"\u626b\u7801",
        r"\u9a8c\u8bc1\u7801",
        r"\u9a8c\u8bc1",
        r"\u77ed\u4fe1",
        r"\u5b9e\u540d",
        r"\u767b\u5f55",
        r"\u5b89\u5168",
        r"\u98ce\u63a7",
    ],
    "failure_keywords": [
        r"\u5bfc\u5165\u5931\u8d25",
        r"\u4e0a\u4f20\u5931\u8d25",
        r"\u7cfb\u7edf\u5f02\u5e38",
        r"\u7f51\u7edc\u5f02\u5e38",
        r"\u64cd\u4f5c\u5931\u8d25",
        r"\u9519\u8bef",
        r"\u5931\u8d25",
    ],
}


class SafetyStop(RuntimeError):
    pass


@dataclass
class SafetyConfig:
    headless: bool
    allow_final_issue: bool
    max_export_clicks: int
    download_timeout_seconds: int
    max_download_retries: int
    step_wait_seconds_min: float
    step_wait_seconds_max: float
    scheduled_delay_minutes_min: int
    scheduled_delay_minutes_max: int
    max_open_business_pages: int
    verification_keywords: list[str]
    failure_keywords: list[str]

    @classmethod
    def load(cls) -> "SafetyConfig":
        ensure_default_config()
        data = DEFAULT_SAFETY_CONFIG.copy()
        data.update(json.loads(SAFETY_CONFIG_PATH.read_text(encoding="utf-8")))
        data["headless"] = False
        data["allow_final_issue"] = bool(data.get("allow_final_issue", False))
        data["verification_keywords"] = decode_keywords(data.get("verification_keywords", []))
        data["failure_keywords"] = decode_keywords(data.get("failure_keywords", []))
        return cls(**data)


def decode_keywords(values: Iterable[str]) -> list[str]:
    result = []
    for value in values:
        if "\\u" in value:
            result.append(value.encode("ascii").decode("unicode_escape"))
        else:
            result.append(value)
    return result


def ensure_default_config() -> None:
    AUTOMATION_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    if not SAFETY_CONFIG_PATH.exists():
        SAFETY_CONFIG_PATH.write_text(
            json.dumps(DEFAULT_SAFETY_CONFIG, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )


def create_logger(name: str = "playwright_safety") -> logging.Logger:
    ensure_default_config()
    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    formatter = logging.Formatter("[%(asctime)s] %(levelname)s %(message)s")
    log_file = LOG_DIR / f"{datetime.now():%Y%m%d}.log"
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger


def random_step_wait(config: SafetyConfig, logger: logging.Logger, label: str = "") -> None:
    seconds = random.uniform(config.step_wait_seconds_min, config.step_wait_seconds_max)
    logger.info("Step wait %.2fs %s", seconds, label)
    time.sleep(seconds)


def scheduled_start_delay(config: SafetyConfig, logger: logging.Logger) -> int:
    minutes = random.randint(config.scheduled_delay_minutes_min, config.scheduled_delay_minutes_max)
    logger.info("Scheduled start random delay: %s minutes", minutes)
    time.sleep(minutes * 60)
    return minutes


def maybe_scheduled_start_delay(config: SafetyConfig, logger: logging.Logger, enabled: bool) -> int:
    if not enabled:
        logger.info("Scheduled random delay skipped for manual run.")
        return 0
    return scheduled_start_delay(config, logger)


def assert_visible_browser(config: SafetyConfig) -> None:
    if config.headless is not False:
        raise SafetyStop("headless=True is not allowed. Browser must run visibly.")


def screenshot_and_stop(page: Page, logger: logging.Logger, reason: str) -> None:
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    path = SCREENSHOT_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_safety_stop.png"
    try:
        page.screenshot(path=str(path), full_page=True)
        logger.error("%s Screenshot: %s", reason, path)
    except Exception as exc:
        logger.error("%s Screenshot failed: %s", reason, exc)
    raise SafetyStop(reason)


def page_contains_any(page: Page, keywords: Iterable[str]) -> str | None:
    url = page.url.lower()
    for keyword in keywords:
        if keyword.lower() in url:
            return keyword
    try:
        text = page.locator("body").inner_text(timeout=3000)
    except PlaywrightTimeoutError:
        return None
    except Exception:
        return None
    for keyword in keywords:
        if keyword.lower() in text.lower():
            return keyword
    return None


def stop_on_verification_or_failure(page: Page, config: SafetyConfig, logger: logging.Logger) -> None:
    verification = page_contains_any(page, config.verification_keywords)
    if verification:
        screenshot_and_stop(page, logger, f"Verification or login page detected: {verification}")
    failure = page_contains_any(page, config.failure_keywords)
    if failure:
        screenshot_and_stop(page, logger, f"Failure page detected: {failure}")


def wait_for_manual_verification(page: Page, config: SafetyConfig, logger: logging.Logger) -> None:
    verification = page_contains_any(page, config.verification_keywords)
    if not verification:
        return
    logger.warning("Verification detected: %s. Waiting for manual completion.", verification)
    input("页面需要验证码/扫码/短信/实名/登录验证。请手动完成后回到这里按 Enter 继续...")
    random_step_wait(config, logger, "after manual verification")
    stop_on_verification_or_failure(page, config, logger)


def click_export_once(page: Page, selector: str, config: SafetyConfig, logger: logging.Logger) -> None:
    if config.max_export_clicks != 1:
        raise SafetyStop("max_export_clicks must stay at 1.")
    random_step_wait(config, logger, "before export click")
    logger.info("Click export button once: %s", selector)
    page.locator(selector).click()


def run_download_with_one_retry(
    action: Callable[[], None],
    wait_for_download: Callable[[int], Path | None],
    config: SafetyConfig,
    logger: logging.Logger,
) -> Path:
    attempts = 1 + config.max_download_retries
    if config.max_download_retries > 1:
        raise SafetyStop("max_download_retries must not exceed 1.")
    for attempt in range(1, attempts + 1):
        logger.info("Download attempt %s/%s", attempt, attempts)
        random_step_wait(config, logger, "before download action")
        action()
        downloaded = wait_for_download(config.download_timeout_seconds)
        if downloaded:
            logger.info("Download succeeded: %s", downloaded)
            return downloaded
        logger.warning("Download did not finish within %s seconds.", config.download_timeout_seconds)
    raise SafetyStop("Download failed after allowed attempts.")


def stop_before_final_issue(page: Page, config: SafetyConfig, logger: logging.Logger) -> None:
    if not config.allow_final_issue:
        logger.warning("Stopped before final tax invoice issue confirmation. allow_final_issue=false.")
        input("已停在确认开具前。请人工确认页面内容；如需开具，请手动操作。按 Enter 后脚本退出...")
        raise SafetyStop("Stopped before final issue confirmation by policy.")
