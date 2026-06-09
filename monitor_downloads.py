# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd


def u(text: str) -> str:
    return text.encode("ascii").decode("unicode_escape")


BASE_DIR = Path(r"D:\AI-Codex\invoice_auto")
WATCH_DIR = Path("D:/" + u(r"00#\u6536\u96c6\u7bb1"))
TARGET_DIR = BASE_DIR / "input" / "taobao_export"
LOG_FILE = BASE_DIR / "download_monitor.log"
PID_FILE = BASE_DIR / "download_monitor.pid"
MAIN_SCRIPT = BASE_DIR / "main.py"

GOOD_SUFFIXES = {".csv", ".xlsx", ".xls"}
BAD_SUFFIXES = {".tmp", ".crdownload", ".part"}
KEYWORD = "invoice_taxBureauInvoiceInfo"

HEADER_GROUPS = [
    (u(r"\u53d1\u7968\u6d41\u6c34\u53f7"), u(r"\u6d41\u6c34\u53f7"), u(r"\u8ba2\u5355\u53f7")),
    (u(r"\u8d2d\u4e70\u65b9\u540d\u79f0"), u(r"\u8d2d\u65b9\u540d\u79f0"), u(r"\u53d1\u7968\u62ac\u5934")),
    (u(r"\u91d1\u989d"), u(r"\u4ef7\u7a0e\u5408\u8ba1"), u(r"\u5f00\u7968\u91d1\u989d")),
    (u(r"\u5546\u54c1\u7f16\u7801"), u(r"\u7a0e\u6536\u5206\u7c7b\u7f16\u7801"), u(r"\u5546\u54c1\u548c\u670d\u52a1\u7a0e\u6536\u7f16\u7801")),
]


def log(message: str) -> None:
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    encoding = getattr(sys.stdout, "encoding", None) or "utf-8"
    print(line.encode(encoding, errors="replace").decode(encoding), flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as file:
        file.write(line + "\n")


def is_candidate(path: Path) -> bool:
    return (
        path.is_file()
        and path.suffix.lower() in GOOD_SUFFIXES
        and path.suffix.lower() not in BAD_SUFFIXES
        and not path.name.startswith("~$")
    )


def is_file_stable(path: Path, checks: int = 3, interval: float = 1.0) -> bool:
    last_size = -1
    for _ in range(checks):
        if not path.exists():
            return False
        size = path.stat().st_size
        if size == 0:
            return False
        if last_size != -1 and size != last_size:
            last_size = size
            time.sleep(interval)
            continue
        last_size = size
        time.sleep(interval)
    return path.exists() and path.stat().st_size == last_size


def read_headers(path: Path) -> list[str]:
    if path.suffix.lower() == ".csv":
        last_error: Exception | None = None
        for encoding in ("utf-8-sig", "gbk", "gb18030"):
            try:
                df = pd.read_csv(path, encoding=encoding, dtype=str, keep_default_na=False, nrows=5)
                return [str(column).strip() for column in df.columns]
            except UnicodeDecodeError as exc:
                last_error = exc
            except Exception as exc:
                last_error = exc
        raise last_error or ValueError("csv read failed")
    df = pd.read_excel(path, dtype=str, keep_default_na=False, nrows=5)
    return [str(column).strip() for column in df.columns]


def looks_like_taobao_invoice(path: Path) -> bool:
    if KEYWORD.lower() in path.name.lower():
        return True
    try:
        headers = " ".join(read_headers(path)).replace(" ", "").replace("\n", "")
    except Exception as exc:
        log(u(r"\u8df3\u8fc7\u65e0\u6cd5\u8bfb\u53d6\u8868\u5934\u7684\u6587\u4ef6\uff1a") + f"{path}; {type(exc).__name__}: {exc}")
        return False
    matched_groups = 0
    for aliases in HEADER_GROUPS:
        if any(alias in headers for alias in aliases):
            matched_groups += 1
    return matched_groups >= 3


def unique_target(path: Path) -> Path:
    target = TARGET_DIR / path.name
    if not target.exists():
        return target
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return TARGET_DIR / f"{path.stem}_{stamp}{path.suffix}"


def move_file(path: Path) -> None:
    target = unique_target(path)
    shutil.move(str(path), str(target))
    log(u(r"\u5df2\u79fb\u52a8\u6dd8\u5b9d\u5f00\u7968\u6570\u636e\uff1a") + f"{path} -> {target}")
    run_invoice_job(target)


def run_invoice_job(trigger_file: Path) -> None:
    log(u(r"\u5f00\u59cb\u81ea\u52a8\u751f\u6210\u7a0e\u5c40\u6a21\u677f\uff0c\u89e6\u53d1\u6587\u4ef6\uff1a") + str(trigger_file))
    env = os.environ.copy()
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    result = subprocess.run(
        [sys.executable, str(MAIN_SCRIPT)],
        cwd=str(BASE_DIR),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=300,
    )
    if result.stdout.strip():
        log(u(r"\u751f\u6210\u811a\u672c\u8f93\u51fa\uff1a") + "\n" + result.stdout.strip())
    if result.stderr.strip():
        log(u(r"\u751f\u6210\u811a\u672c\u8b66\u544a\u6216\u9519\u8bef\uff1a") + "\n" + result.stderr.strip())
    if result.returncode == 0:
        log(u(r"\u81ea\u52a8\u751f\u6210\u5b8c\u6210\u3002"))
    else:
        log(u(r"\u81ea\u52a8\u751f\u6210\u5931\u8d25\uff0c\u9000\u51fa\u7801\uff1a") + str(result.returncode))


def file_signature(path: Path) -> tuple[int, int]:
    stat = path.stat()
    return (stat.st_size, stat.st_mtime_ns)


def scan_once(seen: dict[Path, tuple[int, int]]) -> None:
    for path in WATCH_DIR.iterdir():
        if not is_candidate(path):
            continue
        signature = file_signature(path)
        if seen.get(path) == signature:
            continue
        if not is_file_stable(path):
            continue
        signature = file_signature(path)
        seen[path] = signature
        if looks_like_taobao_invoice(path):
            move_file(path)
            seen.pop(path, None)
        else:
            log(u(r"\u4fdd\u7559\u975e\u6dd8\u5b9d\u5f00\u7968\u6570\u636e\u6587\u4ef6\uff1a") + str(path))


def main() -> None:
    WATCH_DIR.mkdir(parents=True, exist_ok=True)
    TARGET_DIR.mkdir(parents=True, exist_ok=True)
    PID_FILE.write_text(str(os.getpid()), encoding="utf-8")
    log(u(r"\u5f00\u59cb\u76d1\u542c\uff1a") + str(WATCH_DIR))
    log(u(r"\u6dd8\u5b9d\u5f00\u7968\u6570\u636e\u76ee\u6807\u6587\u4ef6\u5939\uff1a") + str(TARGET_DIR))
    seen: dict[Path, tuple[int, int]] = {
        path: file_signature(path)
        for path in WATCH_DIR.iterdir()
        if is_candidate(path)
    }
    try:
        while True:
            scan_once(seen)
            time.sleep(2)
    finally:
        try:
            PID_FILE.unlink()
        except FileNotFoundError:
            pass


if __name__ == "__main__":
    main()
