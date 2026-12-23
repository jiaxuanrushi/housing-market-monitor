# -*- coding: utf-8 -*-
"""
etl/common.py
公共工具：路径解析、配置加载、HTTP 会话（重试）、原始页快照、采集日志。
"""
from __future__ import annotations

import hashlib
import json
import time
from datetime import datetime
from pathlib import Path

import requests
import yaml
from bs4 import BeautifulSoup

MODULE_DIR = Path(__file__).resolve().parents[1]   # 10_City_Monitor/
PROJECT_ROOT = MODULE_DIR.parent

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept-Language": "zh-CN,zh;q=0.9",
}

_SESSION = requests.Session()
_SESSION.headers.update(HEADERS)


def load_yaml(path: str | Path) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def load_sources(config_path: str | Path | None = None) -> dict:
    p = Path(config_path) if config_path else MODULE_DIR / "config" / "sources.yaml"
    return load_yaml(p)


def rel(path_str: str, base: Path | None = None) -> Path:
    """把 sources.yaml 里的相对路径解析为绝对路径（默认相对 10_City_Monitor/）。"""
    base = base or MODULE_DIR
    p = Path(path_str)
    return p if p.is_absolute() else (base / p).resolve()


def fetch(url: str, timeout: int = 30, retries: int = 3, backoff: float = 2.0) -> requests.Response:
    """GET，带指数退避重试；返回 response（调用方自行设置 encoding）。"""
    last = None
    for i in range(retries):
        try:
            r = _SESSION.get(url, timeout=timeout)
            if r.status_code == 200:
                return r
            last = RuntimeError(f"HTTP {r.status_code}: {url}")
        except Exception as e:  # noqa: BLE001
            last = e
        time.sleep(backoff * (i + 1))
    raise last  # type: ignore[misc]


def soup_of(html: str) -> BeautifulSoup:
    return BeautifulSoup(html, "lxml")


def snapshot(html: str, path: Path) -> str:
    """保存原始网页快照，返回 sha256 前 12 位。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    if isinstance(html, str):
        data = html.encode("utf-8")
    else:
        data = html
    path.write_bytes(data)
    return hashlib.sha256(data).hexdigest()[:12]


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class SourceLog:
    """采集日志：追加写 data/raw/collect_log.jsonl，并由仓库脚本写入 data_source_log 表。"""

    def __init__(self, path: Path | None = None):
        self.path = path or MODULE_DIR / "data" / "raw" / "collect_log.jsonl"
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.entries: list[dict] = []

    def add(self, dataset: str, period: str, url: str, status: str, rows: int = 0, note: str = ""):
        e = {"dataset": dataset, "period": period, "url": url, "status": status,
             "rows": rows, "note": note, "fetched_at": now_str()}
        self.entries.append(e)
        with open(self.path, "a", encoding="utf-8") as f:
            f.write(json.dumps(e, ensure_ascii=False) + "\n")
        return e


def clean_text(s: str) -> str:
    """去空白（含全角空格）并做常见全角符号归一。"""
    if s is None:
        return ""
    s = s.replace("\u3000", "").replace("\xa0", "")
    s = "".join(s.split())
    return s


def to_float(s: str):
    """把 '1,234.5'、'−14.6'、'—' 等文本转 float；无效返回 None。"""
    if s is None:
        return None
    t = str(s).strip().replace(",", "").replace("，", "")
    t = t.replace("−", "-").replace("–", "-").replace("—", "-").replace("－", "-")
    if t in ("", "-", "…", "...", "—"):
        return None
    try:
        return float(t)
    except ValueError:
        return None