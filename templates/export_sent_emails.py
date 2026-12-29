#!/usr/bin/env python3
"""匯出 Windows Classic Outlook「寄件備份」歷史信件供個人風格指南整理使用（通用模板）。

設定來源：
  - 預設讀取技能根目錄下的 config.json（亦可透過 --config 指定路徑）。
  - 輸出 UTF-8 JSON 至 references/_raw_export/<category>.json。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client

# Outlook constants
OL_FOLDER_SENT_MAIL = 5
OL_MAIL_CLASS = 43
OL_TO = 1
OL_CC = 2
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

# Japanese Kana (Hiragana, Katakana, Halfwidth Katakana)
JP_KANA_RE = re.compile(r"[\u3040-\u309F\u30A0-\u30FF\uFF65-\uFF9F]")

# Quote / thread separator patterns commonly seen in Classic Outlook replies/forwards
DIVIDER_LINE_PATTERNS = [
    re.compile(r"^_{10,}\s*$"),
    re.compile(
        r"^-{5,}\s*(?:Original Message|原始郵件|元のメッセージ|Forwarded message|轉寄的郵件|転送メッセージ).*$",
        re.IGNORECASE,
    ),
    re.compile(r"^={5,}.*$"),
    re.compile(r"^On .+ wrote:\s*$", re.IGNORECASE),
    re.compile(r"^\d{4}[/-]\d{1,2}[/-]\d{1,2}.+wrote:\s*$", re.IGNORECASE),
    re.compile(r"^20\d{2}年\d{1,2}月\d{1,2}日.+[:：]\s*$"),
]

HEADER_START_PATTERNS = [
    re.compile(r"^(?:From|寄件者|寄件人|差出人)\s*[:：]", re.IGNORECASE),
]

HEADER_CONFIRM_PATTERNS = [
    re.compile(
        r"^(?:Sent|Date|To|Cc|Subject|寄件日期|傳送時間|日期|收件者|副本|主旨|送信日時|日時|宛先|件名)\s*[:：]",
        re.IGNORECASE,
    ),
]


def configure_console_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def load_config(config_path: Path) -> dict[str, Any]:
    if not config_path.is_file():
        raise FileNotFoundError(
            f"找不到設定檔：{config_path}。請先依 config.example.json 建立個人 config.json。"
        )
    return json.loads(config_path.read_text(encoding="utf-8-sig"))


def to_naive_local_dt(value: Any) -> datetime | None:
    """將 pywintypes.datetime 或 datetime 統一轉為無時區本地時間以便比較。"""
    if value is None:
        return None
    try:
        if isinstance(value, datetime):
            if value.tzinfo is not None:
                return value.astimezone().replace(tzinfo=None)
            return value
        return datetime(
            value.year,
            value.month,
            value.day,
            value.hour,
            value.minute,
            value.second,
        )
    except Exception:
        return None


def resolve_recipient_smtp(recipient: Any) -> str:
    """解析收件人真實 SMTP 位址（含 Exchange 內部 X.500 位址轉換）。"""
    try:
        smtp = recipient.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if smtp:
            return str(smtp).strip()
    except Exception:
        pass

    try:
        addr_entry = recipient.AddressEntry
        if addr_entry is not None:
            if getattr(addr_entry, "Type", "") == "EX":
                ex_user = addr_entry.GetExchangeUser()
                if ex_user is not None and ex_user.PrimarySmtpAddress:
                    return str(ex_user.PrimarySmtpAddress).strip()
                ex_dl = addr_entry.GetExchangeDistributionList()
                if ex_dl is not None and ex_dl.PrimarySmtpAddress:
                    return str(ex_dl.PrimarySmtpAddress).strip()
            if getattr(addr_entry, "Address", ""):
                return str(addr_entry.Address).strip()
    except Exception:
        pass

    try:
        return str(getattr(recipient, "Address", "") or "").strip()
    except Exception:
        return ""


def extract_recipients(mail: Any) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """回傳 (to_list, cc_list)，每筆包含 name 與 smtp。"""
    to_list: list[dict[str, str]] = []
    cc_list: list[dict[str, str]] = []

    try:
        recipients = mail.Recipients
        count = recipients.Count
    except Exception:
        return to_list, cc_list

    for idx in range(1, count + 1):
        try:
            rec = recipients.Item(idx)
            rec_type = getattr(rec, "Type", 0)
            name = str(getattr(rec, "Name", "") or "").strip()
            smtp = resolve_recipient_smtp(rec)
            entry = {"name": name, "smtp": smtp}
            if rec_type == OL_TO:
                to_list.append(entry)
            elif rec_type == OL_CC:
                cc_list.append(entry)
        except Exception:
            continue

    return to_list, cc_list


def is_internal_recipient(rec: dict[str, str], internal_keywords: list[str]) -> bool:
    """判斷單一收件人是否符合 config.json 設定的社內／同集團關鍵字或網域。"""
    if not internal_keywords:
        return False
    combined = f"{rec.get('smtp', '')} {rec.get('name', '')}".lower()
    return any(kw in combined for kw in internal_keywords)


def classify_email(
    body_top: str,
    to_list: list[dict[str, str]],
    cc_list: list[dict[str, str]],
    internal_keywords: list[str],
    cat_cfg: dict[str, Any],
) -> str:
    """依 config.json 語言與對象規則進行分類。"""
    default_cat = str(cat_cfg.get("default", "zh") or "zh").strip()
    detect_jp = bool(cat_cfg.get("detect_japanese_kana", True))
    jp_internal = str(cat_cfg.get("japanese_internal", "ja_internal") or "ja_internal").strip()
    jp_external = str(cat_cfg.get("japanese_external", "ja_external") or "ja_external").strip()
    split_default = bool(cat_cfg.get("split_default_by_internal", False))

    all_recipients = to_list + cc_list
    all_internal = bool(all_recipients) and all(
        is_internal_recipient(rec, internal_keywords) for rec in all_recipients
    )

    if detect_jp and JP_KANA_RE.search(body_top):
        return jp_internal if all_internal else jp_external

    if split_default and internal_keywords:
        return f"{default_cat}_internal" if all_internal else f"{default_cat}_external"

    return default_cat


def extract_top_reply(raw_body: str) -> str:
    """截斷歷史引言與轉寄標頭，只保留寄件人自己撰寫的最上方內容。"""
    if not raw_body:
        return ""

    normalized = raw_body.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")
    kept: list[str] = []

    for i, line in enumerate(lines):
        stripped = line.strip()

        if stripped.startswith(">"):
            break

        if any(pat.match(stripped) for pat in DIVIDER_LINE_PATTERNS):
            break

        if any(pat.match(stripped) for pat in HEADER_START_PATTERNS):
            lookahead = lines[i + 1 : i + 6]
            if any(
                any(c_pat.match(next_line.strip()) for c_pat in HEADER_CONFIRM_PATTERNS)
                for next_line in lookahead
            ):
                break

        kept.append(line.rstrip())

    while kept and not kept[0].strip():
        kept.pop(0)
    while kept and not kept[-1].strip():
        kept.pop()

    return "\n".join(kept)


def iter_folders_recursive(folder: Any, parent_path: str = "") -> list[tuple[Any, str]]:
    """遞迴列出資料夾及其所有子資料夾。"""
    name = str(getattr(folder, "Name", "") or "")
    current_path = f"{parent_path}/{name}" if parent_path else name
    result = [(folder, current_path)]

    try:
        subfolders = folder.Folders
        count = subfolders.Count
    except Exception:
        return result

    for idx in range(1, count + 1):
        try:
            sub = subfolders.Item(idx)
            result.extend(iter_folders_recursive(sub, current_path))
        except Exception:
            continue

    return result


def get_expected_categories(cat_cfg: dict[str, Any], internal_keywords: list[str]) -> list[str]:
    default_cat = str(cat_cfg.get("default", "zh") or "zh").strip()
    detect_jp = bool(cat_cfg.get("detect_japanese_kana", True))
    jp_internal = str(cat_cfg.get("japanese_internal", "ja_internal") or "ja_internal").strip()
    jp_external = str(cat_cfg.get("japanese_external", "ja_external") or "ja_external").strip()
    split_default = bool(cat_cfg.get("split_default_by_internal", False))

    cats: list[str] = []
    if split_default and internal_keywords:
        cats.extend([f"{default_cat}_internal", f"{default_cat}_external"])
    else:
        cats.append(default_cat)

    if detect_jp:
        for c in (jp_internal, jp_external):
            if c not in cats:
                cats.append(c)
    return cats


def collect_sent_emails(
    sent_root: Any,
    cutoff: datetime,
    max_per_category: int,
    internal_keywords: list[str],
    cat_cfg: dict[str, Any],
) -> tuple[dict[str, list[dict[str, Any]]], int, int]:
    """掃描寄件備份及子資料夾，收集指定天數內的郵件並分類。"""
    buckets: dict[str, list[dict[str, Any]]] = {
        cat: [] for cat in get_expected_categories(cat_cfg, internal_keywords)
    }
    folders = iter_folders_recursive(sent_root)
    scanned_items = 0

    for folder, folder_path in folders:
        try:
            items = folder.Items
        except Exception:
            continue

        sorted_desc = False
        try:
            items.Sort("[SentOn]", True)
            sorted_desc = True
        except Exception:
            sorted_desc = False

        try:
            item_count = items.Count
        except Exception:
            continue

        for idx in range(1, item_count + 1):
            try:
                item = items.Item(idx)
            except Exception:
                continue

            if getattr(item, "Class", None) != OL_MAIL_CLASS:
                continue

            scanned_items += 1
            sent_dt = to_naive_local_dt(getattr(item, "SentOn", None))
            if sent_dt is None:
                continue

            if sent_dt < cutoff:
                if sorted_desc:
                    break
                continue

            raw_body = str(getattr(item, "Body", "") or "")
            body_top = extract_top_reply(raw_body)
            if not body_top.strip():
                continue

            to_list, cc_list = extract_recipients(item)
            category = classify_email(body_top, to_list, cc_list, internal_keywords, cat_cfg)
            subject = str(getattr(item, "Subject", "") or "").strip()

            buckets.setdefault(category, []).append(
                {
                    "subject": subject,
                    "sent_on": sent_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "folder": folder_path,
                    "to": to_list,
                    "cc": cc_list,
                    "body": body_top,
                    "_sort_key": sent_dt.timestamp(),
                }
            )

    for category, records in buckets.items():
        records.sort(key=lambda r: r["_sort_key"], reverse=True)
        trimmed = records[:max_per_category]
        for rec in trimmed:
            rec.pop("_sort_key", None)
        buckets[category] = trimmed

    return buckets, len(folders), scanned_items


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="依 config.json 匯出 Windows Classic Outlook 寄件備份供整理個人風格指南。"
    )
    parser.add_argument(
        "--config",
        default="",
        help="自訂 config.json 路徑（預設為技能根目錄下的 config.json）",
    )
    return parser.parse_args()


def main() -> int:
    configure_console_encoding()
    args = parse_args()

    skill_dir = Path(__file__).resolve().parent.parent
    config_path = Path(args.config).expanduser().resolve() if args.config else skill_dir / "config.json"

    try:
        cfg = load_config(config_path)
    except Exception as exc:
        print(f"[錯誤] 讀取設定檔失敗：{exc}", file=sys.stderr)
        return 1

    days_back = int(cfg.get("days_back", 180))
    max_per_category = int(cfg.get("max_export_per_category", 60))
    internal_keywords = [
        str(x).strip().lower() for x in (cfg.get("internal_domains") or []) if str(x).strip()
    ]
    cat_cfg = cfg.get("categories") or {}

    output_dir = skill_dir / "references" / "_raw_export"
    output_dir.mkdir(parents=True, exist_ok=True)
    cutoff = datetime.now() - timedelta(days=days_back)

    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        sent_folder = namespace.GetDefaultFolder(OL_FOLDER_SENT_MAIL)

        buckets, folder_count, scanned_count = collect_sent_emails(
            sent_folder, cutoff, max_per_category, internal_keywords, cat_cfg
        )
    except Exception as exc:
        print(f"[錯誤] 連線 Classic Outlook 或讀取寄件備份失敗：{exc}", file=sys.stderr)
        return 1
    finally:
        pythoncom.CoUninitialize()

    print(
        f"已掃描資料夾數：{folder_count}，已檢查郵件數：{scanned_count}"
        f"（近 {days_back} 天起算：{cutoff:%Y-%m-%d %H:%M:%S}）"
    )
    print("-" * 60)

    for category, records in buckets.items():
        out_path = output_dir / f"{category}.json"
        with out_path.open("w", encoding="utf-8") as fp:
            json.dump(records, fp, ensure_ascii=False, indent=2)
        print(f"[{category}] 匯出 {len(records)} 筆 -> {out_path}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
