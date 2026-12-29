#!/usr/bin/env python3
"""以 Outlook GetTable() 高速搜尋最新對應信件並開啟「全部回覆」視窗（通用模板）。

功能特色：
  - 全部個人設定（Excel 追蹤表、欄位、AI 標記、字型）由 config.json 驅動。
  - 支援「Excel 追蹤表模式（--item + --col）」與「直接主旨模式（--subject）」。
  - 採用 Outlook GetTable() + GetArray(2000) 輕量掃描，只於最後呼叫一次 GetItemFromID()。
  - 支援多組 --attach 附加檔案與 --fallback-new（查無既有信串時改開新信草稿）。

安全規範：
  - 永遠僅呼叫 .Display() 開啟編輯視窗供人工確認，絕對禁止自動寄出（禁止呼叫 Send 方法）。
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import sys
import time
import unicodedata
import winreg
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string
import pythoncom
import win32com.client

# Outlook constants
OL_FOLDER_INBOX = 6
OL_MAIL_ITEM = 0
OL_FORMAT_HTML = 2
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

# Strip leading RE / FW / 回覆 / 轉寄 / 返信 / 転送 prefixes (supports repeated prefixes & fullwidth colon)
SUBJECT_PREFIX_RE = re.compile(
    r"^(?:\s*(?:RE|FW|FWD|回覆|轉寄|返信|転送)(?:\[\d+\])?\s*[:：]\s*)+",
    re.IGNORECASE,
)
WHITESPACE_RE = re.compile(r"[\s\u3000]+")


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


def ensure_ai_footer(body_text: str, ai_footer: str) -> str:
    """若 config.json 有設定 ai_footer，防呆確保內文最末尾（落款下方空一行）固定包含該標記。"""
    cleaned = body_text.replace("\r\n", "\n").replace("\r", "\n").rstrip()
    tag = (ai_footer or "").strip()
    if not tag:
        return cleaned
    if not cleaned:
        return tag

    lines = cleaned.split("\n")
    if lines[-1].strip() == tag:
        body_part = "\n".join(lines[:-1]).rstrip()
        return f"{body_part}\n\n{tag}" if body_part else tag

    if tag in cleaned:
        return cleaned

    return f"{cleaned}\n\n{tag}"


def get_desktop_candidates() -> list[Path]:
    """取得目前使用者的桌面路徑清單（含 OneDrive 重新導向桌面與預設 Desktop）。"""
    candidates: list[Path] = []

    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
        ) as key:
            raw_desktop, _ = winreg.QueryValueEx(key, "Desktop")
            expanded = Path(os.path.expandvars(str(raw_desktop)))
            if expanded.exists():
                candidates.append(expanded)
    except Exception:
        pass

    default_desktop = Path.home() / "Desktop"
    if default_desktop.exists() and default_desktop not in candidates:
        candidates.append(default_desktop)

    return candidates


def find_tracking_excel(excel_cfg: dict[str, Any]) -> Path:
    """依 config.json 設定尋找案件追蹤 Excel 檔案。"""
    location = str(excel_cfg.get("location", "desktop") or "desktop").strip().lower()
    custom_path = str(excel_cfg.get("custom_path", "") or "").strip()

    if location == "custom" and custom_path:
        p = Path(os.path.expandvars(custom_path)).expanduser()
        if p.is_file():
            return p
        raise FileNotFoundError(f"找不到自訂路徑的追蹤 Excel：{p}")

    basename = str(excel_cfg.get("basename", "") or "").strip()
    if not basename:
        raise ValueError("config.json 的 excel_tracker.basename 不可為空白。")

    extensions = [str(e).strip() for e in (excel_cfg.get("extensions") or [".xlsx", ".xlsm"]) if str(e).strip()]
    found: list[Path] = []
    for desktop in get_desktop_candidates():
        for ext in extensions:
            ext_norm = ext if ext.startswith(".") else f".{ext}"
            candidate = desktop / f"{basename}{ext_norm}"
            if candidate.is_file():
                found.append(candidate)

    if not found:
        searched = ", ".join(str(d) for d in get_desktop_candidates()) or str(Path.home() / "Desktop")
        exts_text = " / ".join(extensions)
        raise FileNotFoundError(f"在桌面（{searched}）找不到「{basename}」（支援：{exts_text}）。")

    found.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return found[0]


def clean_cell_value(value: Any, skip_values_upper: set[str]) -> str | None:
    """清洗儲存格值，自動跳過空白與 config.json 設定的無效值（如 0、#N/A）。"""
    if value is None:
        return None
    if isinstance(value, (int, float)) and value == 0 and ("0" in skip_values_upper or "0.0" in skip_values_upper):
        return None

    text = str(value).strip()
    if not text:
        return None
    if text.upper() in skip_values_upper:
        return None
    return text


def normalize_subject(text: str) -> str:
    """去除 RE/FW/回覆/轉寄/返信/転送 前綴，統一全形／半形符號與括號，並壓縮空白與換行。"""
    if not text:
        return ""
    cleaned = unicodedata.normalize("NFKC", text)
    cleaned = cleaned.replace("【", "[").replace("】", "]").replace("《", "[").replace("》", "]")
    cleaned = WHITESPACE_RE.sub(" ", cleaned).strip()
    cleaned = SUBJECT_PREFIX_RE.sub("", cleaned)
    cleaned = WHITESPACE_RE.sub(" ", cleaned).strip()
    return cleaned


def strip_all_spaces(text: str) -> str:
    return WHITESPACE_RE.sub("", text)


def lookup_excel_target(
    excel_path: Path, excel_cfg: dict[str, Any], item_keyword: str, col_letter: str
) -> tuple[str, str, int]:
    """依 config.json 規格讀取追蹤 Excel，找出指定欄位的有效信件主旨。"""
    sheet_name = str(excel_cfg.get("sheet_name", "Sheet1") or "Sheet1").strip()
    start_row = int(excel_cfg.get("start_row", 3))
    item_col_letter = str(excel_cfg.get("item_column", "A") or "A").strip().upper()
    skip_values_upper = {
        str(v).strip().upper() for v in (excel_cfg.get("skip_values") or ["0", "0.0", "#N/A"]) if str(v).strip()
    }

    item_col_idx = column_index_from_string(item_col_letter)
    target_col_idx = column_index_from_string(col_letter.upper())
    max_col = max(item_col_idx, target_col_idx)

    kw_norm = WHITESPACE_RE.sub(" ", item_keyword).strip().lower()
    if not kw_norm:
        raise ValueError("--item 關鍵字不可為空白。")

    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(
                f"Excel 檔 {excel_path.name} 中找不到工作表「{sheet_name}」（現有：{wb.sheetnames}）。"
            )
        ws = wb[sheet_name]

        exact_matches: list[tuple[str, str, int]] = []
        partial_matches: list[tuple[str, str, int]] = []
        matched_but_empty_target: list[tuple[str, int, Any]] = []

        for row_num, row in enumerate(
            ws.iter_rows(min_row=start_row, max_col=max_col, values_only=True),
            start=start_row,
        ):
            raw_item = row[item_col_idx - 1] if len(row) >= item_col_idx else None
            raw_target = row[target_col_idx - 1] if len(row) >= target_col_idx else None

            item_name = clean_cell_value(raw_item, skip_values_upper)
            if not item_name:
                continue

            item_norm = WHITESPACE_RE.sub(" ", item_name).strip().lower()
            is_exact = item_norm == kw_norm
            is_partial = kw_norm in item_norm

            if not is_exact and not is_partial:
                continue

            target_val = clean_cell_value(raw_target, skip_values_upper)
            if not target_val:
                matched_but_empty_target.append((item_name, row_num, raw_target))
                continue

            record = (item_name, target_val, row_num)
            if is_exact:
                exact_matches.append(record)
            else:
                partial_matches.append(record)
    finally:
        wb.close()

    candidates = exact_matches if exact_matches else partial_matches
    if not candidates:
        if matched_but_empty_target:
            details = "; ".join(
                f"第 {r} 列「{name}」的 {col_letter} 欄為無效/空白值 ({val!r})"
                for name, r, val in matched_but_empty_target
            )
            raise LookupError(f"在 Excel 找到項目「{item_keyword}」，但 {col_letter} 欄無有效信件主旨：{details}")
        raise LookupError(f"在 Excel「{sheet_name}」{item_col_letter} 欄找不到符合「{item_keyword}」的項目。")

    unique_targets = {normalize_subject(t).lower(): (name, t, r) for name, t, r in candidates}
    if len(unique_targets) > 1:
        listing = "\n".join(
            f"  - 第 {r} 列 | {item_col_letter} 欄：{name} | {col_letter} 欄：{t}" for name, t, r in candidates
        )
        raise LookupError(
            f"關鍵字「{item_keyword}」在 Excel 符合多筆不同項目的 {col_letter} 欄，請提供更精確的名稱：\n{listing}"
        )

    return candidates[0]


def to_naive_local_dt(value: Any) -> datetime | None:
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


def get_sender_display(mail: Any) -> str:
    """取得寄件者名稱與 SMTP 位址。"""
    sender_name = str(getattr(mail, "SenderName", "") or "").strip()
    sender_email = ""

    try:
        sender_type = str(getattr(mail, "SenderEmailType", "") or "").upper()
        if sender_type == "EX":
            sender_entry = getattr(mail, "Sender", None)
            if sender_entry is not None:
                try:
                    smtp = sender_entry.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
                    if smtp:
                        sender_email = str(smtp).strip()
                except Exception:
                    pass
                if not sender_email:
                    ex_user = sender_entry.GetExchangeUser()
                    if ex_user is not None and ex_user.PrimarySmtpAddress:
                        sender_email = str(ex_user.PrimarySmtpAddress).strip()
        if not sender_email:
            sender_email = str(getattr(mail, "SenderEmailAddress", "") or "").strip()
    except Exception:
        sender_email = str(getattr(mail, "SenderEmailAddress", "") or "").strip()

    if sender_name and sender_email and sender_name.lower() != sender_email.lower():
        return f"{sender_name} <{sender_email}>"
    return sender_name or sender_email or "(未知寄件者)"


def iter_folders_recursive(folder: Any, parent_path: str = "") -> list[tuple[Any, str]]:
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


def find_latest_matching_email(
    namespace: Any, inbox_root: Any, target_subject_raw: str
) -> tuple[Any | None, str, datetime | None, int, int, float]:
    """以 Outlook GetTable() + GetArray(2000) 輕量遞迴掃描收件匣及所有子資料夾，最後僅載入最新一封郵件。"""
    t0 = time.perf_counter()
    target_norm = normalize_subject(target_subject_raw).lower()
    target_nospace = strip_all_spaces(target_norm)

    folders = iter_folders_recursive(inbox_root)
    scanned_count = 0

    # 分層比對：Tier 1 完全相符 -> Tier 2 去空白完全相符 -> Tier 3 包含比對
    # 只紀錄輕量中繼資料：(received_dt, entry_id, store_id, folder_path)
    best_by_tier: dict[int, tuple[datetime, str, str, str]] = {}

    for folder, folder_path in folders:
        store_id = str(getattr(folder, "StoreID", "") or "")
        try:
            table = folder.GetTable()
            table.Columns.RemoveAll()
            table.Columns.Add("EntryID")
            table.Columns.Add("Subject")
            table.Columns.Add("MessageClass")
            table.Columns.Add("ReceivedTime")
        except Exception:
            continue

        while True:
            try:
                if table.EndOfTable:
                    break
                rows = table.GetArray(2000)
            except Exception:
                break

            if not rows:
                break

            for row in rows:
                if len(row) < 4:
                    continue

                entry_id, raw_subj, raw_msg_class, raw_recv = row[0], row[1], row[2], row[3]

                # 以 MessageClass 開頭為 IPM.Note 過濾一般郵件
                msg_class = str(raw_msg_class or "").strip()
                if not msg_class.upper().startswith("IPM.NOTE"):
                    continue

                scanned_count += 1
                subj_norm = normalize_subject(str(raw_subj or "")).lower()
                if not subj_norm:
                    continue

                tier: int | None = None
                if subj_norm == target_norm:
                    tier = 1
                elif target_nospace and strip_all_spaces(subj_norm) == target_nospace:
                    tier = 2
                elif target_norm and target_norm in subj_norm:
                    tier = 3

                if tier is None:
                    continue

                entry_id_str = str(entry_id or "").strip()
                if not entry_id_str:
                    continue

                received_dt = to_naive_local_dt(raw_recv) or datetime.min
                prev = best_by_tier.get(tier)
                if prev is None or received_dt > prev[0]:
                    best_by_tier[tier] = (received_dt, entry_id_str, store_id, folder_path)

    elapsed = time.perf_counter() - t0

    for tier in (1, 2, 3):
        if tier in best_by_tier:
            _, best_entry_id, best_store_id, fpath = best_by_tier[tier]
            if best_store_id:
                mail = namespace.GetItemFromID(best_entry_id, best_store_id)
            else:
                mail = namespace.GetItemFromID(best_entry_id)
            mail_recv_dt = to_naive_local_dt(getattr(mail, "ReceivedTime", None)) or best_by_tier[tier][0]
            return mail, fpath, mail_recv_dt, len(folders), scanned_count, elapsed

    return None, "", None, len(folders), scanned_count, elapsed


def plain_text_to_html_block(text: str, fmt_cfg: dict[str, Any]) -> str:
    """將純文字內文轉成保留換行與空白的 HTML 區塊。"""
    font_family = str(
        fmt_cfg.get("font_family", "'Meiryo', 'Microsoft JhengHei', 'Segoe UI Emoji', sans-serif")
    )
    font_size = str(fmt_cfg.get("font_size", "10.5pt"))
    line_height = str(fmt_cfg.get("line_height", "1.5"))

    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    escaped = html.escape(normalized)
    html_lines = [line.replace("  ", "&nbsp;&nbsp;") for line in escaped.split("\n")]
    joined = "<br>\n".join(html_lines)
    return (
        f'<div style="font-family: {font_family}; font-size: {font_size}; line-height: {line_height};">'
        f"{joined}"
        "</div><br>\n"
    )


def insert_html_at_body_top(existing_html: str, prepend_html: str) -> str:
    """將 HTML 內容插入 <body> 最上方，保留下方歷史引用。"""
    match = re.search(r"(<body\b[^>]*>)", existing_html, flags=re.IGNORECASE)
    if match:
        pos = match.end()
        return existing_html[:pos] + "\n" + prepend_html + existing_html[pos:]
    return prepend_html + existing_html


def resolve_attachments(attach_args: list[str] | None) -> list[Path]:
    paths: list[Path] = []
    for raw in attach_args or []:
        p = Path(raw).expanduser().resolve()
        if not p.is_file():
            raise FileNotFoundError(f"找不到指定的附檔：{p}")
        paths.append(p)
    return paths


def open_fallback_new_draft(
    outlook: Any,
    to_str: str,
    cc_str: str,
    subject: str,
    body_text: str,
    attachments: list[Path],
    fmt_cfg: dict[str, Any],
) -> None:
    """找不到既有信件時，以 CreateItem(0) 建立新信草稿並僅呼叫 .Display()（絕不寄出）。"""
    keep_sig = bool(fmt_cfg.get("keep_outlook_signature", False))
    mail = outlook.CreateItem(OL_MAIL_ITEM)
    if to_str:
        mail.To = to_str
    if cc_str:
        mail.CC = cc_str
    if subject:
        mail.Subject = subject
    mail.BodyFormat = OL_FORMAT_HTML

    prepend_html = plain_text_to_html_block(body_text, fmt_cfg)
    if keep_sig:
        mail.Display()
        current_html = str(getattr(mail, "HTMLBody", "") or "")
        mail.HTMLBody = insert_html_at_body_top(current_html, prepend_html)
    else:
        mail.HTMLBody = f"<html><body>\n{prepend_html}</body></html>"

    for att_path in attachments:
        mail.Attachments.Add(str(att_path))

    if not keep_sig:
        mail.Display()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="以 GetTable() 在 Classic Outlook 開啟「全部回覆」視窗（僅顯示，絕不寄出）。"
    )
    parser.add_argument("--config", default="", help="自訂 config.json 路徑（預設讀取技能根目錄下的 config.json）")
    parser.add_argument("--item", default="", help="Excel 追蹤表項目名稱關鍵字（需搭配 --col）")
    parser.add_argument("--col", default="", help="Excel 追蹤表目標欄位代號（依 config.json 設定，例如 G 或 H）")
    parser.add_argument(
        "--subject",
        default="",
        help="直接指定搜尋之信件主旨關鍵字（不使用 Excel 時，或搭配 --fallback-new 自訂新信主旨）",
    )
    parser.add_argument("--body-file", required=True, help="UTF-8 回覆內文文字檔路徑")
    parser.add_argument(
        "--attach",
        action="append",
        default=[],
        help="附加檔案路徑（可重複傳入多個 --attach）",
    )
    parser.add_argument(
        "--fallback-new",
        action="store_true",
        help="若收件匣找不到既有信件，直接改以 CreateItem(0) 開啟新信草稿視窗（僅顯示，絕不寄出）",
    )
    parser.add_argument("--to", default="", help="搭配 --fallback-new 使用之收件人（分號分隔）")
    parser.add_argument("--cc", default="", help="搭配 --fallback-new 使用之副本收件人（分號分隔）")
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

    body_path = Path(args.body_file)
    if not body_path.is_file():
        print(f"[錯誤] 找不到內文檔案：{body_path}", file=sys.stderr)
        return 1

    raw_body_text = body_path.read_text(encoding="utf-8-sig")
    if not raw_body_text.strip():
        print(f"[錯誤] 內文檔案為空：{body_path}", file=sys.stderr)
        return 1

    fmt_cfg = cfg.get("formatting") or {}
    ai_footer = str(fmt_cfg.get("ai_footer", "") or "").strip()
    body_text = ensure_ai_footer(raw_body_text, ai_footer)

    try:
        attachments = resolve_attachments(args.attach)
    except Exception as exc:
        print(f"[錯誤] {exc}", file=sys.stderr)
        return 1

    excel_cfg = cfg.get("excel_tracker") or {}
    excel_enabled = bool(excel_cfg.get("enabled", True))
    target_subject_raw = ""

    if args.item:
        if not excel_enabled:
            print("[錯誤] config.json 已停用 excel_tracker，請改用 --subject 直接指定主旨關鍵字。", file=sys.stderr)
            return 1
        col_letter = args.col.strip().upper()
        if not col_letter:
            print("[錯誤] 使用 --item 時必須一併指定 --col 欄位代號。", file=sys.stderr)
            return 1
        target_columns = {
            str(k).strip().upper(): str(v).strip()
            for k, v in (excel_cfg.get("target_columns") or {}).items()
        }
        if target_columns and col_letter not in target_columns:
            allowed = ", ".join(f"{k}({v})" for k, v in target_columns.items())
            print(f"[錯誤] --col '{col_letter}' 不在 config.json 允許欄位中（允許：{allowed}）。", file=sys.stderr)
            return 1
        try:
            excel_path = find_tracking_excel(excel_cfg)
            item_name, target_subject_raw, row_num = lookup_excel_target(
                excel_path, excel_cfg, args.item, col_letter
            )
        except Exception as exc:
            print(f"[錯誤] 讀取追蹤 Excel 失敗：{exc}", file=sys.stderr)
            return 1

        col_label = target_columns.get(col_letter, col_letter)
        print(f"Excel 檔案：{excel_path}")
        print(f"命中列次：第 {row_num} 列 | 項目：{item_name} | {col_letter} 欄（{col_label}）：{target_subject_raw}")
    elif args.subject.strip():
        target_subject_raw = args.subject.strip()
        print(f"直接搜尋主旨關鍵字：{target_subject_raw}")
    else:
        print("[錯誤] 請提供「--item 與 --col」（Excel 模式）或「--subject」（直接主旨模式）。", file=sys.stderr)
        return 1

    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        inbox_folder = namespace.GetDefaultFolder(OL_FOLDER_INBOX)

        target_mail, folder_path, received_dt, folder_count, scanned_count, elapsed = find_latest_matching_email(
            namespace, inbox_folder, target_subject_raw
        )

        if target_mail is None:
            if args.fallback_new:
                new_subject = args.subject.strip() or normalize_subject(target_subject_raw)
                open_fallback_new_draft(
                    outlook, args.to.strip(), args.cc.strip(), new_subject, body_text, attachments, fmt_cfg
                )
                print("-" * 60)
                print(
                    f"[查無既有信件 -> 已改開新信草稿] 已透過 GetTable() 掃描收件匣 {folder_count} 個資料夾、"
                    f"{scanned_count} 封郵件（耗時 {elapsed:.2f} 秒），"
                    "未找到相符信串，已直接開啟新信草稿視窗（僅顯示供人工確認，未寄出）："
                )
                print(f"  收件人：{args.to.strip() or '(待填入)'}")
                if args.cc.strip():
                    print(f"  副本　：{args.cc.strip()}")
                print(f"  主旨　：{new_subject}")
                print(f"  附檔數：{len(attachments)}")
                for att in attachments:
                    print(f"    - {att.name}")
                if ai_footer:
                    print(f"  AI標記：已確認包含 {ai_footer}")
                return 0

            print(
                f"[找不到信件] 已透過 GetTable() 遞迴掃描收件匣共 {folder_count} 個資料夾、{scanned_count} 封郵件"
                f"（耗時 {elapsed:.2f} 秒），找不到與主旨「{normalize_subject(target_subject_raw)}」相符的信件。"
                "（可改用 new_outlook_email.py 或加上 --fallback-new 直接開啟新信草稿）",
                file=sys.stderr,
            )
            return 2

        found_subject = str(getattr(target_mail, "Subject", "") or "").strip()
        found_sender = get_sender_display(target_mail)
        found_received = (
            received_dt.strftime("%Y-%m-%d %H:%M:%S")
            if received_dt and received_dt != datetime.min
            else "(未知時間)"
        )

        # 建立全部回覆視窗並先 .Display()，將內文插入 <body> 最上方，停在編輯視窗絕不寄出
        reply = target_mail.ReplyAll()
        reply.Display()

        if getattr(reply, "BodyFormat", OL_FORMAT_HTML) != OL_FORMAT_HTML:
            reply.BodyFormat = OL_FORMAT_HTML

        prepend_html = plain_text_to_html_block(body_text, fmt_cfg)
        current_html = str(getattr(reply, "HTMLBody", "") or "")
        reply.HTMLBody = insert_html_at_body_top(current_html, prepend_html)

        for att_path in attachments:
            reply.Attachments.Add(str(att_path))

        print("-" * 60)
        print(
            f"已開啟「全部回覆」視窗（僅顯示供人工確認，未寄出｜"
            f"掃描 {folder_count} 資料夾 / {scanned_count} 封郵件，耗時 {elapsed:.2f} 秒）："
        )
        print(f"  信件主旨：{found_subject}")
        print(f"  寄件者　：{found_sender}")
        print(f"  接收時間：{found_received}")
        print(f"  所在資料夾：{folder_path}")
        if ai_footer:
            print(f"  AI標記　：已確認包含 {ai_footer}")
        if attachments:
            print(f"  附加檔案：{len(attachments)} 筆")
            for att in attachments:
                print(f"    - {att.name}")
        return 0
    except Exception as exc:
        print(f"[錯誤] 操作 Classic Outlook 失敗：{exc}", file=sys.stderr)
        return 1
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
