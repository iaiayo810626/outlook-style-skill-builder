#!/usr/bin/env python3
"""透過 Windows Classic Outlook 建立全新郵件草稿視窗（CreateItem(0) + .Display()，通用模板）。

功能特色：
  - 全部個人設定（社內網域、字型、簽名保留選項、AI 編輯標記）由 config.json 驅動。
  - 支援多組 --to、--cc、--attach，並可非阻塞從寄件備份自動解析聯絡人信箱。

安全規範：
  - 永遠僅呼叫 .Display() 開啟編輯視窗供人工確認，絕對禁止自動寄出（禁止呼叫 Send 方法）。
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client

# Outlook constants
OL_MAIL_ITEM = 0
OL_FOLDER_SENT_MAIL = 5
OL_MAIL_CLASS = 43
OL_FORMAT_HTML = 2
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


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
    match = re.search(r"(<body\b[^>]*>)", existing_html, flags=re.IGNORECASE)
    if match:
        pos = match.end()
        return existing_html[:pos] + "\n" + prepend_html + existing_html[pos:]
    return prepend_html + existing_html


def split_recipients(raw_values: list[str] | None) -> list[str]:
    result: list[str] = []
    for item in raw_values or []:
        for part in re.split(r"[;,]+", item):
            token = part.strip()
            if token:
                result.append(token)
    return result


def lookup_smtp_from_sent(namespace: Any, keyword: str, max_scan: int = 300) -> list[tuple[str, str]]:
    """非阻塞式從寄件備份最近郵件中搜尋聯絡人名稱對應的 SMTP 位址（避免通訊錄彈窗卡住）。"""
    kw = keyword.strip().lower()
    if not kw:
        return []

    matches: dict[str, tuple[str, str]] = {}
    try:
        sent = namespace.GetDefaultFolder(OL_FOLDER_SENT_MAIL)
        items = sent.Items
        try:
            items.Sort("[SentOn]", True)
        except Exception:
            pass

        limit = min(items.Count, max_scan)
        for idx in range(1, limit + 1):
            try:
                mail = items.Item(idx)
                if getattr(mail, "Class", None) != OL_MAIL_CLASS:
                    continue
                recs = mail.Recipients
                for k in range(1, recs.Count + 1):
                    rec = recs.Item(k)
                    name = str(getattr(rec, "Name", "") or "").strip()
                    smtp = ""
                    try:
                        smtp = str(rec.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or "").strip()
                    except Exception:
                        pass
                    if not smtp:
                        try:
                            ae = rec.AddressEntry
                            if ae is not None and getattr(ae, "Type", "") == "EX":
                                ex_u = ae.GetExchangeUser()
                                if ex_u is not None and ex_u.PrimarySmtpAddress:
                                    smtp = str(ex_u.PrimarySmtpAddress).strip()
                        except Exception:
                            pass

                    if smtp and (kw in name.lower() or kw in smtp.lower()):
                        matches[smtp.lower()] = (name, smtp)
            except Exception:
                continue
    except Exception:
        return []

    return list(matches.values())


def resolve_recipient_list(
    namespace: Any, tokens: list[str], internal_keywords: list[str]
) -> tuple[list[str], list[str]]:
    """將收件人清單中的非 Email 關鍵字嘗試由寄件備份解析為唯一 SMTP，並回傳 (resolved, notes)。"""
    resolved: list[str] = []
    notes: list[str] = []

    for token in tokens:
        if "@" in token:
            resolved.append(token)
            continue

        candidates = lookup_smtp_from_sent(namespace, token)
        if len(candidates) == 1:
            name, smtp = candidates[0]
            resolved.append(smtp)
            notes.append(f"已從寄件備份自動解析「{token}」-> {name} <{smtp}>")
        elif len(candidates) > 1:
            internal = [
                c
                for c in candidates
                if any(kw in c[1].lower() or kw in c[0].lower() for kw in internal_keywords)
            ]
            if len(internal) == 1:
                name, smtp = internal[0]
                resolved.append(smtp)
                notes.append(f"已從寄件備份自動解析社內同仁「{token}」-> {name} <{smtp}>")
            else:
                resolved.append(token)
                cand_str = ", ".join(f"{n} <{s}>" for n, s in candidates[:5])
                notes.append(f"關鍵字「{token}」命中多筆聯絡人（{cand_str}），已保留原字樣供 Outlook 內手動選取")
        else:
            resolved.append(token)
            notes.append(f"寄件備份未查得「{token}」對應信箱，已保留原字樣供 Outlook 內手動確認")

    return resolved, notes


def resolve_attachments(attach_args: list[str] | None) -> list[Path]:
    paths: list[Path] = []
    for raw in attach_args or []:
        p = Path(raw).expanduser().resolve()
        if not p.is_file():
            raise FileNotFoundError(f"找不到指定的附檔：{p}")
        paths.append(p)
    return paths


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="在 Windows Classic Outlook 建立全新郵件草稿視窗（僅顯示，絕不寄出）。"
    )
    parser.add_argument("--config", default="", help="自訂 config.json 路徑（預設讀取技能根目錄下的 config.json）")
    parser.add_argument(
        "--to",
        action="append",
        default=[],
        help="收件人 Email 或姓名關鍵字（可重複或以分號／逗號分隔，可省略由使用者手動填寫）",
    )
    parser.add_argument(
        "--cc",
        action="append",
        default=[],
        help="副本收件人 Email 或姓名關鍵字（可重複或以分號／逗號分隔）",
    )
    parser.add_argument("--subject", required=True, help="郵件主旨")
    parser.add_argument("--body-file", required=True, help="UTF-8 內文文字檔路徑")
    parser.add_argument(
        "--attach",
        action="append",
        default=[],
        help="附加檔案路徑，支援雲端同步或本機路徑（可重複傳入多個 --attach）",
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
    keep_sig = bool(fmt_cfg.get("keep_outlook_signature", False))
    body_text = ensure_ai_footer(raw_body_text, ai_footer)

    internal_keywords = [
        str(x).strip().lower() for x in (cfg.get("internal_domains") or []) if str(x).strip()
    ]

    try:
        attachments = resolve_attachments(args.attach)
    except Exception as exc:
        print(f"[錯誤] {exc}", file=sys.stderr)
        return 1

    to_tokens = split_recipients(args.to)
    cc_tokens = split_recipients(args.cc)

    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")

        to_resolved, to_notes = resolve_recipient_list(namespace, to_tokens, internal_keywords)
        cc_resolved, cc_notes = resolve_recipient_list(namespace, cc_tokens, internal_keywords)

        mail = outlook.CreateItem(OL_MAIL_ITEM)
        if to_resolved:
            mail.To = "; ".join(to_resolved)
        if cc_resolved:
            mail.CC = "; ".join(cc_resolved)
        mail.Subject = args.subject.strip()
        mail.BodyFormat = OL_FORMAT_HTML

        prepend_html = plain_text_to_html_block(body_text, fmt_cfg)
        if keep_sig:
            # 先顯示以載入 Outlook 預設簽名檔，再插入內文於最上方
            mail.Display()
            current_html = str(getattr(mail, "HTMLBody", "") or "")
            mail.HTMLBody = insert_html_at_body_top(current_html, prepend_html)
        else:
            mail.HTMLBody = f"<html><body>\n{prepend_html}</body></html>"

        for att_path in attachments:
            mail.Attachments.Add(str(att_path))

        # 僅開啟編輯視窗供人工確認，絕不寄出
        if not keep_sig:
            mail.Display()

        for note in to_notes + cc_notes:
            print(f"[提示] {note}")

        print("-" * 60)
        print("已開啟「新信草稿」視窗（僅顯示供人工確認，未寄出）：")
        print(f"  收件人：{mail.To or '(未指定，請於視窗中填入)'}")
        if mail.CC:
            print(f"  副本　：{mail.CC}")
        print(f"  主旨　：{mail.Subject}")
        print(f"  附檔數：{mail.Attachments.Count}")
        for idx in range(1, mail.Attachments.Count + 1):
            print(f"    - {mail.Attachments.Item(idx).FileName}")
        if ai_footer:
            print(f"  AI標記：已確認包含 {ai_footer}")
        return 0
    except Exception as exc:
        print(f"[錯誤] 建立 Classic Outlook 新信草稿失敗：{exc}", file=sys.stderr)
        return 1
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
