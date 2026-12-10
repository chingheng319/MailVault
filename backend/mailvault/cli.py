"""MailVault CLI: local Web UI server, multi-format importer, search, stats, and EWS POC."""

from __future__ import annotations

import getpass
import os
import threading
import time
import webbrowser
from pathlib import Path

import click
import uvicorn
from dotenv import load_dotenv
from rich.console import Console
from rich.table import Table

from mailvault.api import create_app
from mailvault.config import resolve_data_dir
from mailvault.db import MailVaultDB
from mailvault.importers import import_path
from mailvault.policy_engine import PolicyEngine

console = Console()


def _fmt_bytes(num: int) -> str:
    value = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024.0:
            return f"{value:.1f} {unit}"
        value /= 1024.0
    return f"{value:.1f} TB"


@click.group()
def main() -> None:
    """MailVault — Local-First email archiver, policy engine, and full-text search CLI."""
    load_dotenv()


@main.command("serve")
@click.option("--host", default="127.0.0.1", show_default=True)
@click.option("--port", default=9958, show_default=True)
@click.option("--data-dir", envvar="MAILVAULT_DATA_DIR", default=None, help="指定本機資料存放目錄（預設讀取使用者設定或 ~/Documents/MailVault_Data）")
@click.option("--no-browser", is_flag=True, help="啟動後不自動開啟瀏覽器")
def serve_cmd(host: str, port: int, data_dir: str | None, no_browser: bool) -> None:
    """啟動 MailVault 本機引擎與三欄式郵件管理介面。"""
    resolved = resolve_data_dir(data_dir)
    url = f"http://{host}:{port}"
    console.print(f"[green]MailVault 已啟動：[/green] [bold]{url}[/bold]")
    console.print(f"[dim]本機資料目錄：{resolved}[/dim]")
    if not no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    app = create_app(data_dir=resolved)
    uvicorn.run(app, host=host, port=port, log_level="warning")


@main.command("import")
@click.argument("target", type=click.Path(exists=True))
@click.option("--data-dir", envvar="MAILVAULT_DATA_DIR", default="./vault_data", show_default=True)
def import_cmd(target: str, data_dir: str) -> None:
    """匯入 .eml / Mac Outlook .olm / .mbox 檔案或整個資料夾，並自動套用分類 Policy。"""
    t0 = time.perf_counter()
    with MailVaultDB(data_dir) as db:
        engine = PolicyEngine(db)
        summary = import_path(db, target, on_archived=engine.apply_to_message)
    elapsed = time.perf_counter() - t0
    console.print(
        f"[green]匯入完成！[/green] 耗時 {elapsed:.2f}s ｜ "
        f"新增 [bold]{summary.imported}[/bold] 封、略過重複 {summary.skipped} 封、失敗 {summary.failed} 封、"
        f"附件 {summary.attachments} 個（去重省下 {summary.deduplicated_attachments} 個）"
    )
    if summary.errors:
        for err in summary.errors[:5]:
            console.print(f"[red]錯誤：[/red]{err}")


@main.command("poc-sync")
@click.option("--server", envvar="EWS_SERVER", default="mail.example.com", show_default=True)
@click.option("--email", "email_addr", envvar="EWS_EMAIL", required=True, help="公司信箱地址")
@click.option("--username", envvar="EWS_USERNAME", default=None, help="登入帳號（預設同 email，或填 DOMAIN\\user）")
@click.option(
    "--auth-type",
    envvar="EWS_AUTH_TYPE",
    type=click.Choice(["auto", "ntlm", "basic"], case_sensitive=False),
    default="auto",
    show_default=True,
)
@click.option("--limit", default=5, show_default=True, help="唯讀試抓最新 N 封收件匣信件")
@click.option("--data-dir", envvar="MAILVAULT_DATA_DIR", default="./vault_data", show_default=True)
def poc_sync(
    server: str,
    email_addr: str,
    username: str | None,
    auth_type: str,
    limit: int,
    data_dir: str,
) -> None:
    """[純唯讀] 連線 Exchange EWS，抓取最新 N 封信歸檔至本機並建立全文索引。"""
    login_user = username or email_addr
    password = os.environ.get("EWS_PASSWORD") or getpass.getpass(
        f"請輸入 {login_user} 的密碼（不會顯示亦不存檔）: "
    )

    console.print(f"[cyan]連線中 (純唯讀模式)：[/cyan] https://{server}/EWS/Exchange.asmx")
    from mailvault.ews_client import ReadOnlyEwsClient

    t0 = time.perf_counter()
    client = ReadOnlyEwsClient(
        server=server,
        email=email_addr,
        username=login_user,
        password=password,
        auth_type=auth_type,
    )

    archived = 0
    skipped = 0
    total_att = 0
    dedup_att = 0

    with MailVaultDB(data_dir) as db:
        engine = PolicyEngine(db)
        for msg in client.fetch_recent_inbox(limit=limit):
            res = db.archive_raw_mime(
                msg.raw_mime,
                folder_name=msg.folder_name,
                ews_item_id=msg.ews_item_id,
                ews_change_key=msg.ews_change_key,
                fallback_received_at=msg.received_at,
            )
            if res.skipped:
                skipped += 1
            else:
                archived += 1
                total_att += res.attachment_count
                dedup_att += res.deduplicated_attachments
                engine.apply_to_message(res.message_id)

    elapsed = time.perf_counter() - t0
    console.print(
        f"[green]完成！[/green] 耗時 {elapsed:.2f}s ｜ "
        f"新歸檔 [bold]{archived}[/bold] 封、略過重複 {skipped} 封、"
        f"附件 {total_att} 個（去重省下 {dedup_att} 個）"
    )
    console.print(f"本機檔案庫位置：{Path(data_dir).resolve()}")


@main.command("search")
@click.argument("query")
@click.option("--limit", default=20, show_default=True)
@click.option("--data-dir", envvar="MAILVAULT_DATA_DIR", default="./vault_data", show_default=True)
def search_cmd(query: str, limit: int, data_dir: str) -> None:
    """極速搜尋本機郵件庫（支援中文、英文、料號/工單子字串與附件內容）。"""
    t0 = time.perf_counter()
    with MailVaultDB(data_dir) as db:
        hits = db.search(query, limit=limit)
    elapsed_ms = (time.perf_counter() - t0) * 1000

    table = Table(title=f"搜尋「{query}」— 共 {len(hits)} 筆（耗時 {elapsed_ms:.1f} ms）")
    table.add_column("收件時間", style="dim", width=19)
    table.add_column("寄件人", style="cyan", max_width=28)
    table.add_column("主旨", style="bold")
    table.add_column("附件", justify="right", width=4)
    table.add_column("摘要", max_width=40)

    for h in hits:
        table.add_row(
            h.received_at[:19].replace("T", " "),
            h.sender,
            h.subject,
            str(h.attachment_count) if h.attachment_count else "-",
            h.snippet,
        )

    console.print(table)


@main.command("stats")
@click.option("--data-dir", envvar="MAILVAULT_DATA_DIR", default="./vault_data", show_default=True)
def stats_cmd(data_dir: str) -> None:
    """查看本機郵件庫統計與壓縮/去重空間節省比例。"""
    with MailVaultDB(data_dir) as db:
        s = db.stats()

    table = Table(title=f"MailVault 本機庫統計 ({Path(data_dir).resolve()})")
    table.add_column("項目", style="cyan")
    table.add_column("數值", justify="right", style="bold")

    eml_ratio = (
        f"{(1 - s.compressed_eml_bytes / s.raw_eml_bytes) * 100:.1f}%"
        if s.raw_eml_bytes
        else "0.0%"
    )
    att_ratio = (
        f"{(1 - s.physical_blob_bytes / s.logical_attachment_bytes) * 100:.1f}%"
        if s.logical_attachment_bytes
        else "0.0%"
    )

    table.add_row("已歸檔郵件數", f"{s.total_messages:,} 封")
    table.add_row("原始 .eml 總大小", _fmt_bytes(s.raw_eml_bytes))
    table.add_row("zstd 壓縮後大小", f"{_fmt_bytes(s.compressed_eml_bytes)}（節省 {eml_ratio}）")
    table.add_row("附件總參考數 / 獨立檔案數", f"{s.total_attachments:,} / {s.unique_blobs:,}")
    table.add_row(
        "附件去重前 / 去重後",
        f"{_fmt_bytes(s.logical_attachment_bytes)} / {_fmt_bytes(s.physical_blob_bytes)}（節省 {att_ratio}）",
    )

    console.print(table)


if __name__ == "__main__":
    main()
