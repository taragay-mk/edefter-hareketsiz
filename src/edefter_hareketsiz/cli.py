"""CLI giriş noktası."""

from __future__ import annotations

import argparse
import os
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from edefter_hareketsiz import __version__
from edefter_hareketsiz.excel import export_bakiyeli_report_with_pivot, export_zero_balance_excel
from edefter_hareketsiz.risk import (
    SIFIR_BAKIYE_HESAP_GRUPLARI,
    categorize_risk,
    get_account_group_title,
)
from edefter_hareketsiz.scanner import discover_sources, inspect_latest_period_hint, scan_sources

OUTPUT_BAKIYELI_FILE = "Hareketsiz_Hesaplar_Denetim_Raporu.xlsx"
OUTPUT_SIFIR_CARI_FILE = "Sifir_Bakiyeli_Atil_Cariler_Raporu.xlsx"


def _default_workers() -> int:
    try:
        return len(os.sched_getaffinity(0))  # type: ignore[attr-defined]
    except AttributeError:
        return os.cpu_count() or 4


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="edefter-hareketsiz",
        description=(
            "GİB e-Defter Yevmiye XML ve ZIP dosyalarından 12 aydır hareket görmeyen "
            "bakiyeli hesapları ve sıfır bakiyeli atıl carileri tespit eder."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path.cwd(),
        help="Yevmiye XML ve ZIP dosyalarının aranacağı kök klasör (varsayılan: mevcut klasör).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Raporların kaydedileceği klasör (varsayılan: input-dir).",
    )
    parser.add_argument(
        "--ref-date",
        default=None,
        help="Referans üst sınır tarih (YYYY-MM-DD). Boşsa XML'lerdeki en son tarih kullanılır.",
    )
    parser.add_argument(
        "--days",
        type=int,
        default=365,
        help="Hareketsizlik eşiği gün sayısı (varsayılan: 365 — max 12 ay).",
    )
    parser.add_argument(
        "--max-age-months",
        type=int,
        default=4,
        help="Defter güncellik uyarısı için azami geriye düşme ayı (varsayılan: 4).",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=_default_workers(),
        help="Paralel işlem worker sayısı.",
    )
    return parser


def _check_freshness_warning(
    console: Console, latest_date: datetime | None, max_age_months: int
) -> None:
    if latest_date is None or max_age_months <= 0:
        return
    now = datetime.now()
    age_days = (now - latest_date).days
    threshold_days = max_age_months * 30
    if age_days > threshold_days:
        age_months = age_days / 30.0
        dt_str = latest_date.strftime("%d.%m.%Y")
        console.print(
            Panel(
                f"[bold yellow]⚠ GÜNCEL OLMAYAN DEFTER UYARISI[/bold yellow]\n"
                f"Tespit edilen en güncel defter tarihi: [cyan]{dt_str}[/cyan] "
                f"(yaklaşık [bold red]{age_months:.1f} ay[/bold red] önce).\n"
                f"Belirlenen güncellik eşiği: [bold]{max_age_months} ay[/bold]. "
                "Güncel dönem e-Defter XML/ZIP dosyalarının eklendiğini teyit edin.",
                title="Güncellik Kontrolü",
                border_style="yellow",
            )
        )


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()

    input_dir = args.input_dir.resolve()
    output_dir = args.output_dir.resolve() if args.output_dir else input_dir

    if not input_dir.is_dir():
        console.print(f"[red]Klasör bulunamadı: {input_dir}[/red]")
        return 1

    xml_files, zip_files = discover_sources(input_dir)
    if not xml_files and not zip_files:
        console.print(
            Panel(
                f"[bold red]Yevmiye XML veya ZIP bulunamadı:[/bold red] {input_dir}",
                title="Hata",
            )
        )
        return 1

    # Tarama başında hızlı güncellik (bayat defter) uyarısı
    hint_date = inspect_latest_period_hint(xml_files, zip_files)
    _check_freshness_warning(console, hint_date, args.max_age_months)

    ref_date_arg: datetime | None = None
    if args.ref_date:
        ref_date_arg = datetime.strptime(args.ref_date.strip(), "%Y-%m-%d")

    console.print(
        Panel(
            f"[bold green]Kök Dizin:[/bold green] {input_dir}\n"
            f"[bold green]Doğrudan Yevmiye XML:[/bold green] {len(xml_files)} | "
            f"[bold green]ZIP Arşivi:[/bold green] {len(zip_files)}\n"
            f"[bold yellow]Hareketsizlik Eşiği:[/bold yellow] {args.days} gün "
            "(Açılış/Kapanış Hariç)\n"
            f"[bold cyan]Sıfır Bakiye Grupları:[/bold cyan] 12x, 13x, 15x, 32x, 33x, 34x",
            title="e-Defter Hareketsiz Hesap Taraması",
        )
    )

    raw_data, total_xml_count, latest_xml_date, warnings = scan_sources(
        xml_files,
        zip_files,
        reference_date=ref_date_arg,
        max_workers=max(1, args.workers),
    )

    for w in warnings:
        console.print(f"[yellow]Uyarı:[/yellow] {w}")

    if hint_date is None and latest_xml_date is not None:
        _check_freshness_warning(console, latest_xml_date, args.max_age_months)

    reference_date = ref_date_arg or latest_xml_date or datetime.now()
    bakiyeli_rows: list[dict[str, Any]] = []
    sifir_rows: list[dict[str, Any]] = []

    for acc_id, d in raw_data.items():
        balance = round(d["debit"] - d["credit"], 2)
        prefix_2 = acc_id[:2]

        if d["last_date"] == datetime.min:
            if d["has_system_entry"]:
                son_islem_str = "Sadece Açılış/Devir"
                days_dormant = args.days + 90
            else:
                continue
        else:
            days_dormant = (reference_date - d["last_date"]).days
            son_islem_str = d["last_date"].strftime("%Y-%m-%d")

        if days_dormant >= args.days:
            if abs(balance) >= 0.01:
                bakiyeli_rows.append(
                    {
                        "Hesap Kodu": acc_id,
                        "Hesap Adı": d["name"],
                        "Son İşlem Tarihi": son_islem_str,
                        "Hareketsiz Gün": days_dormant,
                        "Borç Toplamı": round(d["debit"], 2),
                        "Alacak Toplamı": round(d["credit"], 2),
                        "Kapanış Bakiyesi": abs(balance),
                        "Bakiye Karakteri": "Borç" if balance > 0 else "Alacak",
                        "Kalite Kontrol / Risk Notu": categorize_risk(acc_id, balance),
                    }
                )
            elif prefix_2 in SIFIR_BAKIYE_HESAP_GRUPLARI:
                hacim = max(round(d["debit"], 2), round(d["credit"], 2))
                sifir_rows.append(
                    {
                        "Hesap Kodu": acc_id,
                        "Hesap Adı": d["name"],
                        "Hesap Grubu": get_account_group_title(acc_id),
                        "Son İşlem Tarihi": son_islem_str,
                        "Hareketsiz Gün": days_dormant,
                        "Geçmiş İşlem Hacmi": hacim,
                        "Öneri": (
                            "Bakiye sıfır; 12+ aydır hareket yok. "
                            "ERP hesap kartı kapatma/pasifize etme adayı."
                        ),
                    }
                )

    cutoff_date = reference_date - timedelta(days=args.days)
    start_str = (cutoff_date + timedelta(days=1)).strftime("%d/%m/%Y")
    end_str = reference_date.strftime("%d/%m/%Y")
    period_str = f"{start_str} - {end_str}"

    summary_lines = [
        f"[bold white]İncelenen Dönem:[/bold white] [bold cyan]{period_str}[/bold cyan]",
        f"[bold white]Taranan Yevmiye XML:[/bold white] [bold green]{total_xml_count}[/bold green]",
        f"[bold white]Tekil Muavin Hesap:[/bold white] [bold yellow]{len(raw_data)}[/bold yellow]",
        f"[bold white]Bakiyeli Hareketsiz:[/bold white] [bold red]{len(bakiyeli_rows)}[/bold red]",
        f"[bold white]Sıfır Bakiyeli:[/bold white] [bold magenta]{len(sifir_rows)}[/bold magenta]",
    ]
    console.print(
        Panel("\n".join(summary_lines), title="Denetim İnceleme Özeti", border_style="bright_blue")
    )

    output_dir.mkdir(parents=True, exist_ok=True)
    out_bakiyeli = output_dir / OUTPUT_BAKIYELI_FILE
    out_sifir = output_dir / OUTPUT_SIFIR_CARI_FILE

    if bakiyeli_rows:
        bakiyeli_rows.sort(key=lambda r: float(r["Kapanış Bakiyesi"]), reverse=True)
        export_bakiyeli_report_with_pivot(out_bakiyeli, bakiyeli_rows)

        tbl_b = Table(title=f"En Yüksek Bakiyeli 10 Hareketsiz Hesap ({period_str})")
        tbl_b.add_column("Hesap Kodu", style="cyan", no_wrap=True)
        tbl_b.add_column("Hesap Adı", style="magenta")
        tbl_b.add_column("Son İşlem", justify="center", style="green")
        tbl_b.add_column("Gün", justify="right", style="yellow")
        tbl_b.add_column("Bakiye", justify="right", style="bold red")
        tbl_b.add_column("Tür", justify="center")
        for row in bakiyeli_rows[:10]:
            tbl_b.add_row(
                str(row["Hesap Kodu"]),
                str(row["Hesap Adı"])[:30],
                str(row["Son İşlem Tarihi"]),
                str(row["Hareketsiz Gün"]),
                f"{row['Kapanış Bakiyesi']:,.2f}",
                str(row["Bakiye Karakteri"]),
            )
        console.print(tbl_b)
        console.print(f"[bold green]✓[/bold green] [cyan]{out_bakiyeli}[/cyan]")
    else:
        console.print("[yellow]Bakiyeli hareketsiz hesap bulunamadı.[/yellow]")

    if sifir_rows:
        sifir_rows.sort(key=lambda r: float(r["Geçmiş İşlem Hacmi"]), reverse=True)
        export_zero_balance_excel(out_sifir, sifir_rows)
        console.print(
            f"[bold green]✓[/bold green] [magenta]{out_sifir}[/magenta] ({len(sifir_rows)})"
        )
    else:
        console.print("[yellow]Sıfır bakiyeli atıl hesap bulunamadı.[/yellow]")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
