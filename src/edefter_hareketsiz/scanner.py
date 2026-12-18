"""e-Defter Yevmiye XML ve ZIP tarama, dönem/güncellik kontrolü ve ayrıştırma."""

from __future__ import annotations

import calendar
import io
import os
import re
import zipfile
from collections import defaultdict
from collections.abc import Iterator
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Any

from lxml import etree
from rich.progress import BarColumn, MofNCompleteColumn, Progress, TextColumn, TimeElapsedColumn

SYSTEM_ENTRY_REGEX = re.compile(
    r"(açılış|acilis|devir|opening|kapanış|kapanis|closing)", re.IGNORECASE
)
YEVMIYE_PERIOD_RE = re.compile(r"-(\d{6})-y-", re.IGNORECASE)


def default_account() -> dict[str, Any]:
    return {
        "name": "",
        "debit": 0.0,
        "credit": 0.0,
        "last_date": datetime.min,
        "has_system_entry": False,
    }


def is_yevmiye_filename(filename: str) -> bool:
    """Dosya adının e-Defter Yevmiye (-Y-) XML dosyası olup olmadığını kontrol eder."""
    base = os.path.basename(filename).lower()
    if not base.endswith(".xml"):
        return False
    if "-yb-" in base or "berat" in base or "gib-" in base:
        return False
    return "-y-" in base


def extract_period_end_from_name(filename: str) -> datetime | None:
    """Dosya adındaki YYYYMM döneminden ay sonu tarihini çıkarır."""
    m = YEVMIYE_PERIOD_RE.search(os.path.basename(filename))
    if not m:
        return None
    ym = m.group(1)
    year, month = int(ym[:4]), int(ym[4:6])
    if not (1990 <= year <= 2100 and 1 <= month <= 12):
        return None
    last_day = calendar.monthrange(year, month)[1]
    return datetime(year, month, last_day)


def iter_xml_streams_from_zip(
    zip_bytes_or_path: str | Path | io.BytesIO, origin_path: str = ""
) -> Iterator[tuple[str, str, io.BytesIO]]:
    """ZIP (ve iç içe ZIP) içindeki tüm XML dosyalarını akış olarak döndürür."""
    try:
        with zipfile.ZipFile(zip_bytes_or_path, "r") as zf:
            for member_name in zf.namelist():
                lower_name = member_name.lower()
                current_origin = f"{origin_path} -> {member_name}" if origin_path else member_name
                if lower_name.endswith(".zip"):
                    try:
                        nested_data = zf.read(member_name)
                        yield from iter_xml_streams_from_zip(
                            io.BytesIO(nested_data), current_origin
                        )
                    except Exception:
                        continue
                elif lower_name.endswith(".xml"):
                    try:
                        xml_bytes = zf.read(member_name)
                        yield current_origin, member_name, io.BytesIO(xml_bytes)
                    except Exception:
                        continue
    except Exception:
        return


def inspect_latest_period_hint(xml_files: list[Path], zip_files: list[Path]) -> datetime | None:
    """Tarama öncesi dosya adlarından en güncel defter dönemini hızlıca tahmin eder."""
    latest: datetime | None = None

    for xf in xml_files:
        dt = extract_period_end_from_name(xf.name)
        if dt and (latest is None or dt > latest):
            latest = dt

    for zp in zip_files:
        try:
            with zipfile.ZipFile(zp, "r") as zf:
                for member in zf.namelist():
                    if is_yevmiye_filename(member):
                        dt = extract_period_end_from_name(member)
                        if dt and (latest is None or dt > latest):
                            latest = dt
        except Exception:
            continue

    return latest


def parse_yevmiye_stream(
    xml_file_obj: Any,
    accounts: dict[str, dict[str, Any]],
    reference_date: datetime | None = None,
) -> tuple[bool, datetime | None]:
    """Tek bir e-Defter Yevmiye XML akışını iterparse ile okur."""
    try:
        context = etree.iterparse(xml_file_obj, events=("end",), tag=("{*}entryHeader",))
    except Exception:
        return False, None

    found_any = False
    max_date: datetime | None = None

    for _, header_elem in context:
        header_comment_elem = header_elem.find("{*}entryComment")
        header_comment = (
            header_comment_elem.text.strip()
            if (header_comment_elem is not None and header_comment_elem.text)
            else ""
        )
        header_doc_elem = header_elem.find("{*}documentReference")
        header_doc_ref = (
            header_doc_elem.text.strip()
            if (header_doc_elem is not None and header_doc_elem.text)
            else ""
        )
        header_date_elem = header_elem.find("{*}postingDate")
        header_date: datetime | None = None
        if header_date_elem is not None and header_date_elem.text:
            try:
                header_date = datetime.strptime(header_date_elem.text.strip()[:10], "%Y-%m-%d")
            except ValueError:
                header_date = None

        for elem in header_elem.findall("{*}entryDetail"):
            found_any = True

            p_date_elem = elem.find("{*}postingDate")
            entry_date: datetime | None = None
            if p_date_elem is not None and p_date_elem.text:
                try:
                    entry_date = datetime.strptime(p_date_elem.text.strip()[:10], "%Y-%m-%d")
                except ValueError:
                    entry_date = None
            if entry_date is None:
                entry_date = header_date

            if entry_date is not None:
                if max_date is None or entry_date > max_date:
                    max_date = entry_date
                if reference_date is not None and entry_date > reference_date:
                    continue

            comment_elem = elem.find("{*}detailComment")
            comment_text = (
                comment_elem.text.strip()
                if (comment_elem is not None and comment_elem.text)
                else ""
            )
            doc_ref_elem = elem.find("{*}documentReference")
            doc_ref = (
                doc_ref_elem.text.strip()
                if (doc_ref_elem is not None and doc_ref_elem.text)
                else header_doc_ref
            )

            is_system_entry = False
            if entry_date:
                is_first_day = entry_date.month == 1 and entry_date.day == 1
                is_system_entry = bool(
                    SYSTEM_ENTRY_REGEX.search(comment_text)
                    or SYSTEM_ENTRY_REGEX.search(header_comment)
                    or (
                        is_first_day
                        and (doc_ref in ("00001", "1") or (not comment_text and not header_comment))
                    )
                )

            acc_container = elem.find("{*}account")
            acc_id: str | None = None
            acc_name = ""

            if acc_container is not None:
                sub_elem = acc_container.find("{*}accountSub")
                if sub_elem is not None:
                    sub_id_elem = sub_elem.find("{*}accountSubID")
                    sub_desc_elem = sub_elem.find("{*}accountSubDescription")
                    if sub_id_elem is not None and sub_id_elem.text:
                        acc_id = sub_id_elem.text.strip()
                    if sub_desc_elem is not None and sub_desc_elem.text:
                        acc_name = sub_desc_elem.text.strip()

                if not acc_id:
                    main_id_elem = acc_container.find("{*}accountMainID")
                    main_desc_elem = acc_container.find("{*}accountMainDescription")
                    if main_id_elem is not None and main_id_elem.text:
                        acc_id = main_id_elem.text.strip()
                    if not acc_name and main_desc_elem is not None and main_desc_elem.text:
                        acc_name = main_desc_elem.text.strip()

            amount_elem = elem.find("{*}amount")
            dc_code_elem = elem.find("{*}debitCreditCode")

            try:
                val = (
                    float(amount_elem.text.strip())
                    if (amount_elem is not None and amount_elem.text)
                    else 0.0
                )
            except (ValueError, TypeError):
                val = 0.0

            dc_code = (
                dc_code_elem.text.strip().upper()
                if (dc_code_elem is not None and dc_code_elem.text)
                else "D"
            )

            if acc_id:
                if acc_name and not accounts[acc_id]["name"]:
                    accounts[acc_id]["name"] = acc_name

                if dc_code == "D":
                    accounts[acc_id]["debit"] += val
                else:
                    accounts[acc_id]["credit"] += val

                if is_system_entry:
                    accounts[acc_id]["has_system_entry"] = True
                elif entry_date and entry_date > accounts[acc_id]["last_date"]:
                    accounts[acc_id]["last_date"] = entry_date

        header_elem.clear()
        while header_elem.getprevious() is not None:
            del header_elem.getparent()[0]

    del context
    return found_any, max_date


def _process_zip_worker(
    zip_path_str: str, reference_date: datetime | None
) -> tuple[str, dict[str, dict[str, Any]], list[str], int, datetime | None]:
    zip_filename = os.path.basename(zip_path_str)
    accounts: dict[str, dict[str, Any]] = defaultdict(default_account)
    warnings: list[str] = []
    xml_count = 0
    latest_date: datetime | None = None

    for origin, member_name, xml_stream in iter_xml_streams_from_zip(zip_path_str, zip_filename):
        if is_yevmiye_filename(member_name):
            try:
                parsed, max_dt = parse_yevmiye_stream(xml_stream, accounts, reference_date)
                if parsed:
                    xml_count += 1
                if max_dt and (latest_date is None or max_dt > latest_date):
                    latest_date = max_dt
            except Exception as exc:
                warnings.append(f"{origin}: {exc}")

    return zip_filename, dict(accounts), warnings, xml_count, latest_date


def _process_xml_worker(
    xml_path_str: str, reference_date: datetime | None
) -> tuple[str, dict[str, dict[str, Any]], list[str], int, datetime | None]:
    xml_filename = os.path.basename(xml_path_str)
    accounts: dict[str, dict[str, Any]] = defaultdict(default_account)
    warnings: list[str] = []
    xml_count = 0
    latest_date: datetime | None = None

    try:
        with open(xml_path_str, "rb") as fh:
            parsed, max_dt = parse_yevmiye_stream(fh, accounts, reference_date)
        if parsed:
            xml_count = 1
        latest_date = max_dt
    except Exception as exc:
        warnings.append(f"{xml_filename}: {exc}")

    return xml_filename, dict(accounts), warnings, xml_count, latest_date


def merge_accounts(target: dict[str, dict[str, Any]], source: dict[str, dict[str, Any]]) -> None:
    for acc_id, d in source.items():
        t = target[acc_id]
        if d["name"] and not t["name"]:
            t["name"] = d["name"]
        t["debit"] += d["debit"]
        t["credit"] += d["credit"]
        if d["last_date"] > t["last_date"]:
            t["last_date"] = d["last_date"]
        if d["has_system_entry"]:
            t["has_system_entry"] = True


def discover_sources(root_dir: Path) -> tuple[list[Path], list[Path]]:
    """Klasör ve alt dizinlerdeki tüm ZIP ve doğrudan Yevmiye XML dosyalarını bulur."""
    zip_files = sorted(p for p in root_dir.rglob("*.zip") if p.is_file())
    xml_files = sorted(
        p for p in root_dir.rglob("*.xml") if p.is_file() and is_yevmiye_filename(p.name)
    )
    return xml_files, zip_files


def scan_sources(
    xml_files: list[Path],
    zip_files: list[Path],
    *,
    reference_date: datetime | None = None,
    max_workers: int = 1,
) -> tuple[dict[str, dict[str, Any]], int, datetime | None, list[str]]:
    """Tüm doğrudan XML ve ZIP kaynaklarını tarayıp birleşik hesap sözlüğü döndürür."""
    accounts: dict[str, dict[str, Any]] = defaultdict(default_account)
    total_xml_count = 0
    latest_date: datetime | None = None
    all_warnings: list[str] = []

    tasks: list[tuple[str, Path]] = [("xml", p) for p in xml_files] + [
        ("zip", p) for p in zip_files
    ]
    if not tasks:
        return accounts, 0, None, all_warnings

    with Progress(
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        MofNCompleteColumn(),
        TextColumn("kaynak"),
        TimeElapsedColumn(),
    ) as progress:
        task_id = progress.add_task("Defterler Taranıyor", total=len(tasks))

        if max_workers <= 1 or len(tasks) == 1:
            for kind, path in tasks:
                if kind == "xml":
                    _, partial, warns, cnt, max_dt = _process_xml_worker(str(path), reference_date)
                else:
                    _, partial, warns, cnt, max_dt = _process_zip_worker(str(path), reference_date)
                merge_accounts(accounts, partial)
                total_xml_count += cnt
                all_warnings.extend(warns)
                if max_dt and (latest_date is None or max_dt > latest_date):
                    latest_date = max_dt
                progress.advance(task_id)
            return accounts, total_xml_count, latest_date, all_warnings

        with ProcessPoolExecutor(max_workers=max_workers) as executor:
            futures = [
                executor.submit(
                    _process_xml_worker if kind == "xml" else _process_zip_worker,
                    str(path),
                    reference_date,
                )
                for kind, path in tasks
            ]
            for future in as_completed(futures):
                _, partial, warns, cnt, max_dt = future.result()
                merge_accounts(accounts, partial)
                total_xml_count += cnt
                all_warnings.extend(warns)
                if max_dt and (latest_date is None or max_dt > latest_date):
                    latest_date = max_dt
                progress.advance(task_id)

    return accounts, total_xml_count, latest_date, all_warnings
