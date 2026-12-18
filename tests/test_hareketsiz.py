"""Doğrudan XML + ZIP tarama, güncellik uyarısı ve Excel çıktı testleri."""

from __future__ import annotations

import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from edefter_hareketsiz.cli import main
from edefter_hareketsiz.scanner import (
    default_account,
    extract_period_end_from_name,
    is_yevmiye_filename,
    parse_yevmiye_stream,
)

SAMPLE_XML = """<?xml version="1.0" encoding="UTF-8"?>
<xbrli:xbrl xmlns:xbrli="http://www.xbrl.org/2003/instance"
            xmlns:gl-cor="http://www.xbrl.org/int/gl/cor/2006-10-25">
  <gl-cor:accountingEntries>
    <gl-cor:entryHeader>
      <gl-cor:entryDetail>
        <gl-cor:account>
          <gl-cor:accountMainID>120</gl-cor:accountMainID>
          <gl-cor:accountSub>
            <gl-cor:accountSubID>120.01.001</gl-cor:accountSubID>
            <gl-cor:accountSubDescription>ORNEK MUSTERI A.S.</gl-cor:accountSubDescription>
          </gl-cor:accountSub>
        </gl-cor:account>
        <gl-cor:amount>5000.00</gl-cor:amount>
        <gl-cor:debitCreditCode>D</gl-cor:debitCreditCode>
        <gl-cor:postingDate>2025-01-01</gl-cor:postingDate>
        <gl-cor:detailComment>ACILIS DEVIR FISI</gl-cor:detailComment>
      </gl-cor:entryDetail>
      <gl-cor:entryDetail>
        <gl-cor:account>
          <gl-cor:accountMainID>320</gl-cor:accountMainID>
          <gl-cor:accountSub>
            <gl-cor:accountSubID>320.01.002</gl-cor:accountSubID>
            <gl-cor:accountSubDescription>ATIL TEDARIKCI LTD.</gl-cor:accountSubDescription>
          </gl-cor:accountSub>
        </gl-cor:account>
        <gl-cor:amount>1000.00</gl-cor:amount>
        <gl-cor:debitCreditCode>D</gl-cor:debitCreditCode>
        <gl-cor:postingDate>2025-01-10</gl-cor:postingDate>
        <gl-cor:detailComment>ODEME</gl-cor:detailComment>
      </gl-cor:entryDetail>
      <gl-cor:entryDetail>
        <gl-cor:account>
          <gl-cor:accountMainID>320</gl-cor:accountMainID>
          <gl-cor:accountSub>
            <gl-cor:accountSubID>320.01.002</gl-cor:accountSubID>
            <gl-cor:accountSubDescription>ATIL TEDARIKCI LTD.</gl-cor:accountSubDescription>
          </gl-cor:accountSub>
        </gl-cor:account>
        <gl-cor:amount>1000.00</gl-cor:amount>
        <gl-cor:debitCreditCode>C</gl-cor:debitCreditCode>
        <gl-cor:postingDate>2025-01-10</gl-cor:postingDate>
        <gl-cor:detailComment>FATURA</gl-cor:detailComment>
      </gl-cor:entryDetail>
    </gl-cor:entryHeader>
  </gl-cor:accountingEntries>
</xbrli:xbrl>
"""


def test_filename_and_period_helpers() -> None:
    assert is_yevmiye_filename("1234567890-202608-Y-000000.xml") is True
    assert is_yevmiye_filename("1234567890-202608-YB-000000.xml") is False
    assert extract_period_end_from_name("1234567890-202602-Y-000000.xml") == datetime(2026, 2, 28)


def test_cli_processes_direct_xml_and_zip(tmp_path: Path) -> None:
    (tmp_path / "1234567890-202501-Y-000000.xml").write_text(SAMPLE_XML, encoding="utf-8")

    zp = tmp_path / "arsiv.zip"
    with zipfile.ZipFile(zp, "w") as zf:
        zf.writestr("1234567890/2025/01/1234567890-202501-YB-000000.xml", "<x/>")

    out_dir = tmp_path / "out"
    rc = main(
        [
            "--input-dir",
            str(tmp_path),
            "--output-dir",
            str(out_dir),
            "--ref-date",
            "2026-03-31",
            "--workers",
            "1",
        ]
    )
    assert rc == 0
    assert (out_dir / "Hareketsiz_Hesaplar_Denetim_Raporu.xlsx").is_file()
    assert (out_dir / "Sifir_Bakiyeli_Atil_Cariler_Raporu.xlsx").is_file()


def test_parse_yevmiye_detects_entry_header_comment_as_system_entry() -> None:
    import io

    xml = b"""<?xml version="1.0" encoding="UTF-8"?>
<xbrli:xbrl xmlns:xbrli="http://www.xbrl.org/2003/instance"
            xmlns:gl-cor="http://www.xbrl.org/int/gl/cor/2006-10-25">
  <gl-cor:accountingEntries>
    <gl-cor:entryHeader>
      <gl-cor:entryComment>2025 Yili Acilis Fisi</gl-cor:entryComment>
      <gl-cor:entryDetail>
        <gl-cor:account>
          <gl-cor:accountMainID>120</gl-cor:accountMainID>
          <gl-cor:accountSub>
            <gl-cor:accountSubID>120.01.009</gl-cor:accountSubID>
            <gl-cor:accountSubDescription>DEVIR CARI A.S.</gl-cor:accountSubDescription>
          </gl-cor:accountSub>
        </gl-cor:account>
        <gl-cor:amount>2500.00</gl-cor:amount>
        <gl-cor:debitCreditCode>D</gl-cor:debitCreditCode>
        <gl-cor:postingDate>2025-01-01</gl-cor:postingDate>
        <gl-cor:detailComment>Musteri Cari Bakiye</gl-cor:detailComment>
      </gl-cor:entryDetail>
    </gl-cor:entryHeader>
  </gl-cor:accountingEntries>
</xbrli:xbrl>"""
    accounts = defaultdict(default_account)
    parsed, max_dt = parse_yevmiye_stream(io.BytesIO(xml), accounts)
    assert parsed is True
    assert max_dt == datetime(2025, 1, 1)
    assert accounts["120.01.009"]["has_system_entry"] is True
    assert accounts["120.01.009"]["last_date"] == datetime.min
