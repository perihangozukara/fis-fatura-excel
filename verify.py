"""Synthetic local smoke checks for extraction and XLSX structure."""
import importlib.util
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

spec = importlib.util.spec_from_file_location("fisfatura", Path(__file__).with_name("app.py"))
m = importlib.util.module_from_spec(spec)
import sys
sys.modules[spec.name] = m
spec.loader.exec_module(m)

with tempfile.TemporaryDirectory() as folder:
    root=Path(folder)
    pdf=root/"sentetik.pdf"
    content=b"BT (FATURA) Tj (Tarih: 15.02.2026) Tj (Firma: Ornek A.S.) Tj (VKN: 1234567890) Tj (Ara Toplam: 1.000,00) Tj (KDV: 200,00) Tj (Genel Toplam: 1.200,00) Tj (TL) Tj ET"
    pdf.write_bytes(b"%PDF-1.4\n1 0 obj << /Length "+str(len(content)).encode()+b" >> stream\n"+content+b"\nendstream\nendobj\n%%EOF")
    data=m.extract(pdf)
    assert data["date"]=="2026-02-15" and data["vendor"]=="Ornek A.S." and data["total"]=="1.200,00", data
    bad=root/"bozuk.pdf"; bad.write_bytes(b"%PDF-1.4 no text %%EOF")
    try: m.extract(bad)
    except ValueError: pass
    else: raise AssertionError("Bozuk/metinsiz PDF hata vermeliydi")
    try: m.extract(root/"unsupported.docx")
    except (ValueError, FileNotFoundError): pass
    else: raise AssertionError("Desteklenmeyen dosya reddedilmeliydi")
    out=root/"sonuc.xlsx"; m.xlsx_write(out,[data])
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        xml=z.read("xl/worksheets/sheet1.xml")
        assert b"Genel toplam" in xml and b"Ornek A.S." in xml and b">1200.00<" in xml
        root_xml=ET.fromstring(xml)
        ns={"x":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        assert root_xml.find(".//x:c[@r='C2']",ns).get("s")=="3", "Tarih Excel tarih biçimi olmalı"
        assert root_xml.find(".//x:c[@r='H2']/x:v",ns).text=="1200.00"
    # Missing overall total must not reuse the subtotal as the invoice total.
    no_total=root/"ara_toplam_only.pdf"
    text="BT (FATURA) Tj (Tarih: 15.02.2026) Tj (Firma: Deneme Ltd) Tj (VKN: 1234567890) Tj (Ara Toplam: 500,00) Tj (KDV: 100,00) Tj ET"
    payload=text.encode("utf-8")
    no_total.write_bytes(b"%PDF-1.4\n1 0 obj << /Length "+str(len(payload)).encode()+b" >> stream\n"+payload+b"\nendstream\nendobj\n%%EOF")
    missing_total=m.extract(no_total)
    assert missing_total["total"]=="" and missing_total["status"]=="Kontrol gerekli", missing_total

    # An inconsistent subtotal + VAT + total must be flagged for review.
    mismatch=root/"uyumsuz_toplam.pdf"
    text="BT (FATURA) Tj (Tarih: 15.02.2026) Tj (Firma: Deneme Ltd) Tj (VKN: 1234567890) Tj (Ara Toplam: 500,00) Tj (KDV: 100,00) Tj (Genel Toplam: 650,00) Tj ET"
    payload=text.encode("utf-8")
    mismatch.write_bytes(b"%PDF-1.4\n1 0 obj << /Length "+str(len(payload)).encode()+b" >> stream\n"+payload+b"\nendstream\nendobj\n%%EOF")
    mismatch_row=m.extract(mismatch)
    assert mismatch_row["status"].startswith("Kontrol gerekli"), mismatch_row

    # Vendor detection and ISO dates work even when the optional VKN is absent.
    no_tax=root/"vkn_yok.pdf"
    text="BT (INVOICE) Tj (Date: 2026-11-29) Tj (Firma: Deneme Tasarim Ltd, Tarih: 2026-11-29) Tj (Genel Toplam: 2400) Tj ET"
    payload=text.encode("utf-8")
    no_tax.write_bytes(b"%PDF-1.4\n1 0 obj << /Length "+str(len(payload)).encode()+b" >> stream\n"+payload+b"\nendstream\nendobj\n%%EOF")
    no_tax_row=m.extract(no_tax)
    assert no_tax_row["date"]=="2026-11-29" and no_tax_row["vendor"]=="Deneme Tasarim Ltd" and no_tax_row["tax_id"]=="", no_tax_row

    assert str(m.num_value("1.234,56"))=="1234.56"
    assert str(m.num_value("1.234"))=="1234"

    # OCR failure remains isolated and gives a usable setup hint.
    image=root/"fis.png"; image.write_bytes(b"not a real image")
    if not __import__("shutil").which("tesseract"):
        try: m.extract(image)
        except ValueError as e: assert "Tesseract" in str(e)
        else: raise AssertionError("OCR motoru yokken açıklayıcı hata bekleniyordu")
print("OK: PDF alanları, eksik/uyumsuz toplamlar, tarih/VKN, OCR hatası ve XLSX yapısı")
