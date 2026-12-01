"""FişFatura Excel — local, dependency-free Windows desktop application."""
from __future__ import annotations

import datetime as dt
import html
import os
from decimal import Decimal, InvalidOperation
import re
import shutil
import subprocess
import tempfile
import threading
import tkinter as tk
import zipfile
import zlib
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET

APP_NAME = "FişFatura Excel"  # Change the product name here.
VERSION = "0.2.1"
SUPPORTED = {".pdf", ".png", ".jpg", ".jpeg"}
COLS = ["Durum", "Belge türü", "Tarih", "Firma / satıcı", "VKN / TCKN", "Ara toplam", "KDV", "Genel toplam", "Para birimi", "Kaynak dosya"]
KEYS = ["status", "kind", "date", "vendor", "tax_id", "subtotal", "vat", "total", "currency", "source"]


def pdf_text(path: Path) -> str:
    """Extract common uncompressed/Flate PDF text strings without executing anything."""
    raw = path.read_bytes()
    chunks: list[bytes] = [raw]
    # Decode independently compressed streams; content streams often use FlateDecode.
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.S):
        data = m.group(1)
        try:
            chunks.append(zlib.decompress(data))
        except zlib.error:
            try:
                chunks.append(zlib.decompress(data, -15))
            except zlib.error:
                pass
    strings: list[str] = []
    for blob in chunks:
        # PDF literal strings, including basic escaped parentheses/newlines.
        for m in re.finditer(rb"\(((?:\\.|[^\\)])*)\)\s*Tj", blob, re.S):
            s = m.group(1)
            s = re.sub(rb"\\([nrt()\\])", lambda x: {b"n": b"\n", b"r": b"\r", b"t": b"\t"}.get(x.group(1), x.group(1)), s)
            s = re.sub(rb"\\[0-7]{1,3}", lambda x: bytes([int(x.group()[1:], 8)]), s)
            strings.append(s.decode("utf-8", "replace"))
        for m in re.finditer(rb"<([0-9A-Fa-f\s]+)>\s*Tj", blob):
            try:
                b = bytes.fromhex(m.group(1).decode())
                strings.append(b.decode("utf-16-be" if b.startswith(b"\xfe\xff") else "latin-1", "replace"))
            except (ValueError, UnicodeError):
                pass
        for m in re.finditer(rb"\[((?:.|\n)*?)\]\s*TJ", blob):
            strings.extend(x.decode("latin-1", "replace") for x in re.findall(rb"\(((?:\\.|[^\\)])*)\)", m.group(1)))
    text = " ".join(strings)
    return text


def image_text(path: Path) -> str:
    exe = shutil.which("tesseract")
    if not exe:
        raise ValueError("Yerel OCR motoru bulunamadı. Tesseract ve tur dil verisini kurup PATH'e ekleyin.")
    p = subprocess.run([exe, str(path), "stdout", "-l", "tur+eng"], capture_output=True, text=True, timeout=180, check=False)
    if p.returncode or not p.stdout.strip():
        raise ValueError("OCR metin çıkaramadı. Görüntüyü netleştirip tekrar deneyin.")
    return p.stdout


def extract(path: Path) -> dict[str, str]:
    ext = path.suffix.lower()
    if ext == ".pdf":
        text = pdf_text(path)
        if not text.strip():
            text = scanned_pdf_text(path)
    elif ext in {".png", ".jpg", ".jpeg"}:
        text = image_text(path)
    else:
        raise ValueError("Bu dosya t\u00fcr\u00fc desteklenmiyor.")
    clean = re.sub(r"[\t\r\n]+", " ", text)

    def pick(pattern: str) -> str:
        m = re.search(pattern, clean, re.I)
        return m.group(1).strip(" :-") if m else ""

    date = pick(r"(?:\bTarih\b|\bDate\b)\s*[:\-]?\s*(\d{4}[./-]\d{1,2}[./-]\d{1,2}|\d{1,2}[./-]\d{1,2}[./-]\d{2,4})")
    try:
        parts = list(map(int, re.split(r"[./-]", date)))
        if len(str(parts[0])) == 4:
            y, m, d = parts
        else:
            d, m, y = parts
        if y < 100:
            y += 2000
        date = dt.date(y, m, d).isoformat()
    except (ValueError, TypeError, IndexError):
        date = ""

    tax = pick(r"(?:VKN|TCKN|Vergi\s*(?:Kimlik\s*)?No\.?|T\.C\.\s*Kimlik\s*No\.?)\s*[:\-]?\s*(\d{10,11})")
    money = r"([-+]?\d[\d.\s]*(?:,\d{1,4})?|[-+]?\d[\d,]*(?:\.\d{1,4})?)"

    def amount(labels: str) -> str:
        for label in labels.split("|"):
            v = pick(r"(?:" + label + r")\s*[:\-]?\s*[\u20ba$\u20ac]?\s*" + money)
            if v:
                return v.replace(" ", "")
        return ""

    total = amount(r"Vergiler\s+Dahil\s+Toplam|KDV\s+Dahil\s+Toplam|Genel\s*Toplam|\u00d6denecek\s*Tutar|Tahsil\s+Edilen|Toplam\s*Tutar|TOTAL\b")
    subtotal = amount(r"Ara\s*Toplam|Mal\s*Hizmet\s*Toplam\u0131|Matrah|SUBTOTAL\b")
    vat = amount(r"Hesaplanan\s+KDV|KDV\s*Toplam\u0131|KDV\s*Tutar\u0131|KDV|Vergi\s*Tutar\u0131|VAT\b")
    vendor = pick(r"(?:Sat\u0131c\u0131|Firma|\u00dcnvan|Unvan|Seller)\s*[:\-]\s*(.{2,60}?)(?=\s+(?:VKN\b|TCKN\b|Vergi\b|Tarih\b|Ara\s*Toplam\b|Hesaplanan\s+KDV\b|KDV\b|Genel\s*Toplam\b|Vergiler\s+Dahil\s+Toplam\b|\u00d6denecek\s*Tutar\b)|[,;]|$)")
    currency = "TRY" if re.search(r"\u20ba|\bTL\b|\bTRY\b", clean, re.I) else ("EUR" if "\u20ac" in clean else ("USD" if "$" in clean else ""))
    is_receipt = re.search(r"\bfi\u015f\b|\bperakende\s+sat\u0131\u015f\b|\breceipt\b", clean, re.I)
    is_invoice = re.search(r"\bfatura\b|\binvoice\b", clean, re.I)
    kind = "fi\u015f" if is_receipt else ("fatura" if is_invoice else "bilinmiyor")
    vals = {"kind": kind, "date": date, "vendor": vendor, "tax_id": tax, "subtotal": subtotal, "vat": vat, "total": total, "currency": currency, "source": path.name}

    if not date or not vendor or not total:
        vals["status"] = "Kontrol gerekli"
    else:
        sub_value, vat_value, total_value = num_value(subtotal), num_value(vat), num_value(total)
        if sub_value is not None and vat_value is not None and total_value is not None and abs(sub_value + vat_value - total_value) > Decimal("0.02"):
            vals["status"] = "Kontrol gerekli \u00b7 tutarlar\u0131 kar\u015f\u0131la\u015ft\u0131r\u0131n"
        else:
            vals["status"] = "Kontrol edin"
    return vals

def scanned_pdf_text(path: Path) -> str:
    tess, render = shutil.which("tesseract"), shutil.which("pdftoppm")
    if not tess or not render:
        raise ValueError("Taranmış PDF için yerel Tesseract OCR ve Poppler (pdftoppm) kurup PATH'e ekleyin.")
    parts=[]
    with tempfile.TemporaryDirectory(prefix="fisfatura-") as tmp:
        prefix=str(Path(tmp)/"sayfa")
        p=subprocess.run([render,"-r","220","-png",str(path),prefix],capture_output=True,text=True,timeout=180,check=False)
        if p.returncode: raise ValueError("PDF sayfaları görüntüye çevrilemedi.")
        for page in sorted(Path(tmp).glob("sayfa-*.png")):
            o=subprocess.run([tess,str(page),"stdout","-l","tur+eng"],capture_output=True,text=True,timeout=180,check=False)
            if o.returncode == 0: parts.append(o.stdout)
    text="\n".join(parts).strip()
    if not text: raise ValueError("OCR metin çıkaramadı. Görüntüyü netleştirip tekrar deneyin.")
    return text


def num_value(value: str):
    s = value.strip().replace(" ", "")
    if not s: return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts[-1]) == 3 and all(part.isdigit() for part in parts)):
            s = s.replace(".", "")
    try: return Decimal(s)
    except InvalidOperation: return None


def xlsx_write(path: Path, rows: list[dict[str, str]]) -> None:
    """Write a small valid XLSX workbook using only Python's standard library."""
    headers = ["Durum", "Belge türü", "Tarih", "Firma / satıcı", "VKN / TCKN", "Ara toplam", "KDV tutarı", "Genel toplam", "Para birimi", "Kaynak dosya"]
    data = [headers] + [[r.get(k, "") for k in KEYS] for r in rows]
    def col(n: int) -> str:
        out = ""
        while n:
            n, rem = divmod(n - 1, 26); out = chr(65 + rem) + out
        return out
    sheet = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>']
    for ri, row in enumerate(data, 1):
        sheet.append(f'<row r="{ri}">')
        for ci, value in enumerate(row, 1):
            ref = f"{col(ci)}{ri}"
            numeric = ri > 1 and ci in (6, 7, 8) and num_value(str(value)) is not None
            excel_date = None
            if ri > 1 and ci == 3 and value:
                try:
                    parsed = dt.date.fromisoformat(str(value))
                    excel_date = (parsed - dt.date(1899, 12, 30)).days
                except ValueError:
                    pass
            if excel_date is not None:
                sheet.append(f'<c r="{ref}" s="3"><v>{excel_date}</v></c>')
            elif numeric:
                n = num_value(str(value)); sheet.append(f'<c r="{ref}" s="2"><v>{n}</v></c>')
            else:
                s = html.escape(str(value), quote=False)
                style = ' s="1"' if ri == 1 else ""
                sheet.append(f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{s}</t></is></c>')
        sheet.append("</row>")
    sheet.append("</sheetData><autoFilter ref=\"A1:J" + str(max(1, len(data))) + "\"/></worksheet>")
    files = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        "_rels/.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Belgeler" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd.mm.yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF255B50"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        "xl/worksheets/sheet1.xml": "".join(sheet),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, value in files.items(): z.writestr(name, value)


class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title(f"{APP_NAME} · {VERSION}"); self.geometry("1180x650"); self.minsize(900, 480)
        self.rows: list[dict[str, str]] = []; self.paths: list[Path] = []; self.pending_count = 0
        self.configure(bg="#f5f6f3")
        top = ttk.Frame(self, padding=(20, 14)); top.pack(fill="x")
        ttk.Label(top, text=APP_NAME, font=("Segoe UI", 19, "bold")).pack(side="left")
        ttk.Label(top, text=f"Sürüm {VERSION}  ·  Yerel işlem", foreground="#52645f").pack(side="right")
        ttk.Label(self, text="1. Belgeleri ekle     ›     2. Okunan bilgileri kontrol et     ›     3. Excel dosyasını oluştur", padding=(20, 0, 20, 14), font=("Segoe UI", 10)).pack(anchor="w")
        bar = ttk.Frame(self, padding=(20, 0, 20, 12)); bar.pack(fill="x")
        ttk.Button(bar, text="Dosya ekle", command=self.choose_files).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Klasör ekle", command=self.choose_folder).pack(side="left", padx=(0, 8))
        self.retry_button=ttk.Button(bar, text="Se\u00e7ileni tekrar dene", command=self.retry_selected); self.retry_button.pack(side="left", padx=(0, 8)); self.retry_button.state(["disabled"])
        self.open_button=ttk.Button(bar, text="Belgeyi a\u00e7", command=self.open_selected); self.open_button.pack(side="left", padx=(0, 8)); self.open_button.state(["disabled"])
        self.delete_button=ttk.Button(bar, text="Se\u00e7ileni sil", command=self.delete_selected); self.delete_button.pack(side="left", padx=(0, 8)); self.delete_button.state(["disabled"])
        self.export_button=ttk.Button(bar, text="Excel olu\u015ftur", command=self.export); self.export_button.pack(side="right"); self.export_button.state(["disabled"])
        self.status = tk.StringVar(value="PDF, PNG veya JPG/JPEG dosyaları ekleyin.")
        ttk.Label(self, textvariable=self.status, padding=(20, 5)).pack(fill="x")
        ttk.Label(self, text="Sar\u0131 sat\u0131rlar\u0131 kontrol edin. H\u00fccreyi d\u00fczeltmek i\u00e7in \u00e7ift t\u0131klay\u0131n; kaynak belgeyi a\u00e7mak i\u00e7in sat\u0131r\u0131 se\u00e7in.", foreground="#52645f", padding=(20, 0, 20, 8)).pack(anchor="w")
        frame = ttk.Frame(self, padding=(20, 0, 20, 20)); frame.pack(fill="both", expand=True)
        display_order=("status","source","kind","date","vendor","tax_id","subtotal","vat","total","currency")
        self.tree = ttk.Treeview(frame, columns=KEYS, displaycolumns=display_order, show="headings", selectmode="extended")
        column_widths={"status":150,"source":180,"kind":80,"date":95,"vendor":180,"tax_id":105,"subtotal":95,"vat":80,"total":100,"currency":70}
        for key, title in zip(KEYS, COLS):
            self.tree.heading(key, text=title); self.tree.column(key, width=column_widths[key], minwidth=60, stretch=True)
        self.tree.tag_configure("bad", background="#fff0e9"); self.tree.tag_configure("review", background="#fff8df")
        y = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview); x = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set, xscrollcommand=x.set); self.tree.grid(row=0,column=0,sticky="nsew"); y.grid(row=0,column=1,sticky="ns"); x.grid(row=1,column=0,sticky="ew"); frame.rowconfigure(0,weight=1); frame.columnconfigure(0,weight=1)
        self.tree.bind("<Double-1>", self.edit_cell)
        self.tree.bind("<<TreeviewSelect>>", self.selection_changed)
        self.tree.bind("<Control-v>", lambda e: self.paste_cell())
        self.tree.bind("<Button-3>", lambda e: self.edit_cell(e))
        self.tree.bind("<Delete>", lambda e: self.delete_selected())

    def choose_files(self):
        names = filedialog.askopenfilenames(title="Belgeleri seçin", filetypes=[("Desteklenen belgeler", "*.pdf *.png *.jpg *.jpeg")])
        self.add_paths([Path(n) for n in names])
    def choose_folder(self):
        folder = filedialog.askdirectory(title="Belge klasörünü seçin")
        if folder: self.add_paths([p for p in Path(folder).rglob("*") if p.is_file()])
    def add_paths(self, paths):
        paths = [Path(p) for p in paths]
        ignored = sum(1 for p in paths if p.suffix.lower() not in SUPPORTED)
        paths = [p for p in paths if p.suffix.lower() in SUPPORTED]
        known = {str(p) for p in self.paths}; fresh = [p for p in paths if str(p) not in known]
        if not fresh:
            if ignored:
                self.status.set(f"Yeni belge eklenmedi · {ignored} desteklenmeyen dosya atlandı.")
            elif paths:
                self.status.set("Yeni belge eklenmedi · seçilen belgeler zaten listede.")
            else:
                self.status.set("Seçilen konumda PDF, PNG veya JPG/JPEG belgesi bulunamadı.")
            return
        self.paths.extend(fresh)
        jobs=[]
        for p in fresh:
            idx=len(self.rows)
            self.rows.append({"status":"Sırada", "kind":"", "date":"", "vendor":"", "tax_id":"", "subtotal":"", "vat":"", "total":"", "currency":"", "source":p.name})
            jobs.append((idx,p))
        self.refresh(); self.process(jobs, ignored=ignored)
    def refresh_controls(self):
        self.export_button.state(["!disabled"] if self.rows and self.pending_count == 0 else ["disabled"])
        self.update_retry_state()

    def process(self, paths, ignored=0):
        if not paths: return
        self.pending_count += len(paths)
        self.refresh_controls()
        def worker():
            for idx,p in paths:
                self.after(0, lambda p=p: self.status.set(f"\u0130\u015fleniyor: {p.name}"))
                try: data = extract(p)
                except Exception as e: data = {**self.rows[idx], "status":f"Hata: {e}"}
                self.rows[idx].update(data)
                self.pending_count = max(0, self.pending_count - 1)
                self.after(0, self.refresh)
                self.after(0, self.refresh_controls)
            message = f"\u0130\u015flem tamamland\u0131 · {len(self.rows)} belge. Sar\u0131 alanlar\u0131 kontrol edin."
            if ignored: message += f" {ignored} desteklenmeyen dosya atland\u0131."
            self.after(0, lambda: self.status.set(message))
        threading.Thread(target=worker, daemon=True).start()

    def selection_changed(self, _=None):
        self.update_retry_state()
        selected = self.tree.selection()
        if len(selected) == 1:
            row = self.rows[int(selected[0])]
            if str(row["status"]).startswith("Hata"):
                self.status.set(f"{row['source']}: {row['status']}")

    def update_retry_state(self):
        selected = self.tree.selection()
        bad = any(str(self.rows[int(i)]["status"]).startswith("Hata") for i in selected)
        self.retry_button.state(["!disabled"] if bad else ["disabled"])
        self.open_button.state(["!disabled"] if len(selected) == 1 else ["disabled"])
        can_delete = bool(selected) and self.pending_count == 0
        self.delete_button.state(["!disabled"] if can_delete else ["disabled"])

    def delete_selected(self):
        selected = sorted((int(i) for i in self.tree.selection()), reverse=True)
        if not selected or self.pending_count:
            return
        count = len(selected)
        if not messagebox.askyesno(APP_NAME, f"Se\u00e7ili {count} kay\u0131t tablodan silinsin mi? Kaynak belgeleriniz silinmez."):
            return
        for i in selected:
            self.rows.pop(i)
            self.paths.pop(i)
        self.refresh()
        self.refresh_controls()
        self.status.set(f"{count} kay\u0131t tablodan silindi. Kaynak belgeler korundu.")

    def open_selected(self):
        selected = self.tree.selection()
        if len(selected) != 1: return
        path = self.paths[int(selected[0])]
        try:
            os.startfile(str(path))
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Belge a\u00e7\u0131lamad\u0131.\\n\\n{path}\\n\\nAyr\u0131nt\u0131: {e}")
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i,r in enumerate(self.rows):
            tag = "bad" if str(r["status"]).startswith("Hata") else ("review" if "Kontrol" in r["status"] else "")
            self.tree.insert("", "end", iid=str(i), values=[r.get(k,"") for k in KEYS], tags=(tag,))
    def retry_selected(self):
        items = [int(i) for i in self.tree.selection() if str(self.rows[int(i)]["status"]).startswith("Hata")]
        for i in items: self.rows[i]["status"]="Sırada"
        self.refresh(); self.process([(i,self.paths[i]) for i in items])
    def edit_cell(self, event):
        item = self.tree.identify_row(event.y); column = self.tree.identify_column(event.x)
        if not item or not column: return
        ci = int(column[1:])-1
        displayed = tuple(self.tree.cget("displaycolumns"))
        key = displayed[ci] if ci < len(displayed) else KEYS[ci]
        if key == "source": return
        box = self.tree.bbox(item, column)
        if not box: return
        x,y,w,h=box; old=self.rows[int(item)].get(key,""); entry=ttk.Entry(self.tree); entry.place(x=x,y=y,width=w,height=h); entry.insert(0,old); entry.select_range(0,"end"); entry.focus()
        def save(_=None):
            self.rows[int(item)][key]=entry.get().strip(); entry.destroy(); self.refresh()
        entry.bind("<Return>",save); entry.bind("<FocusOut>",save); entry.bind("<Escape>",lambda e:entry.destroy())
    def paste_cell(self):
        sel=self.tree.selection()
        if not sel: return
        try:
            col=self.tree.identify_column(self.tree.winfo_pointerx()-self.tree.winfo_rootx()); ci=int(col[1:])-1
            displayed=tuple(self.tree.cget("displaycolumns")); key=displayed[ci] if ci < len(displayed) else KEYS[ci]
            self.rows[int(sel[0])][key]=self.clipboard_get().strip(); self.refresh()
        except Exception: pass
    def export(self):
        if self.pending_count:
            messagebox.showinfo(APP_NAME,"Belgeler hen\u00fcz i\u015fleniyor. \u0130\u015flem tamamlan\u0131nca Excel olu\u015fturabilirsiniz."); return
        if not self.rows: messagebox.showinfo(APP_NAME,"\u00d6nce belge ekleyin."); return
        failures=[r for r in self.rows if str(r.get("status", "")).startswith("Hata")]
        if failures and not messagebox.askyesno(APP_NAME, f"{len(failures)} belge okunamad\u0131. Hata sat\u0131rlar\u0131yla birlikte Excel yine de olu\u015fturulsun mu?"): return
        initial_dir=Path.home()/"Documents"
        if not initial_dir.is_dir(): initial_dir=Path.home()
        path=filedialog.asksaveasfilename(title="Excel dosyasını kaydet",defaultextension=".xlsx",initialfile="Faturalar.xlsx",initialdir=str(initial_dir),filetypes=[("Excel çalışma kitabı","*.xlsx")])
        if not path: return
        target=Path(path)
        if target.exists() and not messagebox.askyesno(APP_NAME,"Bu dosya zaten var. Üzerine yazılsın mı?"): return
        try: xlsx_write(target,self.rows); self.status.set(f"Excel kaydedildi: {target}"); messagebox.showinfo(APP_NAME,f"Excel dosyası oluşturuldu.\n\n{target}")
        except Exception as e: messagebox.showerror(APP_NAME,f"Excel oluşturulamadı. Başka bir konum seçip tekrar deneyin.\n\nAyrıntı: {e}")

if __name__ == "__main__":
    App().mainloop()
