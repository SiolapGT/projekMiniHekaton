"""
Challenge 2: RPA Challenge OCR (Invoice Extraction)
URL: https://rpachallengeocr.azurewebsites.net/

Fitur utama:
1. Membuka browser terlihat (headless=False), mengambil header resmi dari /invoices/example.csv,
   dan mengklik tombol START sambil mengambil waktu server (HTTP Date header dari /seed).
2. Membaca seluruh baris tabel lintas halaman pagination (Next) tanpa mengubah urutan baris.
3. Memfilter hanya baris dengan Due Date <= hari ini (sesuai aturan challenge).
4. Mengunduh gambar invoice (.jpg) dan mengekstrak:
   - InvoiceNo
   - InvoiceDate (dikonversi ke DD-MM-YYYY)
   - CompanyName (Sit Amet Corp. / Aenean LLC)
   - TotalDue (2 desimal tanpa simbol mata uang & koma ribuan, diverifikasi silang dengan Subtotal + Tax)
   menggunakan RapidOCR (tanpa perlu install Tesseract eksternal).
5. Menyimpan CSV dengan format identik example.csv (header: ID,DueDate,InvoiceNo,InvoiceDate,CompanyName,TotalDue)
   dan langsung mengunggahnya ke tombol SUBMIT pada halaman terakhir.
"""

from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass
from datetime import date, datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
import re
import sys
import time
from typing import Dict, List, Optional, Sequence, Tuple
from urllib.parse import urljoin

from PIL import Image
from playwright.sync_api import sync_playwright
from rapidocr_onnxruntime import RapidOCR

CHALLENGE_URL = "https://rpachallengeocr.azurewebsites.net/"
EXAMPLE_CSV_URL = urljoin(CHALLENGE_URL, "/invoices/example.csv")
DEFAULT_HEADERS = ["ID", "DueDate", "InvoiceNo", "InvoiceDate", "CompanyName", "TotalDue"]

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
INVOICES_DIR = DATA_DIR / "invoices"
OUTPUT_DIR = BASE_DIR / "output"

MONTH_MAP: Dict[str, int] = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}


@dataclass
class OCRBox:
    text: str
    score: float
    x_min: float
    y_min: float
    x_max: float
    y_max: float

    @property
    def cx(self) -> float:
        return (self.x_min + self.x_max) / 2.0

    @property
    def cy(self) -> float:
        return (self.y_min + self.y_max) / 2.0


@dataclass
class TableInvoiceRow:
    index: str
    row_id: str
    due_date_str: str
    due_date: date
    invoice_url: str


@dataclass
class ExtractedInvoice:
    invoice_no: str
    invoice_date: str
    company_name: str
    total_due: str


def parse_money_amount(raw: str) -> Optional[float]:
    """Konversi teks nominal uang (mis. '$17,310.00' atau '9778.40') menjadi float."""
    if not raw:
        return None
    cleaned = raw.strip()
    # Ambil bagian yang menyerupai nominal uang
    m = re.search(r"[$€]?\s*(\d[\d,.\s]*\d|\d+)", cleaned)
    if not m:
        return None
    num = m.group(1).strip()
    # Hilangkan spasi di sekitar titik desimal (mis. '17,310. 00' -> '17,310.00')
    num = re.sub(r"\s*\.\s*", ".", num)
    # Jika ada spasi diikuti tepat 2 digit di akhir (mis. '17,310 00'), anggap desimal
    num = re.sub(r"\s+(\d{2})$", r".\1", num)
    num = num.replace(" ", "")

    # Tangani koma ribuan vs koma desimal
    if "," in num and "." in num:
        num = num.replace(",", "")
    elif "," in num:
        if re.search(r",\d{2}$", num):
            num = num.replace(",", ".")
        else:
            num = num.replace(",", "")

    try:
        return float(num)
    except ValueError:
        return None


def parse_invoice_date_to_ddmmyyyy(texts: Sequence[str]) -> Optional[str]:
    """
    Ekstrak tanggal invoice dari teks OCR dan ubah menjadi DD-MM-YYYY.
    Mendukung:
    - Template Sit Amet Corp.: 'Jun 30, 2019' / 'Date: Jul 1, 2019'
    - Template Aenean LLC: '2019-06-28'
    - Fallback: 'DD-MM-YYYY' atau 'DD/MM/YYYY'
    """
    combined = "\n".join(texts)

    # 1. Format YYYY-MM-DD (Aenean LLC)
    m_iso = re.search(r"\b(20\d{2}|19\d{2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\b", combined)
    if m_iso:
        yyyy, mm, dd = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        if 1 <= mm <= 12 and 1 <= dd <= 31:
            return f"{dd:02d}-{mm:02d}-{yyyy:04d}"

    # 2. Format MMM D, YYYY (Sit Amet Corp., mis. 'Jun 30, 2019' atau 'Date:Jun30,2019')
    m_text = re.search(
        r"(?:Date\s*:?\s*|\b)(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})\s*[,.\s]+\s*(20\d{2}|19\d{2})\b",
        combined,
        flags=re.IGNORECASE,
    )
    if m_text:
        mon_key = m_text.group(1)[:3].lower()
        dd = int(m_text.group(2))
        yyyy = int(m_text.group(3))
        mm = MONTH_MAP[mon_key]
        return f"{dd:02d}-{mm:02d}-{yyyy:04d}"

    # 3. Fallback DD-MM-YYYY
    m_dmy = re.search(r"\b(\d{1,2})\s*[-/]\s*(\d{1,2})\s*[-/]\s*(20\d{2}|19\d{2})\b", combined)
    if m_dmy:
        dd, mm, yyyy = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if 1 <= mm <= 12 and 1 <= dd <= 31:
            return f"{dd:02d}-{mm:02d}-{yyyy:04d}"

    return None


def find_value_right_of_label(
    boxes: Sequence[OCRBox],
    label_pattern: str,
    exclude_pattern: Optional[str] = None,
    min_y_ratio: float = 0.0,
    img_height: int = 1000,
) -> Optional[float]:
    """Cari nilai angka pada baris horizontal yang sama di sebelah kanan label (mis. Total / Subtotal / Tax)."""
    label_re = re.compile(label_pattern, re.IGNORECASE)
    excl_re = re.compile(exclude_pattern, re.IGNORECASE) if exclude_pattern else None

    for b in boxes:
        if b.cy < img_height * min_y_ratio:
            continue
        txt = b.text.strip()
        if excl_re and excl_re.search(txt):
            continue
        if not label_re.search(txt):
            continue

        # Cek apakah angka sudah menyatu di dalam box label yang sama (mis. 'Total: $17,310.00')
        after_label = label_re.sub("", txt, count=1).strip()
        inline_val = parse_money_amount(after_label)
        if inline_val is not None and re.search(r"\d", after_label):
            return inline_val

        # Cari box angka pada garis Y yang sejajar di sebelah kanan label
        row_height = max(24.0, (b.y_max - b.y_min) * 1.35)
        right_candidates: List[Tuple[float, OCRBox]] = []
        for other in boxes:
            if other is b:
                continue
            if other.cx <= b.cx:
                continue
            if abs(other.cy - b.cy) <= row_height:
                right_candidates.append((other.x_min, other))

        right_candidates.sort(key=lambda item: item[0])
        if right_candidates:
            joined_right = " ".join(item[1].text for item in right_candidates)
            val = parse_money_amount(joined_right)
            if val is not None:
                return val

    return None


def extract_invoice_with_ocr(ocr_engine: RapidOCR, image_path: Path) -> ExtractedInvoice:
    """Jalankan RapidOCR pada gambar invoice dan ekstrak ke-4 field yang diminta."""
    with Image.open(image_path) as im:
        width, height = im.size

    raw_result, _ = ocr_engine(str(image_path))
    if not raw_result:
        raise RuntimeError(f"OCR tidak menemukan teks pada gambar: {image_path}")

    boxes: List[OCRBox] = []
    for item in raw_result:
        pts, text, score = item[0], str(item[1]).strip(), float(item[2])
        xs = [float(p[0]) for p in pts]
        ys = [float(p[1]) for p in pts]
        boxes.append(
            OCRBox(
                text=text,
                score=score,
                x_min=min(xs),
                y_min=min(ys),
                x_max=max(xs),
                y_max=max(ys),
            )
        )

    # Urutkan dari atas ke bawah, kiri ke kanan untuk pembacaan baris natural
    boxes.sort(key=lambda b: (round(b.cy / 12.0), b.x_min))
    ordered_texts = [b.text for b in boxes]
    full_text = "\n".join(ordered_texts)
    compact_lower = re.sub(r"[^a-z0-9]+", "", full_text.lower())

    # 1. CompanyName (tahan terhadap spasi hilang seperti 'SitAmetCorp' / 'AeneanLLC')
    if "sitamet" in compact_lower or "ametavenue" in compact_lower:
        company_name = "Sit Amet Corp."
    elif "aenean" in compact_lower or "nuncst" in compact_lower:
        company_name = "Aenean LLC"
    else:
        # Fallback: teks judul di pojok kiri atas selain INVOICE / ACME / Bill To
        top_left = [
            b.text
            for b in boxes
            if b.cx < width * 0.5
            and b.cy < height * 0.25
            and not re.search(r"invoice|bill\s*to|acme", b.text, re.IGNORECASE)
        ]
        if not top_left:
            raise RuntimeError(f"Gagal mengenali CompanyName pada {image_path.name}")
        company_name = top_left[0].strip()

    # 2. InvoiceNo (wajib ada '#' pada regex agar tidak mencocokkan judul besar 'INVOICE' lintas baris)
    top_right_texts = [b.text for b in boxes if b.cx > width * 0.45 and b.cy < height * 0.35]
    top_right_joined = "\n".join(top_right_texts)
    top_text = "\n".join(b.text for b in boxes if b.cy < height * 0.45)
    invoice_no: Optional[str] = None
    # Pola 'Invoice #284228' / 'Invoice#284213' (Aenean LLC) atau '# 11577' (Sit Amet Corp.)
    m_inv = (
        re.search(r"Invoice[ \t]*#[ \t]*(\d{4,8})\b", top_right_joined, flags=re.IGNORECASE)
        or re.search(r"#[ \t]*(\d{4,8})\b", top_right_joined)
        or re.search(r"Invoice[ \t]*#[ \t]*(\d{4,8})\b", top_text, flags=re.IGNORECASE)
        or re.search(r"#[ \t]*(\d{4,8})\b", top_text)
    )
    if m_inv:
        invoice_no = m_inv.group(1)
    else:
        # Fallback koordinat kanan-atas (hindari tahun 19xx/20xx, tanggal, & nomor PO)
        for b in boxes:
            if b.cx > width * 0.5 and b.cy < height * 0.32:
                if re.search(r"\bPO\b|\d{4}-\d{2}-\d{2}|[$€]", b.text, re.IGNORECASE):
                    continue
                for tok in re.findall(r"\b(\d{4,8})\b", b.text):
                    if len(tok) == 4 and (tok.startswith("19") or tok.startswith("20")):
                        continue
                    invoice_no = tok
                    break
                if invoice_no:
                    break

    if not invoice_no:
        raise RuntimeError(f"Gagal mengekstrak InvoiceNo pada {image_path.name}. Teks:\n{full_text}")

    # 3. InvoiceDate (DD-MM-YYYY) — prioritaskan teks area header atas
    top_ordered_texts = [b.text for b in boxes if b.cy < height * 0.45]
    invoice_date = parse_invoice_date_to_ddmmyyyy(top_ordered_texts) or parse_invoice_date_to_ddmmyyyy(ordered_texts)
    if not invoice_date:
        raise RuntimeError(f"Gagal mengekstrak InvoiceDate pada {image_path.name}. Teks:\n{full_text}")

    # 4. TotalDue (2 angka desimal, diverifikasi silang dengan Subtotal + Tax)
    total_val = find_value_right_of_label(
        boxes,
        label_pattern=r"^\s*Total\s*:?\s*$",
        exclude_pattern=r"subtotal|\(€\)|\(\$\)",
        min_y_ratio=0.35,
        img_height=height,
    )
    if total_val is None:
        total_val = find_value_right_of_label(
            boxes,
            label_pattern=r"Balance\s*Due\s*:?",
            min_y_ratio=0.10,
            img_height=height,
        )

    subtotal_val = find_value_right_of_label(
        boxes,
        label_pattern=r"Subtotal\s*:?",
        min_y_ratio=0.35,
        img_height=height,
    )
    tax_val = find_value_right_of_label(
        boxes,
        label_pattern=r"(?:Sales\s*)?Tax\s*\(\s*\d+%\s*\)\s*:?",
        min_y_ratio=0.35,
        img_height=height,
    )

    # Verifikasi silang matematis: Total == Subtotal + Tax
    if subtotal_val is not None and tax_val is not None:
        computed_total = round(subtotal_val + tax_val, 2)
        if total_val is None or abs(total_val - computed_total) > 0.05:
            total_val = computed_total

    # Fallback matematis jika label 'Total:' terlewat OCR namun angka Subtotal, Tax (20%), dan Total terbaca
    if total_val is None:
        summary_amounts: List[Tuple[float, float]] = []
        for b in boxes:
            if b.cx > width * 0.45 and b.cy > height * 0.35:
                if re.search(r"[$€]|\d+[.,]\d{2}\b", b.text):
                    amt = parse_money_amount(b.text)
                    if amt is not None and amt > 0:
                        summary_amounts.append((b.cy, amt))
        vals = [amt for _, amt in summary_amounts]
        # Cek pasangan Subtotal + Tax == Total (ambil hasil terbesar jika ada penjumlahan item -> Subtotal)
        matching_totals: List[float] = []
        for i in range(len(vals)):
            for j in range(i + 1, len(vals)):
                s = round(vals[i] + vals[j], 2)
                for k in range(len(vals)):
                    if k != i and k != j and abs(vals[k] - s) <= 0.05:
                        matching_totals.append(vals[k])
        if matching_totals:
            total_val = max(matching_totals)
        # Cek pasangan Subtotal * 1.20 == Total
        if total_val is None:
            for v1 in vals:
                for v2 in vals:
                    if v2 > v1 and abs(round(v1 * 1.20, 2) - v2) <= 0.05:
                        total_val = v2
                        break
                if total_val is not None:
                    break
        # Fallback terakhir: nominal uang paling bawah di kolom ringkasan kanan
        if total_val is None and summary_amounts:
            summary_amounts.sort(key=lambda item: item[0])
            total_val = summary_amounts[-1][1]

    if total_val is None:
        raise RuntimeError(f"Gagal mengekstrak TotalDue pada {image_path.name}. Teks:\n{full_text}")

    return ExtractedInvoice(
        invoice_no=invoice_no,
        invoice_date=invoice_date,
        company_name=company_name,
        total_due=f"{total_val:.2f}",
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Otomatisasi Challenge 2 - RPA Challenge OCR (Playwright + RapidOCR)"
    )
    parser.add_argument(
        "--auto-close",
        action="store_true",
        help="Tutup browser otomatis setelah selesai (default: tetap buka untuk screenshot).",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    INVOICES_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("=" * 68)
    print("CHALLENGE 2: RPA CHALLENGE OCR (Python + Playwright + RapidOCR)")
    print("=" * 68)

    print("[INFO] Menginisialisasi engine RapidOCR...")
    ocr_engine = RapidOCR()

    with sync_playwright() as p:
        browser = None
        for channel in ("chrome", "msedge"):
            try:
                print(f"[INFO] Membuka browser ({channel})...")
                browser = p.chromium.launch(channel=channel, headless=False)
                break
            except Exception:
                continue
        if browser is None:
            browser = p.chromium.launch(headless=False)
        context = browser.new_context(viewport={"width": 1440, "height": 950})
        page = context.new_page()

        print(f"[INFO] Membuka {CHALLENGE_URL} ...")
        page.goto(CHALLENGE_URL, wait_until="domcontentloaded", timeout=60000)
        page.locator("#start").wait_for(state="visible", timeout=30000)

        # 1. Unduh & verifikasi header example.csv langsung dari server
        csv_headers = list(DEFAULT_HEADERS)
        example_resp = context.request.get(EXAMPLE_CSV_URL)
        if example_resp.ok:
            example_text = example_resp.text()
            (DATA_DIR / "example.csv").write_text(example_text, encoding="utf-8")
            first_line = example_text.splitlines()[0].strip()
            if first_line:
                csv_headers = [h.strip() for h in first_line.split(",")]
            print(f"[OK] Format header dari example.csv: {','.join(csv_headers)}")

        # 2. Klik START dan tangkap response /seed untuk sinkronisasi tabel & tanggal server
        print("[INFO] Mengklik tombol START...")
        t0 = time.perf_counter()
        with page.expect_response(
            lambda r: "/seed" in r.url and r.status == 200, timeout=20000
        ) as seed_info:
            page.locator("#start").click()

        seed_resp = seed_info.value
        # Tunggu #hash terisi oleh callback AJAX seedTable(true)
        page.wait_for_function(
            "() => (document.querySelector('#hash')?.value || '').length > 0",
            timeout=10000,
        )

        # Gunakan tanggal server dari HTTP header Date jika tersedia agar bebas selisih zona waktu
        today_date = datetime.now(timezone.utc).date()
        server_date_hdr = seed_resp.headers.get("date")
        if server_date_hdr:
            try:
                today_date = parsedate_to_datetime(server_date_hdr).date()
            except Exception:
                today_date = datetime.now().date()
        print(f"[INFO] Tanggal acuan filter (Due Date <= Today): {today_date.strftime('%d-%m-%Y')}")

        # 3. Baca seluruh baris tabel lintas halaman pagination sesuai urutan asli
        all_rows: List[TableInvoiceRow] = []
        page_num = 1
        while True:
            page.locator("#tableSandbox tbody tr").first.wait_for(state="visible", timeout=10000)
            raw_rows = page.evaluate(
                """() => {
                    return Array.from(document.querySelectorAll('#tableSandbox tbody tr')).map(tr => {
                        const tds = tr.querySelectorAll('td');
                        if (tds.length < 4) return null;
                        const link = tds[3].querySelector('a');
                        return {
                            index: tds[0].innerText.trim(),
                            row_id: tds[1].innerText.trim(),
                            due_date_str: tds[2].innerText.trim(),
                            href: link ? link.getAttribute('href') : ''
                        };
                    }).filter(Boolean);
                }"""
            )

            print(f"[INFO] Halaman tabel {page_num}: ditemukan {len(raw_rows)} baris")
            for r in raw_rows:
                due_dt = datetime.strptime(r["due_date_str"], "%d-%m-%Y").date()
                all_rows.append(
                    TableInvoiceRow(
                        index=r["index"],
                        row_id=r["row_id"],
                        due_date_str=r["due_date_str"],
                        due_date=due_dt,
                        invoice_url=urljoin(CHALLENGE_URL, r["href"]),
                    )
                )

            next_btn = page.locator("#tableSandbox_next")
            next_cls = next_btn.get_attribute("class") or ""
            if "disabled" in next_cls.split():
                break

            prev_first_id = raw_rows[0]["row_id"] if raw_rows else ""
            next_btn.click()
            page.wait_for_function(
                "(prevId) => document.querySelector('#tableSandbox tbody tr td:nth-child(2)')?.innerText.trim() !== prevId",
                arg=prev_first_id,
                timeout=10000,
            )
            page_num += 1

        # 4. Filter baris yang Due Date-nya sudah lewat atau hari ini (pertahankan urutan asli!)
        eligible_rows = [r for r in all_rows if r.due_date <= today_date]
        print(
            f"[OK] Total baris tabel: {len(all_rows)} | "
            f"Memenuhi syarat (Due Date <= {today_date.strftime('%d-%m-%Y')}): {len(eligible_rows)}"
        )

        # 5. Unduh tiap gambar invoice & jalankan OCR (dengan cache per URL gambar)
        ocr_cache: Dict[str, ExtractedInvoice] = {}
        csv_rows: List[List[str]] = []

        for r in eligible_rows:
            if r.invoice_url not in ocr_cache:
                img_name = Path(r.invoice_url).name or f"{r.row_id}.jpg"
                img_path = INVOICES_DIR / img_name
                resp = context.request.get(r.invoice_url)
                if not resp.ok:
                    raise RuntimeError(f"Gagal mengunduh invoice {r.invoice_url}: HTTP {resp.status}")
                img_path.write_bytes(resp.body())
                ocr_cache[r.invoice_url] = extract_invoice_with_ocr(ocr_engine, img_path)

            ext = ocr_cache[r.invoice_url]
            row_values = [
                r.row_id,
                r.due_date_str,
                ext.invoice_no,
                ext.invoice_date,
                ext.company_name,
                ext.total_due,
            ]
            csv_rows.append(row_values)
            print(
                f"  -> #{r.index:<2} | ID={r.row_id} | Due={r.due_date_str} | "
                f"InvNo={ext.invoice_no} | InvDate={ext.invoice_date} | "
                f"{ext.company_name} | Total={ext.total_due}"
            )

        # 6. Tulis file CSV persis mengikuti format example.csv (CRLF, comma-separated, tanpa tanda kutip ekstra)
        csv_path = OUTPUT_DIR / "challenge2_submission.csv"
        with csv_path.open("w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f, delimiter=",", lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL)
            writer.writerow(csv_headers)
            writer.writerows(csv_rows)

        print(f"[OK] File CSV berhasil dibuat: {csv_path}")

        # 7. Upload CSV ke input[type="file"][name="csv"] (otomatis memicu AJAX POST /upload)
        page.locator("#submit").wait_for(state="visible", timeout=10000)
        file_input = page.locator('#submit input[type="file"][name="csv"]')

        print("[INFO] Mengunggah CSV untuk validasi...")
        with page.expect_response(lambda r: "/upload" in r.url, timeout=20000) as upload_info:
            file_input.set_input_files(str(csv_path))

        upload_resp = upload_info.value
        elapsed = time.perf_counter() - t0
        try:
            upload_result = upload_resp.json()
        except Exception:
            upload_result = upload_resp.text()

        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(1500)
        screenshot_path = OUTPUT_DIR / "challenge2_result.png"
        page.screenshot(path=str(screenshot_path), full_page=False)

        print("\n" + "=" * 68)
        print(f"[SELESAI] Proses OCR & Upload selesai dalam {elapsed:.2f} detik!")
        print(f"[RESPON SERVER] {upload_result}")
        print(f"[CSV OUTPUT]    {csv_path}")
        print(f"[SCREENSHOT]    {screenshot_path}")
        print("=" * 68)

        if not args.auto_close:
            input("\nBrowser dibiarkan terbuka agar kamu bisa cek/screenshot skor. Tekan ENTER untuk menutup... ")

        browser.close()

    return 0


if __name__ == "__main__":
    sys.exit(main())
