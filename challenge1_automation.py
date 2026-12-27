"""
Challenge 1: The Automation Challenge
URL: https://www.theautomationchallenge.com/

Fitur utama:
1. Membuka browser terlihat (headless=False) dengan persistent profile (./browser_profile)
   sehingga kamu cukup Sign Up / Login satu kali saja.
2. Mengunduh file Excel resmi secara otomatis (atau memakai file Excel lokal lewat --excel).
3. Menangani field Bubble.io yang selalu berpindah posisi, ukuran, selector, dan letak label
   setiap kali klik Submit (50 baris) menggunakan pencocokan container DOM + geometri 2D.
4. Jika muncul popup CAPTCHA / reCAPTCHA, script TIDAK melakukan bypass otomatis melainkan
   berhenti sejenak agar kamu bisa menyelesaikannya langsung di jendela browser.
5. Menyimpan screenshot hasil akhir ke folder output/ dan menahan browser tetap terbuka
   agar kamu bisa mengambil screenshot skor.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
from pathlib import Path
import re
import sys
import time
from typing import Dict, List, Optional

import openpyxl
from playwright.sync_api import (
    BrowserContext,
    Download,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

CHALLENGE_URL = "https://www.theautomationchallenge.com/"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
PROFILE_DIR = BASE_DIR / "browser_profile"

# 7 label resmi pada form The Automation Challenge
CANONICAL_FIELDS: List[str] = [
    "Company Name",
    "Address",
    "EIN",
    "Sector",
    "Automation Tool",
    "Annual Saving",
    "Date",
]

# Alias nama kolom Excel -> nama field di form web
FIELD_ALIASES: Dict[str, set[str]] = {
    "Company Name": {"companyname", "company"},
    "Address": {"address", "companyaddress", "streetaddress"},
    "EIN": {"ein", "employeridentificationnumber"},
    "Sector": {"sector", "industry"},
    "Automation Tool": {"automationtool", "tool", "rpatool"},
    "Annual Saving": {
        "annualsaving",
        "annualsavings",
        "annualautomationsaving",
        "annualautomationsavings",
        "saving",
        "savings",
    },
    "Date": {"date", "dateoffirstproject", "firstprojectdate", "projectdate"},
}


def normalize_key(text: object) -> str:
    """Normalisasi header kolom hanya menjadi huruf kecil alfanumerik."""
    if text is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(text).strip().lower())


def format_excel_cell(cell: openpyxl.cell.Cell) -> str:
    """Format nilai sel Excel agar sesuai teks yang diharapkan form."""
    val = cell.value
    if val is None:
        return ""
    if isinstance(val, (datetime, date)):
        fmt = (cell.number_format or "").lower()
        # Sesuaikan urutan tanggal jika format sel Excel spesifik
        if fmt and "y" in fmt and "m" in fmt and "d" in fmt:
            first_y = fmt.find("y")
            first_m = fmt.find("m")
            first_d = fmt.find("d")
            if first_y < first_m and first_y < first_d:
                return val.strftime("%Y-%m-%d")
            if first_d < first_m:
                return f"{val.day}/{val.month}/{val.year}"
        return f"{val.month}/{val.day}/{val.year}"
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).strip()


def load_excel_rows(excel_path: Path) -> List[Dict[str, str]]:
    """Baca seluruh baris data dari file Excel challenge."""
    if not excel_path.exists():
        raise FileNotFoundError(f"File Excel tidak ditemukan: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    header_row_idx: Optional[int] = None
    col_to_field: Dict[int, str] = {}

    # Cari baris header pada 15 baris pertama (antisipasi jika ada judul di baris atas)
    for r_idx in range(1, min(16, ws.max_row + 1)):
        candidate_map: Dict[int, str] = {}
        for c_idx in range(1, ws.max_column + 1):
            norm = normalize_key(ws.cell(row=r_idx, column=c_idx).value)
            if not norm:
                continue
            for canonical, aliases in FIELD_ALIASES.items():
                if norm in aliases and canonical not in candidate_map.values():
                    candidate_map[c_idx] = canonical
                    break
        if len(candidate_map) >= 5:
            header_row_idx = r_idx
            col_to_field = candidate_map
            break

    if header_row_idx is None or len(col_to_field) < len(CANONICAL_FIELDS):
        found_headers = [
            ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)
        ]
        raise ValueError(
            f"Gagal memetakan 7 kolom Excel secara lengkap. "
            f"Terpetakan: {list(col_to_field.values())}. Header baris 1: {found_headers}"
        )

    rows: List[Dict[str, str]] = []
    for r_idx in range(header_row_idx + 1, ws.max_row + 1):
        row_data: Dict[str, str] = {}
        non_empty = False
        for c_idx, field_name in col_to_field.items():
            formatted = format_excel_cell(ws.cell(row=r_idx, column=c_idx))
            if formatted:
                non_empty = True
            row_data[field_name] = formatted
        if non_empty:
            rows.append(row_data)

    wb.close()
    return rows


def download_challenge_excel(context: BrowserContext, page: Page, dest_path: Path) -> Path:
    """Klik tombol 'Download Excel Spreadsheet' di Bubble.io dan simpan file-nya."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    captured_downloads: List[Download] = []

    def on_download(dl: Download) -> None:
        captured_downloads.append(dl)

    page.on("download", on_download)
    context.on("page", lambda p: p.on("download", on_download))

    dl_btn = page.locator(
        "div.clickable-element:visible, a:visible, button:visible",
        has_text=re.compile(r"Download\s+Excel", re.IGNORECASE),
    ).first
    dl_btn.wait_for(state="visible", timeout=15000)
    print("[INFO] Mengunduh file Excel dari website...")
    dl_btn.click()

    deadline = time.time() + 25.0
    while not captured_downloads and time.time() < deadline:
        page.wait_for_timeout(200)

    if not captured_downloads:
        raise RuntimeError(
            "Gagal menangkap unduhan Excel otomatis. "
            "Kamu bisa mengunduhnya manual lalu jalankan dengan: --excel path_file.xlsx"
        )

    dl = captured_downloads[0]
    dl.save_as(str(dest_path))
    print(f"[OK] File Excel tersimpan di: {dest_path}")
    return dest_path


def detect_blocking_popup_or_captcha(page: Page) -> Optional[str]:
    """
    Deteksi apakah ada CAPTCHA / reCAPTCHA atau modal popup yang menghalangi form.
    PENTING: Tidak menyentuh/mengklik CAPTCHA; hanya mendeteksi agar user menyelesaikannya manual.
    Mengabaikan teks statis 'Beware of the random reCAPTCHA pop-up' di sidebar instruksi.
    """
    return page.evaluate(
        """() => {
            const isVisible = (el) => {
                if (!el) return false;
                let cur = el;
                while (cur && cur !== document.body) {
                    const st = window.getComputedStyle(cur);
                    if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                        return false;
                    }
                    cur = cur.parentElement;
                }
                const r = el.getBoundingClientRect();
                return r.width > 8 && r.height > 8;
            };

            // 1. Cek iframe CAPTCHA resmi (reCAPTCHA / hCaptcha / Turnstile)
            const iframes = Array.from(document.querySelectorAll('iframe'));
            for (const f of iframes) {
                const src = (f.getAttribute('src') || '').toLowerCase();
                const title = (f.getAttribute('title') || '').toLowerCase();
                if (
                    (src.includes('recaptcha') || src.includes('hcaptcha') || src.includes('turnstile') ||
                     title.includes('recaptcha') || title.includes('captcha')) &&
                    isVisible(f)
                ) {
                    return 'Terdeteksi iframe CAPTCHA/reCAPTCHA aktif';
                }
            }

            // 2. Cek Popup modal Bubble (.bubble-element.Popup atau dialog) yang sedang tampil
            const popups = Array.from(document.querySelectorAll('.bubble-element.Popup, [role="dialog"]'));
            for (const p of popups) {
                if (!isVisible(p)) continue;
                const txt = (p.innerText || '').trim();
                const lower = txt.toLowerCase();
                // Abaikan popup skor akhir / selesai challenge
                if (
                    lower.includes('success rate') ||
                    lower.includes('your score') ||
                    lower.includes('congratulations') ||
                    lower.includes('challenge completed')
                ) {
                    continue;
                }
                if (lower.includes('sign up') || lower.includes('or login') || lower.includes('password')) {
                    return 'LOGIN_MODAL';
                }
                if (
                    lower.includes('not a robot') ||
                    lower.includes('recaptcha') ||
                    lower.includes('captcha') ||
                    lower.includes('human')
                ) {
                    return 'Terdeteksi popup reCAPTCHA / verifikasi manusia';
                }
                if (txt.length > 0) {
                    return 'Terdeteksi popup modal: ' + txt.slice(0, 80).replace(/\\s+/g, ' ');
                }
            }

            // 3. Cek overlay backdrop Bubble (div.greyout) yang memblokir klik
            const greyouts = Array.from(document.querySelectorAll('div.greyout'));
            if (greyouts.some(isVisible)) {
                return 'Terdeteksi overlay popup / reCAPTCHA aktif (div.greyout)';
            }
            return null;
        }"""
    )


def is_challenge_completed(page: Page) -> Optional[str]:
    """Cek apakah layar hasil/skor akhir sudah muncul setelah 50 baris selesai."""
    return page.evaluate(
        """() => {
            const isVisible = (el) => {
                if (!el) return false;
                let cur = el;
                while (cur && cur !== document.body) {
                    const st = window.getComputedStyle(cur);
                    if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                        return false;
                    }
                    cur = cur.parentElement;
                }
                const r = el.getBoundingClientRect();
                return r.width > 5 && r.height > 5;
            };

            const texts = Array.from(document.querySelectorAll('div.bubble-element.Text, h1, h2, h3, p'))
                .filter(isVisible)
                .map(el => (el.innerText || '').trim())
                .filter(Boolean);

            const combined = texts.join(' | ');
            const lower = combined.toLowerCase();
            if (
                lower.includes('success rate') ||
                lower.includes('your score') ||
                lower.includes('congratulations') ||
                lower.includes('challenge completed')
            ) {
                return combined.slice(0, 300);
            }
            return null;
        }"""
    )


def is_submit_visible(page: Page) -> bool:
    """Cek apakah tombol Submit untuk ronde aktif sudah terlihat."""
    return bool(
        page.evaluate(
            """() => {
                const isVisible = (el) => {
                    if (!el) return false;
                    let cur = el;
                    while (cur && cur !== document.body) {
                        const st = window.getComputedStyle(cur);
                        if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                            return false;
                        }
                        cur = cur.parentElement;
                    }
                    const r = el.getBoundingClientRect();
                    return r.width > 10 && r.height > 10;
                };
                const els = Array.from(
                    document.querySelectorAll('button, input[type="submit"], div.clickable-element, [role="button"]')
                );
                return els.some(el => isVisible(el) && (el.innerText || el.value || '').trim().toLowerCase() === 'submit');
            }"""
        )
    )


def launch_persistent_browser(playwright_instance, profile_dir: Path) -> BrowserContext:
    """Buka browser terlihat dengan profil persisten (prioritaskan Chrome/Edge sistem -> fallback Chromium)."""
    common_kwargs = dict(
        user_data_dir=str(profile_dir),
        headless=False,
        accept_downloads=True,
        viewport={"width": 1440, "height": 950},
    )
    for channel in ("chrome", "msedge"):
        try:
            print(f"[INFO] Membuka browser ({channel})...")
            return playwright_instance.chromium.launch_persistent_context(
                channel=channel, **common_kwargs
            )
        except Exception:
            continue
    return playwright_instance.chromium.launch_persistent_context(**common_kwargs)


def ensure_logged_in(page: Page) -> None:
    """Pastikan user sudah login sebelum mengunduh Excel atau menekan tombol Start."""
    while True:
        needs_auth_btn = page.locator(
            "button:visible, div.clickable-element:visible",
            has_text=re.compile(r"SIGN\s*UP\s*OR\s*LOGIN", re.IGNORECASE),
        )
        popup_state = detect_blocking_popup_or_captcha(page)
        if (needs_auth_btn.count() > 0 and needs_auth_btn.first.is_visible()) or popup_state == "LOGIN_MODAL":
            print("\n" + "=" * 68)
            print("[LOGIN DIPERLUKAN] Website theautomationchallenge.com mewajibkan login.")
            print("1. Silakan Sign Up / Login terlebih dahulu di jendela browser.")
            print("   (Sesi login otomatis tersimpan di folder ./browser_profile)")
            print("2. Setelah berhasil login, kembali ke terminal ini dan tekan ENTER.")
            print("=" * 68)
            input("Tekan ENTER setelah kamu selesai login di browser... ")
            page.wait_for_timeout(800)
            continue
        break


def ensure_logged_in_and_started(page: Page) -> None:
    """
    Pastikan user sudah login dan ronde challenge sudah dimulai (tombol Submit terlihat).
    """
    while not is_submit_visible(page):
        # Cek apakah ada tombol SIGN UP OR LOGIN di header
        needs_auth_btn = page.locator(
            "button:visible, div.clickable-element:visible",
            has_text=re.compile(r"SIGN\s*UP\s*OR\s*LOGIN", re.IGNORECASE),
        )
        if needs_auth_btn.count() > 0 and needs_auth_btn.first.is_visible():
            print("\n" + "=" * 68)
            print("[LOGIN DIPERLUKAN] Website theautomationchallenge.com mewajibkan login.")
            print("1. Silakan Sign Up / Login terlebih dahulu di jendela browser.")
            print("   (Sesi login akan otomatis tersimpan di folder ./browser_profile)")
            print("2. Setelah berhasil login, kembali ke terminal ini dan tekan ENTER.")
            print("=" * 68)
            input("Tekan ENTER setelah kamu selesai login di browser... ")
            page.wait_for_timeout(800)

        # Klik tombol Start jika belum masuk mode Submit
        if not is_submit_visible(page):
            start_btn = page.locator(
                "button:visible, div.clickable-element:visible",
                has_text=re.compile(r"^\s*Start\s*$", re.IGNORECASE),
            )
            if start_btn.count() > 0 and start_btn.first.is_visible():
                print("[INFO] Mengklik tombol 'Start'...")
                start_btn.first.click()
                page.wait_for_timeout(1200)

        popup_state = detect_blocking_popup_or_captcha(page)
        if popup_state == "LOGIN_MODAL":
            print("\n" + "=" * 68)
            print("[LOGIN DIPERLUKAN] Modal Sign Up / Login terbuka di browser.")
            print("Silakan login manual di jendela browser, lalu tekan ENTER di sini.")
            print("=" * 68)
            input("Tekan ENTER setelah login berhasil... ")
            page.wait_for_timeout(800)
            continue
        elif popup_state:
            print(f"\n[PERHATIAN] {popup_state}")
            input("Selesaikan secara manual di jendela browser, lalu tekan ENTER untuk lanjut... ")
            page.wait_for_timeout(500)
            continue

        if is_submit_visible(page):
            break

        print("[INFO] Tombol 'Submit' belum terlihat. Pastikan kamu sudah login dan halaman siap.")
        input("Jika sudah siap (atau sudah klik Start), tekan ENTER untuk mengecek ulang... ")


def match_and_tag_fields(page: Page) -> Dict[str, object]:
    """
    Temukan 7 field input yang sedang aktif/visible di layar dan tandai dengan
    atribut sementara `data-tac-field="<Canonical Label>"`.

    Strategi 2 lapis:
    - Lapis 1: Cari ancestor DOM terdekat (.bubble-r-box / .bubble-element.Group) yang
      membungkus tepat 1 input visible bersama teks label-nya.
    - Lapis 2: Fallback jarak geometri 2D (bounding box terdekat) jika struktur grup berubah.
    """
    return page.evaluate(
        """(targetLabels) => {
            const norm = (s) => (s || '').replace(/\\s+/g, ' ').trim().toLowerCase();
            const targetMap = new Map(targetLabels.map(l => [norm(l), l]));

            const isVisible = (el) => {
                if (!el) return false;
                let cur = el;
                while (cur && cur !== document.body) {
                    const st = window.getComputedStyle(cur);
                    if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                        return false;
                    }
                    cur = cur.parentElement;
                }
                const r = el.getBoundingClientRect();
                return r.width > 5 && r.height > 5;
            };

            document.querySelectorAll('input[data-tac-field]').forEach(el => el.removeAttribute('data-tac-field'));

            const allInputs = Array.from(document.querySelectorAll('input')).filter(inp => {
                const t = (inp.getAttribute('type') || 'text').toLowerCase();
                if (['hidden', 'checkbox', 'radio', 'submit', 'button', 'file', 'password'].includes(t)) {
                    return false;
                }
                if (!isVisible(inp)) return false;
                // Abaikan input yang berada di dalam popup modal jika ada
                if (inp.closest('.bubble-element.Popup')) return false;
                const ph = norm(inp.getAttribute('placeholder'));
                if (['email', 'password', 'first name', 'last name'].includes(ph)) return false;
                return true;
            });

            const candidates = [];
            const textNodes = Array.from(document.querySelectorAll('div.bubble-element.Text, label, span, div'));
            for (const el of textNodes) {
                if (!isVisible(el)) continue;
                if (el.closest('.bubble-element.Popup')) continue;
                const txt = norm(el.innerText || el.textContent);
                if (!targetMap.has(txt)) continue;
                const r = el.getBoundingClientRect();
                if (r.width > 480 || r.height > 160) continue;
                candidates.push({
                    el,
                    canonical: targetMap.get(txt),
                    rect: r,
                    isBubbleText: el.matches('div.bubble-element.Text'),
                    area: r.width * r.height
                });
            }

            // Pilih elemen label paling spesifik untuk tiap nama field
            const labelByCanonical = new Map();
            for (const c of candidates) {
                const prev = labelByCanonical.get(c.canonical);
                if (
                    !prev ||
                    (c.isBubbleText && !prev.isBubbleText) ||
                    (c.isBubbleText === prev.isBubbleText && c.area < prev.area)
                ) {
                    labelByCanonical.set(c.canonical, c);
                }
            }

            const usedInputs = new Set();
            const matched = {};

            // Lapis 1: Ancestor grup terkecil yang memiliki tepat 1 input visible
            for (const [canonical, lbl] of labelByCanonical.entries()) {
                let anc = lbl.el.parentElement;
                for (let depth = 0; depth < 6 && anc && anc !== document.body; depth++) {
                    const contained = allInputs.filter(inp => anc.contains(inp));
                    if (contained.length === 1 && !usedInputs.has(contained[0])) {
                        contained[0].setAttribute('data-tac-field', canonical);
                        usedInputs.add(contained[0]);
                        matched[canonical] = 'dom';
                        break;
                    }
                    if (contained.length > 1) break;
                    anc = anc.parentElement;
                }
            }

            // Lapis 2: Fallback kedekatan koordinat 2D di layar
            for (const canonical of targetLabels) {
                if (matched[canonical] || !labelByCanonical.has(canonical)) continue;
                const lbl = labelByCanonical.get(canonical);
                const lx = lbl.rect.left + lbl.rect.width / 2;
                const ly = lbl.rect.top + lbl.rect.height / 2;
                let bestInp = null;
                let bestDist = Infinity;
                for (const inp of allInputs) {
                    if (usedInputs.has(inp)) continue;
                    const ir = inp.getBoundingClientRect();
                    const ix = ir.left + ir.width / 2;
                    const iy = ir.top + ir.height / 2;
                    const dist = Math.hypot(ix - lx, iy - ly);
                    if (dist < bestDist) {
                        bestDist = dist;
                        bestInp = inp;
                    }
                }
                if (bestInp) {
                    bestInp.setAttribute('data-tac-field', canonical);
                    usedInputs.add(bestInp);
                    matched[canonical] = 'geometry';
                }
            }

            return {
                matchedCount: Object.keys(matched).length,
                matchedMap: matched,
                visibleInputs: allInputs.length
            };
        }""",
        CANONICAL_FIELDS,
    )


def click_visible_submit(page: Page) -> None:
    """Tandai dan klik tombol Submit yang sedang aktif/visible (Bubble memiliki submit1..submit4)."""
    found = page.evaluate(
        """() => {
            document.querySelectorAll('[data-tac-submit]').forEach(el => el.removeAttribute('data-tac-submit'));
            const isVisible = (el) => {
                if (!el) return false;
                let cur = el;
                while (cur && cur !== document.body) {
                    const st = window.getComputedStyle(cur);
                    if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                        return false;
                    }
                    cur = cur.parentElement;
                }
                const r = el.getBoundingClientRect();
                return r.width > 10 && r.height > 10;
            };
            const els = Array.from(
                document.querySelectorAll('button, input[type="submit"], div.clickable-element, [role="button"]')
            );
            const target = els.find(
                el => isVisible(el) && !el.closest('.bubble-element.Popup') &&
                      (el.innerText || el.value || '').trim().toLowerCase() === 'submit'
            );
            if (!target) return false;
            target.setAttribute('data-tac-submit', '1');
            return true;
        }"""
    )
    if not found:
        raise RuntimeError("Tombol Submit yang visible tidak ditemukan.")
    try:
        page.locator('[data-tac-submit="1"]').first.click(timeout=2500)
    except PlaywrightTimeoutError:
        popup_msg = detect_blocking_popup_or_captcha(page) or "Overlay popup menghalangi tombol Submit"
        print(f"\n[INTERUPSI TERDETEKSI] {popup_msg}", flush=True)
        print("Silakan selesaikan/tutup popup secara manual di jendela Chrome.", flush=True)
        input("Tekan ENTER setelah popup tertutup untuk melanjutkan... ")
        page.wait_for_timeout(300)
        # Cari ulang dan klik tombol Submit yang aktif setelah popup ditutup user
        if is_submit_visible(page):
            click_visible_submit(page)


def click_submit_and_wait_transition(page: Page, is_last_row: bool) -> None:
    """
    Klik tombol Submit, lalu tunggu hingga Bubble mereset form untuk baris berikutnya
    (atau memunculkan layar skor akhir / popup CAPTCHA).
    """
    click_visible_submit(page)

    deadline = time.time() + 12.0
    while time.time() < deadline:
        if is_challenge_completed(page):
            return

        popup_msg = detect_blocking_popup_or_captcha(page)
        if popup_msg:
            print(f"\n[INTERUPSI TERDETEKSI] {popup_msg}")
            print("Silakan selesaikan secara manual di jendela browser (script tidak mem-bypass CAPTCHA).")
            input("Tekan ENTER setelah popup tertutup untuk melanjutkan baris berikutnya... ")
            # Setelah popup selesai, cek apakah tombol Submit masih harus diklik ulang untuk baris ini
            still_filled = page.evaluate(
                """() => {
                    const inps = Array.from(document.querySelectorAll('input[data-tac-field]'));
                    return inps.length > 0 && inps.some(i => (i.value || '').trim().length > 0);
                }"""
            )
            if still_filled and is_submit_visible(page):
                click_visible_submit(page)
                deadline = time.time() + 12.0
                continue

        if is_challenge_completed(page):
            return

        # Di Bubble, setelah Submit sukses diproses, field input aktif akan dikosongkan / diganti grup baru
        inputs_cleared = page.evaluate(
            """() => {
                const isVisible = (el) => {
                    if (!el) return false;
                    let cur = el;
                    while (cur && cur !== document.body) {
                        const st = window.getComputedStyle(cur);
                        if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) === 0) {
                            return false;
                        }
                        cur = cur.parentElement;
                    }
                    const r = el.getBoundingClientRect();
                    return r.width > 5 && r.height > 5;
                };
                const visibleInputs = Array.from(document.querySelectorAll('input')).filter(inp => {
                    const t = (inp.getAttribute('type') || 'text').toLowerCase();
                    if (['hidden', 'checkbox', 'radio', 'submit', 'button', 'file', 'password'].includes(t)) return false;
                    if (inp.closest('.bubble-element.Popup')) return false;
                    return isVisible(inp);
                });
                return visibleInputs.length >= 7 && visibleInputs.every(i => (i.value || '') === '');
            }"""
        )
        if inputs_cleared:
            return

        if is_last_row and not is_submit_visible(page):
            return

        page.wait_for_timeout(40)


def fill_single_row(page: Page, row: Dict[str, str], row_num: int, total_rows: int) -> None:
    """Isi ke-7 field untuk 1 baris data Excel dan klik Submit."""
    # Cek popup/CAPTCHA sebelum mengisi baris
    popup_msg = detect_blocking_popup_or_captcha(page)
    if popup_msg:
        print(f"\n[INTERUPSI TERDETEKSI] {popup_msg}")
        print("Silakan selesaikan secara manual di jendela browser.")
        input("Tekan ENTER setelah selesai untuk melanjutkan... ")

    # Tunggu sampai seluruh 7 field berhasil dipetakan di DOM baru
    match_info: Dict[str, object] = {}
    for _ in range(50):
        match_info = match_and_tag_fields(page)
        if int(match_info.get("matchedCount", 0)) == len(CANONICAL_FIELDS):
            break
        popup_msg = detect_blocking_popup_or_captcha(page)
        if popup_msg:
            print(f"\n[INTERUPSI TERDETEKSI] {popup_msg}")
            input("Selesaikan manual di browser, lalu tekan ENTER... ")
        page.wait_for_timeout(80)

    if int(match_info.get("matchedCount", 0)) != len(CANONICAL_FIELDS):
        raise RuntimeError(
            f"Baris {row_num}: hanya menemukan {match_info.get('matchedCount')}/7 field aktif. "
            f"Detail: {match_info}"
        )

    # Isi ketujuh field dan trigger event input/change/blur agar state internal Bubble.io ter-update
    for field_name in CANONICAL_FIELDS:
        val = row.get(field_name, "")
        loc = page.locator(f'input[data-tac-field="{field_name}"]').first
        try:
            loc.fill(val, timeout=2500)
        except PlaywrightTimeoutError:
            popup_msg = detect_blocking_popup_or_captcha(page) or "Overlay popup menghalangi input field"
            print(f"\n[INTERUPSI TERDETEKSI] {popup_msg}", flush=True)
            print("Silakan selesaikan/tutup popup secara manual di jendela Chrome.", flush=True)
            input("Tekan ENTER setelah popup tertutup untuk melanjutkan... ")
            page.wait_for_timeout(300)
            match_and_tag_fields(page)
            page.locator(f'input[data-tac-field="{field_name}"]').first.fill(val, timeout=5000)

    # Pastikan input terakhir juga memicu change & blur sebelum Submit diklik
    page.evaluate(
        """() => {
            document.querySelectorAll('input[data-tac-field]').forEach(inp => {
                inp.dispatchEvent(new Event('input', { bubbles: true }));
                inp.dispatchEvent(new Event('change', { bubbles: true }));
                inp.blur();
            });
        }"""
    )

    print(
        f"[{row_num:02d}/{total_rows:02d}] Submit -> {row.get('Company Name', '')} "
        f"(EIN: {row.get('EIN', '')})"
    )
    click_submit_and_wait_transition(page, is_last_row=(row_num == total_rows))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Otomatisasi Challenge 1 - The Automation Challenge (Playwright)"
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=None,
        help="Path file Excel lokal (opsional; jika kosong akan diunduh otomatis dari website).",
    )
    parser.add_argument(
        "--delay",
        type=int,
        default=0,
        help="Jeda tambahan antar baris dalam milidetik (default: 0 ms untuk kecepatan penuh).",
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
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    print("=" * 68)
    print("CHALLENGE 1: THE AUTOMATION CHALLENGE (Python + Playwright)")
    print("=" * 68)

    with sync_playwright() as p:
        context = launch_persistent_browser(p, PROFILE_DIR)
        page = context.pages[0] if context.pages else context.new_page()

        print(f"[INFO] Membuka {CHALLENGE_URL} ...")
        page.goto(CHALLENGE_URL, wait_until="domcontentloaded", timeout=60000)
        page.locator("div.bubble-element").first.wait_for(state="visible", timeout=30000)

        # 1. Pastikan user sudah login terlebih dahulu (sesi tersimpan di ./browser_profile)
        ensure_logged_in(page)

        # 2. Siapkan file Excel (pakai --excel jika diberikan, pakai cache lokal jika sudah ada, atau unduh)
        excel_path = args.excel
        if excel_path is None:
            default_excel = DATA_DIR / "challenge1_data.xlsx"
            if default_excel.exists() and default_excel.stat().st_size > 0:
                print(f"[OK] Menggunakan file Excel yang sudah terunduh: {default_excel}")
                excel_path = default_excel
            else:
                excel_path = download_challenge_excel(context, page, default_excel)

        rows = load_excel_rows(excel_path)
        print(f"[OK] Berhasil membaca {len(rows)} baris data dari {excel_path.name}")

        # 3. Klik Start untuk memulai ronde 50 baris
        ensure_logged_in_and_started(page)

        # 3. Jalankan pengisian otomatis 50 baris
        t0 = time.perf_counter()
        for idx, row in enumerate(rows, start=1):
            fill_single_row(page, row, idx, len(rows))
            if args.delay > 0:
                page.wait_for_timeout(args.delay)

        elapsed = time.perf_counter() - t0
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(1500)

        screenshot_path = OUTPUT_DIR / "challenge1_result.png"
        page.screenshot(path=str(screenshot_path), full_page=False)

        summary = is_challenge_completed(page)
        print("\n" + "=" * 68)
        print(f"[SELESAI] {len(rows)} baris berhasil disubmit dalam {elapsed:.2f} detik!")
        if summary:
            print(f"[HASIL LAYAR] {summary}")
        print(f"[SCREENSHOT] Tersimpan di: {screenshot_path}")
        print("=" * 68)

        if not args.auto_close:
            input("\nBrowser dibiarkan terbuka agar kamu bisa cek/screenshot skor. Tekan ENTER untuk menutup... ")

        context.close()

    return 0


if __name__ == "__main__":
    sys.exit(main())
