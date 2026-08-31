import openpyxl
from playwright.sync_api import sync_playwright
from pathlib import Path
import time

# ==========================================
# CONFIG
# ==========================================

FILE_EXCEL = "data.xlsx"
BASE_URL = "https://tracervokasi.kemendikdasmen.go.id"

# Mulai dari nama ini. Semua baris DI ATAS target diabaikan, dari target sampai habis diproses.
# Ubah TARGET_NAMA sesuai titik mulai yang diinginkan.
TARGET_NAMA = "Atha Iqbal Ramadhan"

# False = jalan otomatis full tanpa jeda ENTER
KONFIRMASI_SEBELUM_SUBMIT = False

# False = proses SEMUA siswa dari TARGET sampai habis
MODE_TEST_SATU_ORANG = False

# ==========================================
# DEFAULT UNTUK FIELD WAJIB YANG TIDAK ADA DI EXCEL
# ==========================================

BULAN_MULAI_DEFAULT = "08-2025"
JABATAN_DEFAULT = "Karyawan"
BIDANG_USAHA_DEFAULT = "Perdagangan"
PROVINSI_DEFAULT_VALUE = "35"  # Prov. Jawa Timur

# ==========================================
# DAFTAR NAMA ATASAN + LOKASI PER PERUSAHAAN
# ==========================================

DAFTAR_ATASAN = [
    (["UT School", "UT-Jakarta", "UT School - IT"], "Pak Muhyudi", "Jakarta"),
    (["PT Jaya Kencana"], "Pak Jaka", "Jakarta"),
    (["PT Gudang Baru", "PT Gudang Baru Berkah", "PT Gajah Baru Berkah"], "Pak Johan", "Kepanjen"),
    (["PT Megamarine"], "Bu Tyas", "Pasuruan"),
    (["PT Ginting", "PT Ginting Plantation"], "Pak Ibnu", "Jakarta"),
    (["PT Bagong"], "Pak Fadli", "Kepanjen"),
    (["Toyoda Gozei"], "Pak Daniel", "Jakarta"),
    (["PT Otto Nusa Energi", "OTO Nusa Energi"], "Pak Azrul", "Bekasi"),
    (["PT JAI"], "Pak Bram", "Gempol, Pasuruan"),
    (["PT Wirabhumi", "PT Wira Bumi", "PT Wirabumi", "PY Wirabhumi", "PT Wirabhumi Kasir"], "Pak Jaka", "Surabaya"),
    (["PT TAP", "PT TAP Jambi", "PT TAP (Mekanik Listrik)"], "Pak Stefanus", "Jambi"),
    (["PT Rimba Kencana", "PT Rimba Kencan"], "Pak Tanto", "Malang"),
    (["PT USG"], "Pak Kholis", "Ungaran, Semarang"),
    (["PT Winaros"], "Pak Doni", "Pasuruan"),
    (["PT Indomaret", "Indomaret"], "Pak Bagus", "Malang"),
    (["PT Inka"], "Mr. Baharudin", "Jakarta"),
    (["PT Trimitra"], "Pak Saiful", "Kalimantan"),
    (["PT Surya Selindo"], "Pak Heru", "Tangerang"),
    (["PT AB Hidrolik", "AB Hidrolik", "AB Hidraulic", "AB Hidrolic", "AB Hidroulic"], "Pak Anang", "Surabaya"),
    (["PT MPU", "PT.MPU"], "Pak Rosidi", "Tangerang"),
    (["PT SAI"], "Bu Mei", "Mojokerto"),
    (["PT Converta"], "Pak Emanuel", "Pasuruan"),
    (["PT Almart", "Alfamart"], "Bu Susi", "-"),
    (["PT Astra Nusa Metal", "Astra Nusa Metal"], "Pak Deni", "Cilegon"),
    (["PT Astra Shop & Drive", "Astra Shop and Drive", "Astra Shop & Drive (AOSE)", "Astra", "Astra Auto Service", "Astra S&D"], "Pak Ismawan", "Jakarta"),
    (["PT Astra Shop and Bike", "Astra Shop & Bike"], "Pak Ismawan", "Bogor"),
    (["PT Restu Panda Transportasi"], "Pak Amin", "Lawang, Malang"),
    (["PT Merauke Sugar Grup"], "-", "Merauke"),
    (["PT KMJ", "PT Inafood", "PT Innafood"], "Bu Rahma", "Pasuruan"),
    (["PT Fress Lahor", "PT Fresh Bendungan Lahor"], "Bu Tyas", "Malang"),
    (["PT Sumber Sari Alam", "Sumber Sari Alam Agar-Agar"], "Bu Diah Ayu", "Lawang, Malang"),
    (["PT Swadesi"], "Bu Eri", "Pasuruan"),
    (["PT Wijaya Cahaya Timber", "PT. Wijaya Cahaya Timber Tbk"], "Pak Daniel", "Jember"),
    (["PT Simo Teknologi Indonesia"], "Pak Yusup", "Tangerang"),
    (["PT Inti Cakrawala"], "Bu Karin", "Sidoarjo"),
    (["PT Filosofi Berbagi Kasih"], "Bu Diah", "Malang"),
    (["PT Baiksan"], "Pak Josep", "Jakarta"),
    (["PT Jadi Jaya", "Pr jadi jaya"], "Pak Syaiful", "Malang"),
    (["Mei Gacoan"], "Bu Sari", "Malang"),
    (["Planet Ban", "Planet Ban Bali"], "Pak Eri", "Sidoarjo"),
    (["Pabrik Rokok Tiga Bola"], "Pak Helmi", "Malang"),
    (["BGI", "BRI Cahs", "BRI Cash"], "Bu Maya", "-"),
    (["Korea (LPK) Busan Korea Center", "LPK Busan Korea Center"], "Pak Marjono", "Malang"),
    (["LPK Mirae", "LPK Miraie", "LPK Furusoto"], "Bu Mei", "Malang"),
    (["ILC", "ILC Malang", "iLC Bululawang"], "Pak Mada", "Malang"),
    (["EMC Malang"], "Pak Susilo", "Malang"),
    (["ETC Ngajum"], "Pak Dausi", "Ngajum, Malang"),
    (["Garuda Indo Teknik"], "Pak Rizal", "Surabaya"),
    (["Agung Jaya Meuble"], "Pak Agung", "Malang"),
    (["Ahaz Motor"], "Mas Zahit", "Kab. Blitar"),
    (["Almart Sumberpucung"], "Pak Bagas", "Sumberpucung, Malang"),
    (["Araska Hijab"], "Bu Hanifah", "Malang"),
    (["Daffa Hijab"], "Mas Hanif", "Malang"),
    (["Bambang Jaya"], "Pak Samuel", "Surabaya"),
    (["Bayu Segoro Wedding", "Bayu Segoro Weding"], "Pak Bayu", "Malang"),
    (["Bengkel Bubut"], "Pak Agus", "-"),
    (["Bengkel Las Kalipare"], "Pak Jamal", "Kalipare, Malang"),
    (["Bengkel Motor", "Bengkel RM 22 Motor", "Bengkel Sepeda Motor"], "Pak Rama", "Malang"),
    (["Berdikari Motor 2"], "Mas Aris", "Malang"),
    (["Elio Cafe"], "Pak Elio", "Malang"),
    (["King Halim"], "Pak Josep", "Mojokerto"),
    (["Kopi Jaya", "Kopi Kopian"], "Mas Agus", "Malang"),
    (["Lapis Tugu Malang"], "Bu Riris", "Malang"),
    (["MBG Pogajih"], "Pak Sutaya", "Kab. Blitar"),
    (["My Republic"], "Pak Oki", "Malang"),
    (["Oma Seblak"], "Bu Ongky", "-"),
    (["Optic Internasional", "Optoc Internasional"], "Pak Brian", "Sulawesi"),
    (["PDD/KIM Kelompok Informasi Masyarakat Desa Karangkates", "PDD", "KIM Kelompok Informasi Masyarakat Desa Karangkates"], "Pak Jono", "Karangkates, Malang"),
    (["PR. Bintang Sayap Insan", "PR Bintang Sayap Insan"], "Pak Syafaat", "Malang"),
    (["Teh Kota"], "Bu Marrie", "Malang"),
    (["Tridente", "Trimitra Sinergi Utama"], "Pak Denis", "Kalimantan"),
    (["U Big Data", "UB Data"], "Pak Kholis", "Malang"),
    (["UD. Mitra Usaha Tani", "UD Mitra Usaha Tani"], "Pak Waris", "Malang"),
    (["Vivi Mart"], "Mbak Vivi", "Malang"),
    (["Wells Drink and Rotbak"], "Pak Agus", "Malang"),
    (["Wonton Chile Oil"], "Bu Meme", "Malang"),
    (["Zuzuki UMC"], "Pak Didi", "Surabaya"),
    (["CV Abadi 88"], "Pak Koiron", "Malang"),
    (["Global Gold Blitar"], "Pak Insanu", "Blitar"),
    (["Jaka Art Studio"], "Pak Jaka", "Malang"),
    (["Indah Kuliner Cake & Pastry Kepanjen"], "Bu Indah", "Kepanjen"),
    (["Dea Roti"], "Bu Dea", "Kepanjen"),
    (["Remote Work Freelance", "Remote work - freelancer"], "Pak Dwi", "Malang"),
    (["Lab Brantas Karangkates", "Helper Laboratorium SMK Brantas"], "Pak Ferdyan", "Malang"),
]


def format_nama_atasan(nama):
    return " ".join(w.capitalize() for w in nama.split())


def cari_info_perusahaan(nama_perusahaan):
    if not nama_perusahaan:
        return None, None
    npu = nama_perusahaan.strip().upper()
    for aliases, nama_atasan, lokasi in DAFTAR_ATASAN:
        for alias in aliases:
            au = alias.strip().upper()
            if au and (au in npu or npu in au):
                nama_atasan_final = None if nama_atasan == "-" else format_nama_atasan(nama_atasan)
                lokasi_final = None if lokasi == "-" else lokasi
                return nama_atasan_final, lokasi_final
    return None, None


LOKASI_KE_PROVINSI = [
    ("jakarta", "31", "jakarta"),
    ("bekasi", "32", "bekasi"),
    ("bogor", "32", "bogor"),
    ("tangerang", "36", "tangerang"),
    ("cilegon", "36", "cilegon"),
    ("semarang", "33", "semarang"),
    ("ungaran", "33", "semarang"),
    ("jambi", "15", "jambi"),
    ("kepanjen", "35", "malang"),
    ("gempol", "35", "pasuruan"),
    ("pasuruan", "35", "pasuruan"),
    ("surabaya", "35", "surabaya"),
    ("mojokerto", "35", "mojokerto"),
    ("jember", "35", "jember"),
    ("sidoarjo", "35", "sidoarjo"),
    ("blitar", "35", "blitar"),
    ("lawang", "35", "malang"),
    ("ngajum", "35", "malang"),
    ("kalipare", "35", "malang"),
    ("sumberpucung", "35", "malang"),
    ("karangkates", "35", "malang"),
    ("malang", "35", "malang"),
]


def cari_kode_provinsi(lokasi_text):
    if not lokasi_text:
        return None, None
    lt = lokasi_text.strip().lower()
    for keyword, kode_provinsi, kota_keyword in LOKASI_KE_PROVINSI:
        if keyword in lt:
            return kode_provinsi, kota_keyword
    return None, None


# ==========================================
# BACA EXCEL
# ==========================================

workbook = openpyxl.load_workbook(FILE_EXCEL, data_only=True)
sheet = workbook.active

print("Sheet:", sheet.title)
print("Jumlah baris:", sheet.max_row)


def parse_row(row):
    values = []
    for cell in row:
        values.append(str(cell.value) if cell.value is not None else "")
    if values and values[0]:
        text = values[0]
        if len(values) > 1 and values[1]:
            text += ";" + values[1]
        return text.split(";")
    return []


def tentukan_status(values):
    if len(values) < 14:
        return None
    if values[9].strip() == "1" or values[10].strip() == "1":
        return "BEKERJA"
    if values[11].strip() == "1":
        return "WIRAUSAHA"
    if values[12].strip() == "1":
        return "KULIAH"
    if values[13].strip() == "1":
        return "NON_JOB"
    return None


def buat_email(nama):
    return nama.strip().lower().replace(" ", "") + "@gmail.com"


def generate_daftar_status():
    sudah_bekerja = []
    belum_bekerja = []

    for excel_row in range(5, sheet.max_row + 1):
        values = parse_row(sheet[excel_row])
        if not values:
            continue
        if not values[0].strip().isdigit():
            continue
        if len(values) < 14:
            continue

        nama = values[2].strip() if len(values) > 2 else ""
        if not nama:
            continue

        status = tentukan_status(values)
        if status == "BEKERJA":
            sudah_bekerja.append(nama)
        else:
            belum_bekerja.append(nama)

    Path("sudah_bekerja.txt").write_text("\n".join(sudah_bekerja) + "\n", encoding="utf-8")
    Path("belum_bekerja.txt").write_text("\n".join(belum_bekerja) + "\n", encoding="utf-8")

    print(f"\n✓ sudah_bekerja.txt dibuat: {len(sudah_bekerja)} nama")
    print(f"✓ belum_bekerja.txt dibuat: {len(belum_bekerja)} nama")

    return sudah_bekerja, belum_bekerja


# ==========================================
# HELPER
# ==========================================

def set_datepicker(page, selector, value):
    page.eval_on_selector(
        selector,
        "(el, v) => { el.value = v; el.dispatchEvent(new Event('input', {bubbles:true})); el.dispatchEvent(new Event('change', {bubbles:true})); }",
        value,
    )


def pilih_provinsi_lalu_kota(page, provinsi_selector, kota_selector, provinsi_value, kota_keyword=None):
    page.select_option(provinsi_selector, value=provinsi_value)
    page.wait_for_function(
        """(sel) => {
            const el = document.querySelector(sel);
            return el && el.options.length > 1;
        }""",
        arg=kota_selector,
        timeout=10000,
    )
    kota_options = page.locator(f'{kota_selector} option')
    count = kota_options.count()

    if kota_keyword:
        kw = kota_keyword.strip().lower()
        for i in range(count):
            opt = kota_options.nth(i)
            val = opt.get_attribute("value")
            text = (opt.inner_text() or "").strip().lower()
            if val and kw in text:
                page.select_option(kota_selector, value=val)
                return

    for i in range(count):
        val = kota_options.nth(i).get_attribute("value")
        if val:
            page.select_option(kota_selector, value=val)
            break


def isi_aktifitas_lulusan(page, status):
    if status == "KULIAH":
        page.locator('#A1_1-1').check()
        page.locator('#A1_2-2').check()
        page.locator('#A1_3-2').check()
        page.locator('#A1_4-2').check()
        page.locator('#A1_5-2').check()
    elif status == "BEKERJA":
        page.locator('#A1_1-2').check()
        page.locator('#A1_2-1').check()
        page.locator('#A1_6-5').check()
    elif status == "WIRAUSAHA":
        page.locator('#A1_1-2').check()
        page.locator('#A1_2-1').check()
        page.locator('#A1_6-4').check()
    elif status == "NON_JOB":
        page.locator('#A1_1-2').check()
        page.locator('#A1_2-2').check()
        page.locator('#A1_3-2').check()
        page.locator('#A1_4-2').check()
        page.locator('#A1_5-2').check()
    else:
        print(f"   ⚠️ Status tidak dikenali ({status}), radiobutton dilewati.")


def isi_step2_kuliah(page):
    page.locator('#A2_0a-1').check()
    set_datepicker(page, 'input[name="A2_5"]', BULAN_MULAI_DEFAULT)
    page.locator('#A2_6a').check()


def isi_step2_bekerja(page, nama_perusahaan):
    page.locator('#A3_1-0').check()
    set_datepicker(page, 'input[name="A3_2"]', BULAN_MULAI_DEFAULT)
    page.locator('#A3_3-1').check()

    nama_atasan, lokasi = cari_info_perusahaan(nama_perusahaan)
    kode_provinsi, kota_keyword = cari_kode_provinsi(lokasi)
    if kode_provinsi is None:
        kode_provinsi = PROVINSI_DEFAULT_VALUE
        if lokasi:
            print(f"   ⚠️ Lokasi '{lokasi}' belum bisa dipetakan -> pakai provinsi default.")
    pilih_provinsi_lalu_kota(page, 'select[name="A3_3a"]', 'select[name="A3_3b"]', kode_provinsi, kota_keyword)

    page.locator('#A3_4').fill(JABATAN_DEFAULT)
    if nama_perusahaan:
        page.locator('#A3_5').fill(nama_perusahaan)

    page.locator('input[name="A3_5a"]').fill(nama_atasan if nama_atasan else "-")
    page.locator('input[name="A3_5b"]').fill("HRD" if nama_atasan else "-")
    page.locator('input[name="A3_5c"]').fill("-")
    page.locator('#A3_7-4').check()


def isi_step2b_bekerja(page):
    page.locator('#A3_10').fill("40")
    page.dispatch_event('#A3_10', 'change')
    page.wait_for_timeout(500)

    visible_gaji = page.locator('input[name="A3_11"]:visible')
    if visible_gaji.count() > 0:
        visible_gaji.first.check()

    page.locator('#A3_12-0').check()
    page.locator('[id="1314a-i"]').check()
    page.locator('#A3_18-2').check()
    page.locator('#A3_20-3').check()
    page.locator('#A3_21-2').check()


def isi_step2_wirausaha(page):
    page.locator('#A4_2i').check()
    pilih_provinsi_lalu_kota(page, 'select[name="A4_2a"]', 'select[name="A4_2b"]', PROVINSI_DEFAULT_VALUE)
    page.locator('input[name="A4_3"][value="1"]').check()
    page.locator('#A4_4').fill(BIDANG_USAHA_DEFAULT)
    page.locator('#A4_5a').check()
    page.locator('#A4_7a').check()
    set_datepicker(page, 'input[name="A4_9"]', BULAN_MULAI_DEFAULT)
    page.locator('#A4_10ab').check()
    page.locator('#A4_11a').check()


def isi_step2b_wirausaha(page):
    for id_ in ['A4_16-3', 'A4_16-13', 'A4_16-23', 'A4_16-33', 'A4_16-43']:
        page.locator(f'#{id_}').check()
    page.locator('#A4_18b').check()
    page.locator('#A4_20-3').check()


def isi_step2_non_job(page):
    page.locator('#soal171-lain').check()
    page.locator('#soal117-1').check()


def isi_step2(page, status, nama_perusahaan):
    if status == "KULIAH":
        isi_step2_kuliah(page)
    elif status == "BEKERJA":
        isi_step2_bekerja(page, nama_perusahaan)
    elif status == "WIRAUSAHA":
        isi_step2_wirausaha(page)
    elif status == "NON_JOB":
        isi_step2_non_job(page)
    else:
        print(f"   ⚠️ Status tidak dikenali ({status}), Step 2 dilewati.")


STEP_FORM_ACTIONS = [
    ("STEP1", "saveform11"),
    ("STEP2_KULIAH", "saveform12_part1"),
    ("STEP2_BEKERJA_1", "saveform13_part1"),
    ("STEP2_BEKERJA_2", "saveform13_part2"),
    ("STEP2_WIRAUSAHA_1", "saveform14_part1"),
    ("STEP2_WIRAUSAHA_2", "saveform14_part2"),
    ("STEP2_NONJOB", "saveform17_part1"),
    ("STEP3_PART1", "saveform21_part1"),
    ("STEP3_PART2", "saveform21_part2"),
]


def deteksi_step_sekarang(page):
    for nama_step, action_fragment in STEP_FORM_ACTIONS:
        if page.locator(f'form[action*="{action_fragment}"]').count() > 0:
            return nama_step
    return "TIDAK_DIKENALI"


def isi_step2_by_type(page, step2_type, nama_perusahaan):
    if step2_type == "STEP2_KULIAH":
        isi_step2_kuliah(page)
        return "KULIAH"
    elif step2_type == "STEP2_BEKERJA_1":
        isi_step2_bekerja(page, nama_perusahaan)
        return "BEKERJA"
    elif step2_type == "STEP2_WIRAUSAHA_1":
        isi_step2_wirausaha(page)
        return "WIRAUSAHA"
    elif step2_type == "STEP2_NONJOB":
        isi_step2_non_job(page)
        return "NON_JOB"
    return None


def isi_step2b_by_type(page, step2_type):
    if step2_type == "STEP2_BEKERJA_2":
        isi_step2b_bekerja(page)
        return "BEKERJA"
    elif step2_type == "STEP2_WIRAUSAHA_2":
        isi_step2b_wirausaha(page)
        return "WIRAUSAHA"
    return None


def isi_step3_part1(page):
    page.locator('#B1_1-1').check()
    page.locator('#B1_1-2').check()
    page.locator('#B1_5-2').check()
    for id_ in ['B1_6_1-3', 'B1_6_2-3', 'B1_6_3-3', 'B1_6_4-3']:
        page.locator(f'#{id_}').check()
    page.locator('#B1_7-0').check()


def isi_step3_part2(page):
    b1_10_ids = [
        'B1_10_1-3', 'B1_10_2-3', 'B1_10_3-3', 'B1_10_4-3', 'B1_10_5-3',
        'B1_10_5a-3', 'B1_10_6-3', 'B1_10_7-3', 'B1_10_8-3', 'B1_10_9-3',
        'B1_10_10-3', 'B1_10_11-3', 'B1_10_12-3', 'B1_10_13-3', 'B1_10_14-3',
    ]
    for id_ in b1_10_ids:
        page.locator(f'#{id_}').check()
    page.locator('#B1_11_1-3').check()
    page.locator('#B1_11_2-3').check()


def submit_dan_lanjut(page, nama, label):
    if KONFIRMASI_SEBELUM_SUBMIT:
        input(f"\n   >> Cek dulu isian {label} untuk {nama} di browser. Tekan ENTER untuk klik 'Simpan dan lanjut'...")
    page.locator('#btn-Submit').click()
    page.wait_for_load_state("load")
    page.wait_for_timeout(800)


def logout(page):
    """Logout dari akun alumni. Dari View Source: href="/logout" di dalam dropdown."""
    try:
        # 1. Klik dropdown nama user dulu
        dropdown = page.locator('#navbarDropdownMenuLink')
        if dropdown.count() > 0:
            dropdown.first.click()
            page.wait_for_timeout(400)

        # 2. Klik link Keluar (paling akurat dari HTML)
        keluar = page.locator('a[href="/logout"], a.dropdown-item:has-text("Keluar")')
        if keluar.count() > 0:
            keluar.first.click()
            page.wait_for_load_state("load")
            page.wait_for_timeout(600)
            print("   ✓ Logout berhasil.")
            return True

        # 3. Fallback: clear cookies + redirect
        page.context.clear_cookies()
        page.goto(BASE_URL)
        page.wait_for_load_state("load")
        print("   ✓ Logout via clear cookies + redirect.")
        return True
    except Exception as e:
        print(f"   ⚠️ Gagal logout normal ({e}), clear cookies + redirect.")
        try:
            page.context.clear_cookies()
            page.goto(BASE_URL)
            page.wait_for_load_state("load")
        except Exception:
            pass
        return False


def is_already_submitted(page):
    """
    Deteksi apakah data alumni SUDAH PERNAH DIKIRIM (selesai).

    HANYA anggap sudah selesai kalau ada teks khas halaman thank-you:
      "Terima kasih Anda sudah berpartisipasi"

    JANGAN pakai indikator lain (link /alumni/supervisor/ muncul di JS
    kedua halaman, jadi bisa false-positive).

    Kalau ada tombol MULAI SURVEY / judul Pengantar → pasti BELUM isi.
    """
    # Masih ada form step → belum selesai
    if deteksi_step_sekarang(page) != "TIDAK_DIKENALI":
        return False

    # Ada tombol MULAI SURVEY → pasti BELUM isi
    if page.locator('a:has-text("MULAI SURVEY"), a[href*="showform11"]').count() > 0:
        return False

    content_lower = page.content().lower()

    # Ada judul pengantar → pasti BELUM isi
    if "pengantar bagi alumni smk" in content_lower:
        return False

    # HANYA indikator pasti SUDAH SELESAI
    if "terima kasih anda sudah berpartisipasi" in content_lower:
        return True

    # Default: anggap BELUM (lebih aman isi daripada skip salah)
    return False


def proses_satu_alumni(page, nisn, nama, hp_siswa, status, nama_perusahaan):
    print(f"\n=== Login NISN {nisn} ({nama}) ===")

    page.goto(f"{BASE_URL}/login")
    page.wait_for_load_state("load")
    page.wait_for_timeout(600)

    form_alumni = page.locator('form[action="/login/alumni"]')
    if form_alumni.count() == 0:
        # Mungkin masih login dari session sebelumnya
        print("   ⚠️ Form login alumni tidak ditemukan, coba logout dulu...")
        logout(page)
        page.goto(f"{BASE_URL}/login")
        page.wait_for_load_state("load")
        form_alumni = page.locator('form[action="/login/alumni"]')

    form_alumni.locator('button:has-text("Login pakai NISN")').click()
    form_alumni.locator('input[name="username"]').fill(nisn)
    form_alumni.locator('button:has-text("Masuk & Mulai Survey")').click()
    page.wait_for_load_state("load")
    page.wait_for_timeout(1000)

    # ---- PRIORITAS 1: kalau ada tombol MULAI SURVEY → BELUM ISI, langsung klik ----
    mulai_btn = page.locator('a:has-text("MULAI SURVEY"), a[href*="showform11"]')
    if mulai_btn.count() > 0:
        print(f"   ▶️  {nama}: ditemukan tombol MULAI SURVEY → BELUM isi, mulai mengisi...")
        mulai_btn.first.click()
        page.wait_for_load_state("load")
        page.wait_for_timeout(800)
    else:
        # ---- PRIORITAS 2: cek apakah sudah selesai (halaman thank-you) ----
        if is_already_submitted(page):
            print(f"   ⏭️  {nama}: data SUDAH PERNAH DIKIRIM / terisi. Langsung logout & skip.")
            logout(page)
            return "SKIPPED_ALREADY_DONE"
        else:
            print(f"   ℹ️  {nama}: tidak ada tombol MULAI SURVEY & bukan halaman selesai, cek form...")

    step_sekarang = deteksi_step_sekarang(page)
    print(f"   ℹ️ Posisi form terdeteksi: {step_sekarang}")

    if step_sekarang == "TIDAK_DIKENALI":
        print(f"   ⚠️ {nama}: tidak ada form step yang dikenali.")
        print(f"      URL: {page.url}")
        page.screenshot(path=f"tidak_dikenali_{nisn}.png", full_page=True)
        logout(page)
        return "UNKNOWN"

    # ---- STEP 1 ----
    if step_sekarang == "STEP1":
        page.locator('input[name="ID_14"]').fill(buat_email(nama))
        page.locator('input[name="ID_15"]').fill(hp_siswa)
        isi_aktifitas_lulusan(page, status)
        submit_dan_lanjut(page, nama, "Step 1")

        if page.locator('form[action*="saveform11"]').count() > 0:
            print(f"   ❌ {nama}: masih nyangkut di Step 1.")
            page.screenshot(path=f"stuck_step1_{nisn}.png", full_page=True)
            logout(page)
            return "STUCK_STEP1"

        print(f"   ✓ Step 1 selesai.")
        step_sekarang = deteksi_step_sekarang(page)
        print(f"   ℹ️ Setelah Step 1: {step_sekarang}")
    else:
        print(f"   ⏩ Step 1 dilewati (sudah terisi) -- lanjut dari {step_sekarang}.")

    # ---- STEP 2 part 1 ----
    if step_sekarang in ("STEP2_KULIAH", "STEP2_BEKERJA_1", "STEP2_WIRAUSAHA_1", "STEP2_NONJOB"):
        status_terdeteksi = isi_step2_by_type(page, step_sekarang, nama_perusahaan)
        if status_terdeteksi and status_terdeteksi != status:
            print(f"   ⚠️ Kategori website ({status_terdeteksi}) ≠ excel ({status}). Ikuti website.")
        submit_dan_lanjut(page, nama, "Step 2 (part 1)")
        print(f"   ✓ Step 2 (part 1) selesai.")
        step_sekarang = deteksi_step_sekarang(page)
    else:
        print(f"   ⏩ Step 2 (part 1) dilewati -- posisi: {step_sekarang}.")

    # ---- STEP 2 part 2 ----
    if step_sekarang in ("STEP2_BEKERJA_2", "STEP2_WIRAUSAHA_2"):
        isi_step2b_by_type(page, step_sekarang)
        submit_dan_lanjut(page, nama, "Step 2 (part 2)")
        print(f"   ✓ Step 2 (part 2) selesai.")
        step_sekarang = deteksi_step_sekarang(page)
    else:
        print(f"   ⏩ Step 2 (part 2) dilewati -- posisi: {step_sekarang}.")

    # ---- STEP 3 part 1 ----
    if step_sekarang == "STEP3_PART1":
        isi_step3_part1(page)
        submit_dan_lanjut(page, nama, "Step 3 (part 1)")

        if page.locator('form[action*="saveform21_part1"]').count() > 0:
            print(f"   ❌ {nama}: masih nyangkut di Step 3 part 1.")
            page.screenshot(path=f"stuck_step3_{nisn}.png", full_page=True)
            logout(page)
            return "STUCK_STEP3"

        print(f"   ✓ Step 3 (part 1) selesai.")
        step_sekarang = deteksi_step_sekarang(page)
    else:
        print(f"   ⏩ Step 3 (part 1) dilewati -- posisi: {step_sekarang}.")

    # ---- STEP 3 part 2: ISI + KIRIM FINAL ----
    if step_sekarang == "STEP3_PART2":
        isi_step3_part2(page)
        print(f"   ✓ Step 3 (part 2) diisi. Sekarang KIRIM final...")

        # Klik tombol Kirim (final submit)
        if KONFIRMASI_SEBELUM_SUBMIT:
            input(f"\n   >> Cek isian final {nama}. Tekan ENTER untuk KIRIM...")

        # Tombol final biasanya #btn-Submit atau text "Kirim"
        kirim_btn = page.locator('#btn-Submit, button:has-text("Kirim"), input[value="Kirim"]')
        if kirim_btn.count() > 0:
            kirim_btn.first.click()
            page.wait_for_load_state("load")
            page.wait_for_timeout(1200)
            print(f"   ✅ {nama}: DATA BERHASIL DIKIRIM!")
        else:
            print(f"   ❌ Tombol Kirim tidak ditemukan untuk {nama}.")
            page.screenshot(path=f"no_kirim_btn_{nisn}.png", full_page=True)
            logout(page)
            return "NO_KIRIM_BUTTON"

        # Setelah kirim, logout
        logout(page)
        return "SUCCESS"
    else:
        print(f"   ⚠️ {nama}: posisi akhir tidak terduga ({step_sekarang}).")
        page.screenshot(path=f"posisi_akhir_tak_terduga_{nisn}.png", full_page=True)
        logout(page)
        return "UNEXPECTED_END"


# ==========================================
# MAIN
# ==========================================

sudah_bekerja_list, belum_bekerja_list = generate_daftar_status()

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False, slow_mo=150)
    context = browser.new_context()
    page = context.new_page()

    mulai_proses = False
    total_success = 0
    total_skip = 0
    total_error = 0

    for excel_row in range(5, sheet.max_row + 1):
        values = parse_row(sheet[excel_row])
        if not values:
            continue

        first_value = values[0].strip()
        if not first_value.isdigit():
            continue

        if len(values) < 3:
            continue

        nama = values[2].strip()

        if not mulai_proses:
            if nama.lower() == TARGET_NAMA.lower():
                mulai_proses = True
                print(f"\n✓ TARGET DITEMUKAN: {nama} (baris {excel_row})")
                print(f"  → Mulai proses dari sini sampai habis. Yang di atas diabaikan.\n")
            else:
                continue  # abaikan semua nama di atas TARGET_NAMA

        if len(values) < 14:
            print(f"⚠️ Baris {excel_row} data tidak lengkap, dilewati.")
            continue

        status = tentukan_status(values)

        # Hanya proses status BEKERJA
        if status != "BEKERJA":
            print(f"⏭️  {nama}: status {status} -> dilewati (bukan BEKERJA).")
            continue

        nisn = values[6].strip()
        if nisn.isdigit():
            nisn = nisn.zfill(10)
        hp_siswa = values[7].strip()
        nama_perusahaan = values[15].strip() if len(values) > 15 else ""

        try:
            result = proses_satu_alumni(page, nisn, nama, hp_siswa, status, nama_perusahaan)
            if result == "SUCCESS":
                total_success += 1
            elif result == "SKIPPED_ALREADY_DONE":
                total_skip += 1
            else:
                total_error += 1
        except Exception as e:
            print(f"   💥 ERROR saat proses {nama}: {e}")
            total_error += 1
            try:
                logout(page)
            except Exception:
                pass

        if MODE_TEST_SATU_ORANG:
            print("\n🧪 Mode test: berhenti setelah 1 alumni.")
            break

        # Jeda kecil antar siswa biar server tidak dibombardir
        time.sleep(1.2)

    if not mulai_proses:
        print(f"\n❌ Nama '{TARGET_NAMA}' tidak ditemukan di Excel.")

    print("\n" + "=" * 50)
    print(f"RINGKASAN:")
    print(f"  ✅ Berhasil dikirim : {total_success}")
    print(f"  ⏭️  Sudah terisi/skip : {total_skip}")
    print(f"  ❌ Error / stuck     : {total_error}")
    print("=" * 50)

    input("\nTekan ENTER untuk menutup browser...")
    browser.close()