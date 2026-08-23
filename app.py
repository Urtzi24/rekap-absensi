"""
APLIKASI REKAP ABSENSI
=================================================
Cara pakai:
  1. python app.py
  2. Buka browser: http://localhost:5000
"""

import os, re, sys, json, hmac, threading, webbrowser
from pathlib import Path
from datetime import datetime, timedelta
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

# ── INSTALL DEPENDENCIES ─────────────────────────────────────────
def install_deps():
    import subprocess
    pkgs = ['pandas','openpyxl','lxml','xlrd']
    for p in pkgs:
        try:
            __import__(p.split('[')[0])
        except ImportError:
            print(f"Installing {p}...")
            subprocess.check_call([sys.executable,'-m','pip','install',p,'-q'])

install_deps()

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── KONFIGURASI ──────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent
INPUT_DIR  = BASE_DIR / 'input'
OUTPUT_DIR = BASE_DIR / 'output'
MASTER_DIR = INPUT_DIR / 'master'

for d in [INPUT_DIR, OUTPUT_DIR, MASTER_DIR,
          OUTPUT_DIR/'harian', OUTPUT_DIR/'mingguan', OUTPUT_DIR/'bulanan']:
    d.mkdir(parents=True, exist_ok=True)

LOKASI_CONFIG = [
    # Daftar lokasi contoh.
    #
    # Versi yang dipakai sehari-hari memuat nama lokasi dan awalan nomor
    # induk yang sesungguhnya. Di sini semuanya diganti nama contoh:
    # daftar lokasi dan pola nomor induk adalah informasi milik pemberi
    # kerja, bukan milik aplikasinya.
    #
    # Bentuk datanya tetap persis sama, jadi cara kerja aplikasinya bisa
    # dibaca utuh. Ganti isi daftar ini dengan lokasi sendiri untuk
    # memakainya.
    #
    # sistem_shift menentukan bagaimana satu hari dibagi:
    #   3_SHIFT  — pagi, siang, malam
    #   2_SHIFT  — pagi, malam
    #   INTERNAL — jam kantor biasa, tanpa pembagian shift
    #
    # nik_map dipakai kalau satu orang pernah berganti nomor induk saat
    # pindah lokasi: kunci nomor lama, nilai nomor barunya.
    {'nama':'LOKASI SATU',     'sistem_shift':'3_SHIFT',  'nik_prefixes':['ABC','A'],  'kode':'lokasi_satu',
     'nik_map':{'A.0101-001':'ABC.0101-002'}},
    {'nama':'LOKASI DUA',      'sistem_shift':'3_SHIFT',  'nik_prefixes':['ABC'],       'kode':'lokasi_dua',      'nik_map':{}},
    {'nama':'LOKASI TIGA',     'sistem_shift':'3_SHIFT',  'nik_prefixes':['ABC'],       'kode':'lokasi_tiga',     'nik_map':{}},
    {'nama':'LOKASI EMPAT',    'sistem_shift':'3_SHIFT',  'nik_prefixes':['ABC'],       'kode':'lokasi_empat',    'nik_map':{}},
    {'nama':'LOKASI LIMA',     'sistem_shift':'2_SHIFT',  'nik_prefixes':['ABC','A'],  'kode':'lokasi_lima',     'nik_map':{}},
    {'nama':'LOKASI ENAM',     'sistem_shift':'INTERNAL', 'nik_prefixes':['ABC','A'],  'kode':'lokasi_enam',     'nik_map':{}},
    {'nama':'LOKASI TUJUH',    'sistem_shift':'INTERNAL', 'nik_prefixes':['ABC','A'],  'kode':'lokasi_tujuh',    'file_hint':'lokasi-tujuh', 'nik_map':{}},
    {'nama':'LOKASI DELAPAN',  'sistem_shift':'3_SHIFT',  'nik_prefixes':['D03'],       'kode':'lokasi_delapan',  'nik_map':{}},
    {'nama':'LOKASI SEMBILAN', 'sistem_shift':'3_SHIFT',  'nik_prefixes':['DM03','D03'],'kode':'lokasi_sembilan', 'nik_map':{}},
]

MONTHS_ID = ['','Januari','Februari','Maret','April','Mei','Juni',
             'Juli','Agustus','September','Oktober','November','Desember']

# ── FILTER JABATAN & STATUS ──────────────────────────────────────
# Jabatan WAJIB → selalu masuk JML (dari master)
MANDATORY_JAB_KEYWORDS = [
    'security officer',
    'anggota security',
    'satpam',
]

# Jabatan OPSIONAL → masuk JML hanya jika muncul di absen/patroli hari itu
OPTIONAL_JAB_KEYWORDS = [
    'spv',
    'supervisor',
    'admin',
    'kapam',
    'danton',
    'danru',
]

# Gabungan untuk filter awal (semua yang boleh masuk)
INCLUDE_JAB_KEYWORDS = MANDATORY_JAB_KEYWORDS + OPTIONAL_JAB_KEYWORDS

# Status resign / tidak aktif → DIBUANG dari rekap
RESIGN_KEYWORDS = [
    'resign', 'keluar', 'nonaktif', 'non aktif',
    'berhenti', 'terminated', 'term', 'inactive', 'tidak aktif',
]

def is_jabatan_valid(jab: str) -> bool:
    j = str(jab).strip().lower()
    if not j or j in ('nan', '-', ''):
        return False
    return any(k in j for k in INCLUDE_JAB_KEYWORDS)

def is_jabatan_mandatory(jab: str) -> bool:
    """True jika jabatan WAJIB dihitung di JML (dari master, tidak perlu hadir)."""
    j = str(jab).strip().lower()
    if not j or j in ('nan', '-', ''):
        return False
    return any(k in j for k in MANDATORY_JAB_KEYWORDS)

def is_status_aktif(status: str) -> bool:
    s = str(status).strip().lower()
    if not s or s in ('nan', '-', ''):
        return True  # kolom kosong → anggap aktif
    if any(k in s for k in RESIGN_KEYWORDS):
        return False
    return True

# ── PROCESSOR ────────────────────────────────────────────────────

def read_xls_flex(path):
    """Baca file XLS/XLSX dengan fallback engine."""
    path = str(path)
    try:
        tables = pd.read_html(path)
        if tables: return tables[0]
    except Exception:
        pass
    for engine in ['xlrd', 'openpyxl', None]:
        try:
            kwargs = {'engine': engine} if engine else {}
            return pd.read_excel(path, header=None, **kwargs)
        except Exception:
            pass
    raise ValueError(f"Tidak bisa membaca file: {path}")


def find_file(folder, keywords, exts=('.xls','.xlsx','.XLS','.XLSX'), exclude=None):
    """Temukan file di folder yang namanya mengandung keyword.
    Iterasi sorted (case-sensitive) agar konsisten lintas run.
    exclude: daftar kata yang BILA muncul di nama file → file dilewati
             (mis. ['patroli','master'] agar fallback absen tak salah ambil).
    """
    folder = Path(folder)
    if not folder.exists(): return None
    for f in sorted(folder.iterdir()):
        if f.suffix.lower() not in [e.lower() for e in exts]: continue
        name_low = f.name.lower().replace(' ','_').replace('-','_')
        if exclude and any(x.lower() in name_low for x in exclude):
            continue   # lewati file yang dikecualikan (mis. file patroli)
        if all(k.lower().replace(' ','_').replace('-','_') in name_low for k in keywords):
            return f
    return None


_OVERRIDE_CACHE = {'mtime': -1, 'data': set()}

def load_checkout_overrides():
    """
    Baca file override checkout manual.
    File: input/override_checkout.csv
    Kolom: NIK, Tanggal (YYYY-MM-DD), Status (VALID/INVALID), Catatan

    Return: set of (NIK, tanggal_str) yang di-override sebagai VALID.
    Hasil di-cache per mtime file — fungsi ini dipanggil untuk setiap file
    absen, ratusan kali saat rekap bulanan.
    """
    override_file = INPUT_DIR / 'override_checkout.csv'
    valid_set = set()
    if not override_file.exists():
        return valid_set
    try:
        mtime = override_file.stat().st_mtime
    except OSError:
        return valid_set  # file terhapus di sela pengecekan
    if _OVERRIDE_CACHE['mtime'] == mtime:
        return _OVERRIDE_CACHE['data']
    try:
        import csv
        with open(override_file, encoding='utf-8-sig', newline='') as f:
            reader = csv.DictReader(f)
            for row in reader:
                nik    = str(row.get('NIK','')).strip()
                tgl    = str(row.get('Tanggal','')).strip()
                status = str(row.get('Status','')).strip().upper()
                if nik and tgl and status == 'VALID':
                    valid_set.add((nik, tgl))
        if valid_set:
            print(f"  [INFO] Override checkout: {len(valid_set)} entri dimuat dari override_checkout.csv")
        _OVERRIDE_CACHE['mtime'] = mtime
        _OVERRIDE_CACHE['data']  = valid_set
    except Exception as e:
        print(f"  [WARN] Gagal baca override_checkout.csv: {e}")
    return valid_set


def load_keterangan_default_lokasi():
    """
    Baca keterangan default per lokasi.
    File: input/keterangan_default_lokasi.csv
    Kolom: Lokasi, Keterangan_Default

    Return: dict { nama_lokasi: keterangan_default }
    Dipakai sebagai fallback jika tidak ada keterangan spesifik NIK+tanggal.
    """
    f = INPUT_DIR / 'keterangan_default_lokasi.csv'
    result = {}
    if not f.exists():
        return result
    try:
        import csv
        with open(f, encoding='utf-8-sig', newline='') as fh:
            for row in csv.DictReader(fh):
                lok = str(row.get('Lokasi', '')).strip().upper()
                ket = str(row.get('Keterangan_Default', '')).strip()
                if lok and ket:
                    result[lok] = ket
    except Exception as e:
        print(f'  [WARN] Gagal baca keterangan_default_lokasi.csv: {e}')
    return result


def load_keterangan():
    """
    Baca file keterangan manual untuk Tabel 3.
    File: input/keterangan_tabel3.csv
    Kolom: NIK, Tanggal (YYYY-MM-DD), Keterangan

    Return: dict { (NIK, tanggal_str): keterangan_str }
    """
    f = INPUT_DIR / 'keterangan_tabel3.csv'
    result = {}
    if not f.exists():
        return result
    try:
        import csv
        with open(f, encoding='utf-8-sig', newline='') as fh:
            for row in csv.DictReader(fh):
                nik = str(row.get('NIK','')).strip()
                tgl = str(row.get('Tanggal','')).strip()
                ket = str(row.get('Keterangan','')).strip()
                if nik and tgl and ket:
                    result[(nik, tgl)] = ket
        if result:
            print(f"  [INFO] Keterangan Tabel 3: {len(result)} entri dimuat")
    except Exception as e:
        print(f"  [WARN] Gagal baca keterangan_tabel3.csv: {e}")
    return result


def find_master(lokasi_kode):
    """Cari file master anggota untuk lokasi tertentu."""
    kode = lokasi_kode.replace('_',' ')
    variants = [
        [lokasi_kode],
        [kode],
        [lokasi_kode.replace('_','')],
    ]
    for v in variants:
        f = find_file(MASTER_DIR, v)
        if f: return f
    # Cari semua file di master, ambil yang paling mirip
    for f in MASTER_DIR.iterdir():
        if f.suffix.lower() in ('.xls','.xlsx'):
            if lokasi_kode.replace('_','') in f.stem.lower().replace(' ','').replace('_',''):
                return f
    return None


def find_harian_files(tanggal, lokasi_kode, file_hint=None):
    """Cari file absen & patroli harian untuk 1 lokasi.
    Mendukung 2 struktur folder:
      - Lama: input/harian/YYYY-MM-DD/
      - Baru:  input/harian/YYYY-MM/YYYY-MM-DD/
    """
    bulan = tanggal[:7]  # 'YYYY-MM'
    folder_baru = INPUT_DIR / 'harian' / bulan / tanggal
    folder_lama = INPUT_DIR / 'harian' / tanggal
    folder = folder_baru if folder_baru.exists() else folder_lama
    if not folder.exists(): return None, None, None, None

    kode_variants = [lokasi_kode, lokasi_kode.replace('_',''), lokasi_kode.replace('_',' ')]
    # Tambah file_hint jika ada (misal 'lokasi-tujuh' untuk LOKASI TUJUH)
    if file_hint and file_hint not in kode_variants:
        kode_variants.insert(0, file_hint)

    absen = None
    for kv in kode_variants:
        absen = find_file(folder, [kv, 'absen'])
        if absen: break
    if not absen:
        for kv in kode_variants:
            absen = find_file(folder, [kv], exclude=['patroli', 'master'])
            if absen: break

    p1 = None
    kode_clean = lokasi_kode.replace('_','').lower()
    hint_clean = file_hint.replace('-','').replace('_','').lower() if file_hint else kode_clean
    for kv in kode_variants:
        p1 = (find_file(folder, ['patroli', kv]) or
              find_file(folder, [kv, 'patroli']) or
              find_file(folder, ['patroli', kv.replace('_','')]) or
              find_file(folder, [kv.replace('_',''), 'patroli']))
        if p1: break
    # Fallback: nama file mengandung 'patroli' dan kode lokasi (tanpa underscore)
    if not p1:
        for f in sorted(folder.iterdir()):
            if f.suffix.lower() not in ('.xls','.xlsx'): continue
            nm = f.name.lower().replace('_','').replace('-','').replace(' ','')
            if 'patroli' in nm and (kode_clean in nm or hint_clean in nm):
                p1 = f
                break

    p2 = None
    if p1:
        kode_clean = lokasi_kode.replace('_','').lower()
        p1_stem_norm = p1.stem.lower().replace('_','').replace('-','').replace(' ','')
        candidates = []
        for f in sorted(folder.iterdir()):
            if f.suffix.lower() not in ('.xls','.xlsx'): continue
            if f == p1: continue
            # Skip file dengan stem yang sama (beda ekstensi saja) — hindari duplikat P1
            f_stem_norm = f.stem.lower().replace('_','').replace('-','').replace(' ','')
            if f_stem_norm == p1_stem_norm: continue
            nm = f.name.lower().replace('_','').replace('-','').replace(' ','')
            if 'patroli' in nm and kode_clean in nm:
                candidates.append(f)
        if candidates: p2 = candidates[0]

    # Deteksi p1_alt: versi ekstensi alternatif dari p1 (xls↔xlsx)
    # Berguna ketika kedua versi punya data yang sedikit berbeda (misal LOKASI LIMA)
    p1_alt = None
    if p1:
        p1_norm = p1.stem.lower().replace('_','').replace('-','').replace(' ','')
        alt_ext = '.xlsx' if p1.suffix.lower() == '.xls' else '.xls'
        for f in sorted(folder.iterdir()):
            if f == p1: continue
            if f.suffix.lower() != alt_ext: continue
            fs = f.stem.lower().replace('_','').replace('-','').replace(' ','')
            if fs == p1_norm:
                p1_alt = f
                break

    return absen, p1, p2, p1_alt


_MASTER_CACHE = {}

def load_master(filepath, nik_prefixes):
    """Load master dengan cache (kunci: path + mtime + prefix NIK).
    Rekap mingguan/bulanan memanggil ini untuk file yang sama ratusan kali;
    cache memangkas waktu proses drastis. Return salinan agar aman dimutasi."""
    try:
        key = (str(filepath), Path(filepath).stat().st_mtime, tuple(nik_prefixes))
    except OSError:
        return _load_master_uncached(filepath, nik_prefixes)
    if key not in _MASTER_CACHE:
        # Buang entri lama file yang sama (mtime beda) agar memori tidak menumpuk
        for k in [k for k in _MASTER_CACHE if k[0] == key[0]]:
            del _MASTER_CACHE[k]
        _MASTER_CACHE[key] = _load_master_uncached(filepath, nik_prefixes)
    return _MASTER_CACHE[key].copy()


def _load_master_uncached(filepath, nik_prefixes):
    """Load data master anggota — hanya jabatan valid & status aktif."""
    try:
        df = read_xls_flex(filepath)
        if df is None or df.empty:
            return pd.DataFrame(columns=['NIK','Nama','Jabatan','Status','Lokasi'])

        if df.shape[1] >= 2:
            # ── Deteksi baris header ──────────────────────────────
            for i, row in df.iterrows():
                vals = [str(v).strip().upper() for v in row.values]
                if any('NIK' in v or 'NIP' in v for v in vals):
                    df.columns = df.iloc[i]
                    df = df.iloc[i+1:].reset_index(drop=True)
                    break

            # ── Normalisasi nama kolom ────────────────────────────
            col_map = {}
            for c in df.columns:
                cs = str(c).strip().upper()
                if 'NIK' in cs or 'NIP' in cs:                        col_map[c] = 'NIK'
                elif 'NAMA' in cs:                                     col_map[c] = 'Nama'
                elif 'JABATAN' in cs or cs in ('JAB','POSISI','POS'): col_map[c] = 'Jabatan'
                elif 'STATUS' in cs:                                   col_map[c] = 'Status'
                elif 'LOKASI' in cs or 'LOC' in cs:                   col_map[c] = 'Lokasi'
                elif any(k in cs for k in ('MULAI','BERGABUNG','MASUK','START','JOIN','TGL MULAI')):
                    col_map[c] = 'TanggalMulai'
            df = df.rename(columns=col_map)

            if 'NIK' not in df.columns:
                df.columns = ['NIK','Nama'] + list(df.columns[2:])

            df['NIK']  = df['NIK'].astype(str).str.strip()
            df['Nama'] = df['Nama'].astype(str).str.strip() if 'Nama' in df.columns else df.iloc[:,1].astype(str).str.strip()

            # ── Filter 1: NIK valid (prefix sesuai lokasi) ────────
            pattern = '|'.join([f'^{p}' for p in nik_prefixes])
            mask = df['NIK'].str.match(pattern, na=False)
            mask &= ~df['NIK'].str.match(r'^[:\.\s]', na=False)
            mask &= df['NIK'].str.len() > 3

            # ── Filter 2: Status AKTIF (buang resign/keluar) ──────
            if 'Status' in df.columns:
                mask_status = df['Status'].apply(is_status_aktif)
                n_resign = (~mask_status & mask).sum()
                if n_resign > 0:
                    print(f"    [INFO] {n_resign} anggota resign/nonaktif dibuang dari master")
                mask &= mask_status

            # ── Filter 3: Jabatan valid ───────────────────────────
            if 'Jabatan' in df.columns:
                mask_jab = df['Jabatan'].apply(is_jabatan_valid)
                n_excluded = (~mask_jab & mask).sum()
                if n_excluded > 0:
                    print(f"    [INFO] {n_excluded} anggota jabatan lain dibuang (non-security)")
                mask &= mask_jab

            result = df[mask].copy().reset_index(drop=True)

            # ── Buang baris dengan nama kotor (awalan ": ") → data entri error ──
            if 'Nama' in result.columns:
                bad_name_mask = result['Nama'].str.match(r'^:\s', na=False)
                n_bad = bad_name_mask.sum()
                if n_bad > 0:
                    print(f"    [INFO] {n_bad} baris nama tidak valid (awalan ':') dibuang")
                result = result[~bad_name_mask].copy().reset_index(drop=True)
                result['Nama'] = result['Nama'].str.strip()

            # ── Tandai jabatan wajib vs opsional ─────────────────────
            if 'Jabatan' in result.columns:
                result['is_optional'] = ~result['Jabatan'].apply(is_jabatan_mandatory)
            else:
                result['is_optional'] = False

            # ── Deduplikasi nama: 1 orang bisa punya 2 NIK (ABC + A) ─
            # Prioritaskan NIK berawalan ABC, simpan semua NIK alternatif
            # ke kolom nik_alt agar tetap bisa dipakai saat filter absen
            if 'Nama' in result.columns:
                result['Nama_norm'] = result['Nama'].str.strip().str.upper()
                # Urutkan: ABC. dulu, lalu yang lain
                result['_prio'] = result['NIK'].str.upper().str.startswith('ABC').map({True: 0, False: 1})
                result = result.sort_values(['Nama_norm', '_prio']).reset_index(drop=True)

                # Kumpulkan semua NIK alternatif per nama
                # Karena sudah sort ABC dulu, NIK pertama = canonical, sisanya = alternatif
                nik_alts = (
                    result.groupby('Nama_norm')['NIK']
                    .apply(list)
                    .to_dict()
                )
                nik_alts_secondary = {n: niks[1:] for n, niks in nik_alts.items()}
                result['nik_alternatives'] = result['Nama_norm'].map(
                    lambda n: nik_alts_secondary.get(n, [])
                )

                n_before_dedup = len(result)
                result = result.drop_duplicates(subset='Nama_norm', keep='first').copy()
                n_removed = n_before_dedup - len(result)
                if n_removed > 0:
                    print(f"    [INFO] {n_removed} duplikat nama dihapus (1 orang 2 NIK)")

                result = result.drop(columns=['Nama_norm', '_prio'], errors='ignore')

            # ── Normalisasi TanggalMulai → string YYYY-MM-DD ──────
            if 'TanggalMulai' in result.columns:
                result['TanggalMulai'] = (
                    pd.to_datetime(result['TanggalMulai'], errors='coerce')
                    .dt.strftime('%Y-%m-%d')
                )

            print(f"    [INFO] Master tersisa: {len(result)} anggota aktif "
                  f"(wajib={int((~result['is_optional']).sum())}, "
                  f"opsional={int(result['is_optional'].sum())})")
            return result

    except Exception as e:
        print(f"  [WARN] Gagal load master {filepath}: {e}")
    return pd.DataFrame(columns=['NIK','Nama','Jabatan','Status','Lokasi'])


def get_shift(hour, sistem):
    if sistem in ('3_SHIFT', 'INTERNAL'):
        if 6 <= hour < 15:    return 'PAGI'    # 06:00–14:59
        elif 15 <= hour < 23: return 'SIANG'   # 15:00–22:59
        else:                 return 'MALAM'   # 23:00–05:59
    else:  # 2_SHIFT
        return 'PAGI' if 6 <= hour < 18 else 'MALAM'


def parse_absen(filepath, valid_niks, tanggal, sistem_shift, nik_map={}):
    """
    Parse file absensi harian dari sistem TIME.

    Format : HTML disimpan sbg .xls — 5 kolom:
             NIK/Username | Nama Lengkap | Nama Lokasi | Jam Masuk | Jam Keluar

    Aturan:
    1. NIK sama + shift SAMA  → duplikat jaringan → ambil 1 (durasi terpanjang)
    2. NIK sama + shift BEDA  → over shift        → hitung keduanya
    3. Cek-in  = baris ada di file (Jam Masuk terisi)
    4. Cek-out = Jam Keluar terisi di baris yang sama
    """
    try:
        df = read_xls_flex(filepath)
        if df is None or df.empty:
            return pd.DataFrame()

        # ── Normalisasi kolom ─────────────────────────────────────
        # Deteksi baris header
        header_row = None
        for i, row in df.iterrows():
            vals = [str(v).strip().upper() for v in row.values]
            if any('NIK' in v or 'USERNAME' in v for v in vals):
                header_row = i
                break

        if header_row is not None:
            df.columns = df.iloc[header_row].astype(str).str.strip()
            df = df.iloc[header_row + 1:].reset_index(drop=True)

        # Map kolom → standar
        col_map = {}
        for c in df.columns:
            cu = str(c).strip().upper()
            if any(k in cu for k in ['NIK','USERNAME','USER NAME']):
                col_map[c] = 'NIK'
            elif 'NAMA' in cu and 'LOKASI' not in cu and 'KERJA' not in cu:
                col_map[c] = 'Nama'
            elif any(k in cu for k in ['MASUK','JAM IN','TIME IN','CHECK IN','CHECKIN']):
                col_map[c] = 'JamMasuk'
            elif any(k in cu for k in ['KELUAR','JAM OUT','TIME OUT','CHECK OUT','CHECKOUT']):
                col_map[c] = 'JamKeluar'
        df = df.rename(columns=col_map)

        # Fallback: posisi kolom
        if 'NIK' not in df.columns and df.shape[1] >= 4:
            cols = ['NIK', 'Nama']
            if df.shape[1] >= 5: cols.append('LokasiKerja')
            cols += ['JamMasuk', 'JamKeluar']
            df.columns = cols[:df.shape[1]]

        # ── Bersihkan NIK ─────────────────────────────────────────
        df['NIK'] = df['NIK'].astype(str).str.strip()
        if nik_map:
            df['NIK'] = df['NIK'].replace(nik_map)

        # Buang baris NIK tidak valid (header sisa, kosong, dll)
        df = df[df['NIK'].str.match(r'^[A-Za-z0-9]', na=False)].copy()

        # Filter NIK valid dari master — hanya Kapam/Danton/Danru
        # Jika valid_niks kosong (tidak ada master / tidak ada yang cocok) → hasil kosong
        if valid_niks:
            df = df[df['NIK'].isin(valid_niks)].copy()
        else:
            return pd.DataFrame()  # tidak ada master → tidak ada data
        if df.empty:
            return df

        # ── Pengaman: pastikan ini benar file absen ───────────────
        # (bila file patroli/master keliru lolos, kolom Jam tak ada → berhenti rapi)
        if 'JamMasuk' not in df.columns or 'JamKeluar' not in df.columns:
            print(f"  [WARN] Bukan format absen (kolom Jam Masuk/Keluar tidak ada): {Path(filepath).name}")
            return pd.DataFrame()

        # ── Parse waktu ───────────────────────────────────────────
        df['JamMasuk']  = pd.to_datetime(df['JamMasuk'],  errors='coerce')
        df['JamKeluar'] = pd.to_datetime(df['JamKeluar'], errors='coerce')

        # Filter checkout yang tanggalnya tidak wajar (lebih dari 30 jam setelah check-in)
        # Batas 30 jam: cukup untuk jaga 24 jam yang checkout sedikit molor,
        # tapi masih membuang data rusak (checkout 2+ hari setelah check-in)
        # Pengecualian: NIK+tanggal yang ada di override_checkout.csv (Status=VALID)
        checkout_overrides = load_checkout_overrides()
        mask_overtime = (
            df['JamKeluar'].notna() &
            ((df['JamKeluar'] - df['JamMasuk']).dt.total_seconds() > 108000)
        )
        if checkout_overrides:
            mask_overridden = df.apply(
                lambda r: (str(r['NIK']), tanggal) in checkout_overrides, axis=1
            )
            mask_invalid_keluar = mask_overtime & ~mask_overridden
            n_saved = (mask_overtime & mask_overridden).sum()
            if n_saved > 0:
                print(f"    [INFO] {n_saved} checkout >30 jam dibiarkan valid (ada di override_checkout.csv)")
        else:
            mask_invalid_keluar = mask_overtime
        df.loc[mask_invalid_keluar, 'JamKeluar'] = pd.NaT
        if mask_invalid_keluar.sum() > 0:
            print(f"    [INFO] {mask_invalid_keluar.sum()} checkout tidak valid (>30 jam) dikosongkan")

        # Buang baris tanpa Jam Masuk
        df = df[df['JamMasuk'].notna()].copy()
        if df.empty:
            return df

        # ── Filter tanggal ────────────────────────────────────────
        df['Tanggal'] = df['JamMasuk'].dt.date.astype(str)
        df = df[df['Tanggal'] == tanggal].copy()
        if df.empty:
            return df

        # ── Tentukan Shift ────────────────────────────────────────
        df['Jam']   = df['JamMasuk'].dt.hour
        df['Shift'] = df['Jam'].apply(lambda h: get_shift(h, sistem_shift))

        # ── Hitung Durasi ─────────────────────────────────────────
        df['Durasi'] = (df['JamKeluar'] - df['JamMasuk']).dt.total_seconds() / 60
        df['Durasi'] = df['Durasi'].fillna(0).clip(lower=0)

        # ── Deduplikasi ───────────────────────────────────────────
        # NIK + Shift SAMA → duplikat jaringan → ambil durasi TERPANJANG
        # NIK + Shift BEDA → over shift        → biarkan keduanya
        n_before = len(df)
        df_sorted = df.sort_values(
            ['NIK', 'Shift', 'Durasi', 'JamMasuk'],
            ascending=[True, True, False, True]
        )
        df_clean = df_sorted.drop_duplicates(
            subset=['NIK', 'Shift'], keep='first'
        ).copy()
        n_removed = n_before - len(df_clean)
        if n_removed > 0:
            print(f"    [INFO] Hapus {n_removed} duplikat jaringan")

        # ── Flag Cek-In & Cek-Out ─────────────────────────────────
        # Cek-in  = baris ada = True selalu
        # Cek-out = Jam Keluar TERISI (tidak NaT/kosong)
        df_clean['CekIn']         = True
        df_clean['CekOut']        = df_clean['JamKeluar'].notna()
        df_clean['BelumCheckout'] = ~df_clean['CekOut']

        # ── Log ringkasan ─────────────────────────────────────────
        n  = len(df_clean)
        ni = int(df_clean['CekIn'].sum())
        no = int(df_clean['CekOut'].sum())
        by_shift = df_clean.groupby('Shift').size().to_dict()
        print(f"    [INFO] {Path(filepath).name}: "
              f"{n} anggota | CekIn={ni} | CekOut={no} | Shift={by_shift}")

        return df_clean.reset_index(drop=True)

    except Exception as e:
        import traceback
        print(f"  [WARN] Gagal parse absen {filepath}: {e}")
        print(traceback.format_exc())
        return pd.DataFrame()


def parse_patroli(f1, f2, valid_niks, sistem_shift, f1_alt=None, nik_map=None):
    """
    Parse file patroli dari sistem TIME (.xlsx).

    nik_map: peta NIK alternatif → NIK kanonis (mis. 'A.0101-238' → 'ABC.0101-150')
             agar tanda patroli anggota ber-NIK ganda tercatat di NIK master.

    Format:
    - Baris 0: NIK | Plant | Nama | [tanggal datetime] | nan | nan | ... | [tanggal+1]
    - Baris 1: nan | nan | nan | 07:00:00 | 08:00:00 | ... | 00:00:00
    - Baris 2+: NIK | Plant | Nama | V/!/X/nan | ...

    Tanda valid: V, !, X (semua = sudah patroli)
    """
    VALID_TANDA = {'V', '!', 'v'}  # X tidak dihitung sebagai patroli valid

    result = {
        nik: {'patroli_pagi': False, 'patroli_siang': False, 'patroli_malam': False,
              'jam_valid': set()}   # jam_valid = kumpulan jam (0-23) yang ada tanda V/!
        for nik in valid_niks
    }

    # Peta warna background → simbol patroli
    # Hijau = patroli valid (V), Merah = tidak valid (X), Kuning = catatan (!)
    WARNA_HIJAU  = {'00FF00','92D050','70AD47','00B050','C6EFCE',
                    'E2EFDA','CCFFCC','99FF99','66FF66','33CC33','339933'}
    WARNA_KUNING = {'FFFF00','FFD966','FFC000','FFFF99','FFFACD','FFE699',
                    'FFF2CC','F9FF00','FFEC00','FFDD00','FFCC00'}
    WARNA_MERAH  = {'FF0000','FF4444','C00000','FF6666','FFB3B3',
                    'FFCCCC','FC0000','CC0000','990000','FF3333','FF1111'}

    def _get_tanda_dari_sel(cell):
        """Baca simbol dari sel: cek teks dulu, lalu warna background."""
        # Cek teks
        val = str(cell.value).strip() if cell.value is not None else ''
        if val in VALID_TANDA:
            return val
        # Teks X tetap dibaca (untuk dibuang karena bukan VALID_TANDA)
        if val in {'X', 'x', '1'}:
            return 'X'

        # Tidak ada teks → cek warna background
        try:
            fill = cell.fill
            if fill and fill.fill_type not in (None, 'none'):
                fg = fill.fgColor
                if fg:
                    # Warna bisa berupa hex ARGB (8 digit) atau hex RGB (6 digit)
                    hex_color = ''
                    if fg.type == 'rgb':
                        hex_color = fg.rgb[-6:].upper()  # ambil 6 digit terakhir (buang alpha)
                    elif fg.type == 'theme':
                        pass  # warna tema tidak bisa dibaca langsung, lewati

                    if hex_color:
                        if hex_color in WARNA_HIJAU:
                            return 'V'
                        elif hex_color in WARNA_KUNING:
                            return '!'
                        elif hex_color in WARNA_MERAH:
                            return 'X'
        except:
            pass

        return ''  # kosong / tidak ada tanda

    def _proses_file(filepath):
        try:
            filepath_str = str(filepath)
            is_xlsx = filepath_str.lower().endswith('.xlsx')

            if is_xlsx:
                # ── Mode .xlsx: openpyxl → bisa baca teks + warna ──────────
                import openpyxl
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows())
                if len(rows) < 3:
                    return

                jam_row   = rows[1]
                data_rows = rows[2:]

                col_jam = {}
                for ci in range(3, len(jam_row)):
                    cell = jam_row[ci]
                    try:
                        jam_val = cell.value
                        if jam_val is None: continue
                        h = int(str(jam_val).strip().split(':')[0])
                        col_jam[ci] = h
                    except:
                        continue

                print(f"    [INFO] {Path(filepath).name}: "
                      f"{len(data_rows)} anggota, {len(col_jam)} kolom jam [xlsx]")

                found = 0
                for row in data_rows:
                    try:
                        nik = str(row[0].value).strip() if row[0].value is not None else ''
                    except:
                        nik = ''
                    if not nik or nik in ('NIK', 'nan', '', '-', 'None'):
                        continue
                    if not (nik[0].isalpha() or nik[0].isdigit()):
                        continue
                    if nik_map:
                        nik = nik_map.get(nik, nik)

                    pagi = siang = malam = False
                    jam_set = set()
                    for ci, h in col_jam.items():
                        try:
                            tanda = _get_tanda_dari_sel(row[ci])
                        except:
                            continue
                        if tanda not in VALID_TANDA:
                            continue
                        jam_set.add(h)   # catat jam yang ada tanda V/!
                        if sistem_shift == '2_SHIFT':
                            if 7 <= h < 18: pagi  = True  # P1 mulai jam 07:00
                            else:           malam = True  # termasuk h=6 (akhir shift malam)
                        else:  # 3_SHIFT & INTERNAL
                            if 6 <= h < 15:    pagi  = True   # 06:00–14:59
                            elif 15 <= h < 23: siang = True   # 15:00–22:59
                            else:              malam = True   # 23:00–05:59

                    if nik not in result:
                        result[nik] = {'patroli_pagi': False, 'patroli_siang': False,
                                       'patroli_malam': False, 'jam_valid': set()}
                    result[nik]['patroli_pagi']  = result[nik]['patroli_pagi']  or pagi
                    result[nik]['patroli_siang'] = result[nik]['patroli_siang'] or siang
                    result[nik]['patroli_malam'] = result[nik]['patroli_malam'] or malam
                    result[nik]['jam_valid'] |= jam_set
                    if pagi or siang or malam:
                        found += 1

                print(f"    [INFO] {found} anggota ada tanda patroli")

            else:
                # ── Mode .xls: pandas → baca teks saja (warna tidak tersedia) ─
                try:
                    df = pd.read_excel(filepath, header=None, engine='xlrd')
                except Exception:
                    try:
                        tables = pd.read_html(filepath_str)
                        df = tables[0]
                    except Exception:
                        print(f"    [WARN] Tidak bisa baca {Path(filepath).name}")
                        return

                if df.shape[0] < 3 or df.shape[1] < 4:
                    return

                jam_row = df.iloc[1].tolist()
                data    = df.iloc[2:].reset_index(drop=True)

                col_jam = {}
                for ci in range(3, len(jam_row)):
                    try:
                        jam_val = jam_row[ci]
                        if pd.isna(jam_val): continue
                        h = int(str(jam_val).strip().split(':')[0])
                        col_jam[ci] = h
                    except:
                        continue

                print(f"    [INFO] {Path(filepath).name}: "
                      f"{len(data)} anggota, {len(col_jam)} kolom jam [xls]")

                found = 0
                for _, row in data.iterrows():
                    nik = str(row.iloc[0]).strip()
                    if not nik or nik in ('NIK', 'nan', '', '-', 'None'):
                        continue
                    if not (nik[0].isalpha() or nik[0].isdigit()):
                        continue
                    if nik_map:
                        nik = nik_map.get(nik, nik)

                    pagi = siang = malam = False
                    jam_set = set()
                    for ci, h in col_jam.items():
                        try:
                            val = str(row.iloc[ci]).strip()
                        except:
                            continue
                        if val not in VALID_TANDA:
                            continue
                        jam_set.add(h)   # catat jam yang ada tanda V/!
                        if sistem_shift == '2_SHIFT':
                            if 7 <= h < 18: pagi  = True  # P1 mulai jam 07:00
                            else:           malam = True  # termasuk h=6 (akhir shift malam)
                        else:  # 3_SHIFT & INTERNAL
                            if 6 <= h < 15:    pagi  = True   # 06:00–14:59
                            elif 15 <= h < 23: siang = True   # 15:00–22:59
                            else:              malam = True   # 23:00–05:59

                    if nik not in result:
                        result[nik] = {'patroli_pagi': False, 'patroli_siang': False,
                                       'patroli_malam': False, 'jam_valid': set()}
                    result[nik]['patroli_pagi']  = result[nik]['patroli_pagi']  or pagi
                    result[nik]['patroli_siang'] = result[nik]['patroli_siang'] or siang
                    result[nik]['patroli_malam'] = result[nik]['patroli_malam'] or malam
                    result[nik]['jam_valid'] |= jam_set
                    if pagi or siang or malam:
                        found += 1

                print(f"    [INFO] {found} anggota ada tanda patroli")

        except Exception as e:
            import traceback
            print(f"    [WARN] Gagal baca {filepath}: {e}")
            print(traceback.format_exc())

    if f1 and Path(f1).exists():
        _proses_file(f1)

    # f1_alt: versi ekstensi alternatif P1 (misal xlsx jika p1 adalah xls)
    if f1_alt and Path(f1_alt).exists():
        _proses_file(f1_alt)

    if f2 and Path(f2).exists():
        _proses_file(f2)

    # Log ringkasan
    n_p = sum(1 for v in result.values() if v['patroli_pagi'])
    n_s = sum(1 for v in result.values() if v['patroli_siang'])
    n_m = sum(1 for v in result.values() if v['patroli_malam'])
    print(f"    [INFO] Patroli — Pagi:{n_p} Siang:{n_s} Malam:{n_m}")

    return result


def _patroli_dalam_jendela(row, jam_valid):
    """True jika ada tanda patroli (V/!) di antara jam masuk s.d. jam keluar.

    Mengganti logika lama (kantong shift) yang salah-vonis saat anggota
    patroli di jam batas shift (mis. Khairul 15 Mei patroli jam 18:00).
    """
    if not jam_valid:
        return False                      # tidak ada tanda V/! sama sekali
    jm = row.get('JamMasuk') if hasattr(row, 'get') else row['JamMasuk']
    jk = row.get('JamKeluar') if hasattr(row, 'get') else row['JamKeluar']
    if pd.isna(jm):
        return bool(jam_valid)
    if pd.isna(jk):                       # belum check-out → cukup ada tanda hari itu
        return bool(jam_valid)
    # Bangun daftar jam kerja (jam-per-jam, termasuk jam check-out, tangani lewat tengah malam)
    window = set()
    cur = jm.replace(minute=0, second=0, microsecond=0)
    guard = 0
    while cur <= jk and guard < 48:
        window.add(cur.hour)
        cur += pd.Timedelta(hours=1)
        guard += 1
    return bool(jam_valid & window)


def hitung_stats(absen, patroli, sistem_shift):
    """
    Hitung statistik per shift.

    Status per anggota:
    ✅ Hijau  = CekIn ✔ + CekOut ✔ + Patroli ✔
    ⚠️ Kuning = CekIn ✔ tapi CekOut ✘ ATAU tidak ada laporan
    ❌ Merah  = CekIn ✔ tapi Patroli ✘
    """
    shifts_aktif = ['PAGI','MALAM'] if sistem_shift == '2_SHIFT' else ['PAGI','SIANG','MALAM']
    shift_stats  = {}

    for shift in ['PAGI','SIANG','MALAM']:
        if shift not in shifts_aktif:
            shift_stats[shift] = {
                'niks':[], 'jml':0, 'cekin':0, 'cekout':0, 'patroli':0,
                'hijau':0, 'kuning':0, 'merah':0
            }
            continue

        # Filter baris shift ini
        df_s = absen[absen['Shift'] == shift] if not absen.empty else pd.DataFrame()
        if df_s.empty:
            shift_stats[shift] = {
                'niks':[], 'jml':0, 'cekin':0, 'cekout':0, 'patroli':0,
                'hijau':0, 'kuning':0, 'merah':0
            }
            continue

        niks   = df_s['NIK'].tolist()
        n_jml  = len(df_s)

        # Cek-in: semua yang ada di absen = sudah cek-in
        n_ci   = int(df_s['CekIn'].sum()) if 'CekIn' in df_s.columns else n_jml

        # Cek-out: kolom CekOut = True jika JamKeluar terisi
        n_co   = int(df_s['CekOut'].sum()) if 'CekOut' in df_s.columns else 0

        # Patroli: cek tanda V/! dalam jendela jam kerja nyata (jam masuk s.d. keluar)
        # n_pat dihitung di loop per-anggota di bawah.
        n_pat = 0

        # Status per anggota
        n_hijau = n_kuning = n_merah = 0
        bermasalah = []  # daftar anggota tidak checkout ATAU tidak patroli
        for _, row in df_s.iterrows():
            nik    = row['NIK']
            nama   = row['Nama'] if 'Nama' in row else nik
            co_ok  = bool(row['CekOut']) if 'CekOut' in row else False
            jam_valid = patroli.get(nik, {}).get('jam_valid', set())
            pat_ok = _patroli_dalam_jendela(row, jam_valid)
            if pat_ok:
                n_pat += 1

            if co_ok and pat_ok:
                n_hijau  += 1   # ✅ Cek-in + Cek-out + Patroli
            elif not co_ok:
                n_kuning += 1   # ⚠️ Hadir tapi tidak cek-out
                alasan = 'Tidak Check-Out'
                if not pat_ok:
                    alasan += ' & Tidak Patroli'
                bermasalah.append({'nik': nik, 'nama': nama, 'shift': shift, 'alasan': alasan})
            elif not pat_ok:
                n_merah  += 1   # ❌ Hadir tapi tidak patroli
                bermasalah.append({'nik': nik, 'nama': nama, 'shift': shift, 'alasan': 'Tidak Patroli'})

        shift_stats[shift] = {
            'niks': niks, 'jml': n_jml,
            'cekin': n_ci, 'cekout': n_co, 'patroli': n_pat,
            'hijau': n_hijau, 'kuning': n_kuning, 'merah': n_merah,
            'bermasalah': bermasalah
        }

    # Total semua shift
    ts = sum(s['jml']     for s in shift_stats.values())
    tc = sum(s['cekin']   for s in shift_stats.values())
    to = sum(s['cekout']  for s in shift_stats.values())
    tp = sum(s['patroli'] for s in shift_stats.values())
    pct = lambda a, b: f"{a/b*100:.2f}%" if b else "0.00%"

    return {
        **{f'shift_{s.lower()}': shift_stats[s] for s in ['PAGI','SIANG','MALAM']},
        'total_shift':   ts,
        'total_cekin':   tc,
        'total_cekout':  to,
        'total_patroli': tp,
        'pct_cekin':     pct(tc, ts),
        'pct_cekout':    pct(to, ts),
        'pct_patroli':   pct(tp, ts),
    }


def proses_lokasi(cfg, tanggal, skip_excel=False):
    """Proses rekap 1 lokasi untuk 1 tanggal."""
    nama   = cfg['nama']
    kode   = cfg['kode']
    sistem = cfg['sistem_shift']
    result = {
        'nama': nama, 'kode': kode, 'sistem_shift': sistem,
        'status': 'SKIP', 'pesan': '', 'output': None,
        'total_shift':0,'total_cekin':0,'total_cekout':0,'total_patroli':0,
        'pct_cekin':'0%','pct_cekout':'0%','pct_patroli':'0%',
        'shift_pagi':{},'shift_siang':{},'shift_malam':{},'total_anggota':0,'libur':0,
    }

    file_hint = cfg.get('file_hint')

    f_master = find_master(kode)
    f_absen, f_p1, f_p2, f_p1_alt = find_harian_files(tanggal, kode, file_hint)

    if not f_absen:
        pesan = ('File tidak ditemukan (lokasi internal)'
                 if sistem == 'INTERNAL'
                 else f'File absen tidak ditemukan di input/harian/{tanggal}/')
        result['pesan'] = pesan
        return result

    try:
        master = load_master(f_master, cfg['nik_prefixes']) if f_master else pd.DataFrame(columns=['NIK','Nama','is_optional'])
        if 'is_optional' not in master.columns:
            master['is_optional'] = False

        # NIK wajib (selalu dihitung) + NIK opsional (hanya jika hadir/patroli)
        mandatory_niks = set(master.loc[~master['is_optional'], 'NIK'].tolist())
        optional_niks  = set(master.loc[master['is_optional'],  'NIK'].tolist())
        valid_niks     = mandatory_niks | optional_niks

        # ── Bangun nik_map otomatis dari NIK alternatif ──────────
        # alt_nik (A.) → canonical_nik (ABC.) agar absen match master
        auto_nik_map = {}
        if 'nik_alternatives' in master.columns:
            for _, row in master.iterrows():
                alts = row.get('nik_alternatives', [])
                if isinstance(alts, list):
                    for alt in alts:
                        auto_nik_map[alt] = row['NIK']
                    valid_niks.update(alts)
        # Gabungkan dengan nik_map manual dari config (config prioritas)
        combined_nik_map = {**auto_nik_map, **cfg.get('nik_map', {})}

        # Jika tidak ada NIK valid → tidak ada data
        absen = parse_absen(f_absen, valid_niks, tanggal, sistem, combined_nik_map)

        patroli = parse_patroli(f_p1, f_p2, valid_niks, sistem,
                                f1_alt=f_p1_alt, nik_map=combined_nik_map)
        stats   = hitung_stats(absen, patroli, sistem)
        # Simpan patroli raw untuk Tabel 3
        result['patroli_raw'] = patroli

        # ── Hitung total_anggota ──────────────────────────────────
        # Wajib: selalu dihitung dari master (meski tidak hadir)
        # Opsional: hanya dihitung jika NIK-nya muncul di absen ATAU patroli
        niks_in_absen   = set(absen['NIK'].tolist()) if not absen.empty else set()
        niks_in_patroli = {nik for nik, d in patroli.items()
                           if any(d.get(k, False) for k in ['patroli_pagi','patroli_siang','patroli_malam'])}
        niks_aktif_opsional = optional_niks & (niks_in_absen | niks_in_patroli)

        total_wajib    = len(mandatory_niks)
        total_opsional = len(niks_aktif_opsional)
        total_master   = total_wajib + total_opsional
        niks_bertugas  = (set(stats['shift_pagi']['niks']) |
                          set(stats['shift_siang']['niks']) |
                          set(stats['shift_malam']['niks']))
        libur          = max(0, total_master - len(niks_bertugas))

        print(f"    [INFO] JML ANGGOTA: {total_master} "
              f"(wajib={total_wajib}, opsional hadir={total_opsional})")

        pesan_ok = 'Berhasil diproses'
        if f_master is None:
            pesan_ok = 'Berhasil, tapi file master tidak ditemukan (input/master/) — hasil kosong'
        elif master.empty:
            pesan_ok = 'Berhasil, tapi master 0 anggota valid — cek isi file master'

        result.update({
            'status': 'OK', 'pesan': pesan_ok,
            'total_anggota': total_master, 'libur': libur,
            **stats,
            'master': master.to_dict('records') if not master.empty else [],
            'absen_detail': absen.to_dict('records') if not absen.empty else [],
        })


        # Buat Excel output (hanya jika bukan dipanggil dari mingguan/bulanan)
        if not skip_excel:
            out_dir = OUTPUT_DIR / 'harian' / tanggal[:7] / tanggal
            out_dir.mkdir(parents=True, exist_ok=True)
            tgl_str = tanggal.replace('-','')
            out_path = out_dir / f"REKAP_{kode.upper()}_{tgl_str}.xlsx"
            buat_excel_lokasi(result, tanggal, str(out_path))
            result['output'] = str(out_path)

    except Exception as e:
        import traceback
        result['status']  = 'ERROR'
        result['pesan']   = str(e)
        result['traceback'] = traceback.format_exc()

    return result


def proses_semua_lokasi(tanggal):
    """Proses semua 9 lokasi untuk 1 tanggal."""
    results = []
    for cfg in LOKASI_CONFIG:
        print(f"  → Memproses {cfg['nama']}...")
        r = proses_lokasi(cfg, tanggal)
        results.append(r)

    # Buat rekap gabungan
    ok_results = [r for r in results if r['status'] == 'OK']
    if ok_results:
        out_dir  = OUTPUT_DIR / 'harian' / tanggal[:7] / tanggal
        out_dir.mkdir(parents=True, exist_ok=True)
        tgl_str  = tanggal.replace('-','')
        out_path = out_dir / f"REKAP_GABUNGAN_SEMUA_LOKASI_{tgl_str}.xlsx"
        buat_excel_gabungan(ok_results, tanggal, str(out_path))

    return results


def _build_start_date_map():
    """Bangun dict {NIK: 'YYYY-MM-DD'} dari kolom TanggalMulai semua master."""
    result = {}
    for cfg in LOKASI_CONFIG:
        f_m = find_master(cfg['kode'])
        if not f_m:
            continue
        mdf = load_master(f_m, cfg['nik_prefixes'])
        if 'TanggalMulai' not in mdf.columns:
            continue
        for _, row in mdf.iterrows():
            td = row.get('TanggalMulai')
            if td and str(td) not in ('nan', 'NaT', 'None', ''):
                result[row['NIK']] = str(td)
    return result


def _tabel3_sheet(wb, bermasalah_list, label='TABEL 3', ket_map=None, ket_def=None):
    """
    Buat sheet Tabel 3 di workbook wb — RINGKASAN per anggota.
    bermasalah_list: list of dict {tanggal, lokasi, nik, nama, shift, alasan}

    Tampilan: 1 baris per anggota, berisi jumlah kejadian tidak patroli
    dan tidak check-out selama periode. Contoh: Dedy Amrilah — 3x tidak patroli.

    ket_map: {(nik, tanggal): keterangan manual}; ket_def: {LOKASI: keterangan default}.
    Bila None, dibaca dari CSV input.
    """
    if ket_map is None: ket_map = load_keterangan()
    if ket_def is None: ket_def = load_keterangan_default_lokasi()

    ws = wb.create_sheet(title=label[:31])  # Excel max 31 karakter
    ws.sheet_view.showGridLines = False

    # Lebar kolom: NO | NAMA | NIK | LOKASI | TDK PATROLI | TDK CHECK-OUT | TOTAL | KETERANGAN
    for c, w in [(1,5),(2,34),(3,16),(4,24),(5,16),(6,16),(7,12),(8,34)]:
        ws.column_dimensions[get_column_letter(c)].width = w

    XL_T3H  = 'C55A11'
    XL_T3R  = 'FCE4D6'
    XL_T3R2 = 'FAD7C3'

    # Judul
    r = 1
    ws.row_dimensions[r].height = 22
    _mc(ws, r, 1, r, 8, f'TABEL 3 — RINGKASAN ANGGOTA BERMASALAH  ({label})',
        bold=True, sz=11, bg=XL_NAVY, fc='FFFFFF', ha='left')
    T_START = r; r += 1

    # Subjudul keterangan
    ws.row_dimensions[r].height = 15
    _mc(ws, r, 1, r, 8,
        'Menampilkan jumlah kejadian per anggota selama periode — diurutkan dari yang terbanyak',
        bold=False, sz=9, bg='F2F2F2', fc='666666', ha='left')
    r += 1

    # Header
    ws.row_dimensions[r].height = 20
    headers = ['NO', 'NAMA ANGGOTA', 'NIK', 'LOKASI',
               'TIDAK PATROLI', 'TIDAK CHECK-OUT', 'TOTAL', 'KETERANGAN']
    for j, h in enumerate(headers, 1):
        _sc(ws.cell(r, j), h, bold=True, bg=XL_T3H, fc='FFFFFF', wrap=True)
    r += 1

    if not bermasalah_list:
        ws.row_dimensions[r].height = 18
        _mc(ws, r, 1, r, 8, 'Tidak ada anggota bermasalah pada periode ini',
            bold=True, sz=10, bg=XL_GREEN, fc='375623')
        _outline_table(ws, T_START, r, 1, 8, color=XL_T3H)
        return

    # ── Agregasi: hitung per orang ───────────────────────────────
    rekap = {}  # key: (nik, nama, lokasi)
    for a in bermasalah_list:
        key = (a['nik'], a['nama'], a['lokasi'])
        if key not in rekap:
            rekap[key] = {'tidak_patroli': 0, 'tidak_checkout': 0, 'kets': set()}
        alasan = a['alasan']
        if 'Patroli' in alasan:
            rekap[key]['tidak_patroli'] += 1
        if 'Check-Out' in alasan:
            rekap[key]['tidak_checkout'] += 1
        k = ket_map.get((a['nik'], a.get('tanggal', '')), '')
        if k:
            rekap[key]['kets'].add(k)

    # Urutkan: total terbanyak dulu, lalu lokasi, lalu nama
    sorted_rekap = sorted(
        rekap.items(),
        key=lambda x: (-(x[1]['tidak_patroli'] + x[1]['tidak_checkout']),
                       x[0][2], x[0][1])
    )

    for no, ((nik, nama, lokasi), cnt) in enumerate(sorted_rekap, 1):
        ws.row_dimensions[r].height = 19
        bg_row   = XL_T3R if no % 2 == 1 else XL_T3R2
        n_pat    = cnt['tidak_patroli']
        n_co     = cnt['tidak_checkout']
        total    = n_pat + n_co

        _sc(ws.cell(r, 1), no,     bg=bg_row)
        _sc(ws.cell(r, 2), nama,   bg=bg_row, ha='left', bold=True)
        _sc(ws.cell(r, 3), nik,    bg=bg_row)
        _sc(ws.cell(r, 4), lokasi, bg=bg_row, ha='left')

        # Tidak Patroli — oranye jika ada
        pat_bg = XL_T3H if n_pat > 0 else bg_row
        pat_fc = 'FFFFFF' if n_pat > 0 else '888888'
        _sc(ws.cell(r, 5),
            f'{n_pat}x tidak patroli' if n_pat > 0 else '-',
            bg=pat_bg, fc=pat_fc, bold=(n_pat > 0))

        # Tidak Check-Out — merah jika ada
        co_bg = 'C00000' if n_co > 0 else bg_row
        co_fc = 'FFFFFF' if n_co > 0 else '888888'
        _sc(ws.cell(r, 6),
            f'{n_co}x tidak check-out' if n_co > 0 else '-',
            bg=co_bg, fc=co_fc, bold=(n_co > 0))

        # Total
        tot_bg = 'FF4444' if total >= 5 else XL_YELLOW if total >= 3 else bg_row
        tot_fc = 'FFFFFF' if total >= 5 else '1F1F1F'
        _sc(ws.cell(r, 7), f'{total}x', bg=tot_bg, fc=tot_fc, bold=True)

        # Keterangan: manual (gabungan unik) → fallback default lokasi
        ket = '; '.join(sorted(cnt['kets'])) or ket_def.get(str(lokasi).upper(), '') or '-'
        _sc(ws.cell(r, 8), ket, bg=bg_row, ha='left', wrap=True, sz=9)

        r += 1

    _outline_table(ws, T_START, r - 1, 1, 8, color=XL_T3H)


def proses_mingguan(tgl_dari, tgl_sampai):
    """Proses rekap mingguan — agregasi dari proses_lokasi() per hari."""
    dari   = datetime.strptime(tgl_dari,   '%Y-%m-%d')
    sampai = datetime.strptime(tgl_sampai, '%Y-%m-%d')
    dates  = [(dari + timedelta(days=i)).strftime('%Y-%m-%d')
              for i in range((sampai - dari).days + 1)]

    start_date_map = _build_start_date_map()
    summary        = []
    bermasalah_all = []

    for cfg in LOKASI_CONFIG:
        row = {
            'nama': cfg['nama'], 'hari': {},
            'total_jml': 0, 'total_ci': 0, 'total_co': 0, 'total_pt': 0,
        }
        for d in dates:
            r = proses_lokasi(cfg, d, skip_excel=True)
            if r['status'] == 'OK':
                jml_hari = r['total_shift']
                row['hari'][d] = {
                    'jml': jml_hari,
                    'ci':  r['total_cekin'],
                    'co':  r['total_cekout'],
                    'pt':  r['total_patroli'],
                }
                row['total_jml'] += jml_hari
                row['total_ci']  += r['total_cekin']
                row['total_co']  += r['total_cekout']
                row['total_pt']  += r['total_patroli']
                # Kumpulkan bermasalah untuk Tabel 3
                for sk in ['shift_pagi', 'shift_siang', 'shift_malam']:
                    for a in r.get(sk, {}).get('bermasalah', []):
                        mulai = start_date_map.get(a['nik'])
                        if mulai and d < mulai:
                            continue
                        bermasalah_all.append({
                            'tanggal': d, 'lokasi': cfg['nama'],
                            'nik': a['nik'], 'nama': a['nama'],
                            'shift': a['shift'], 'alasan': a['alasan'],
                        })
            else:
                row['hari'][d] = {'jml': 0, 'ci': 0, 'co': 0, 'pt': 0}
        t = row['total_jml']
        row['pct_ci'] = row['total_ci']/t if t else 0.0
        row['pct_co'] = row['total_co']/t if t else 0.0
        row['pct_pt'] = row['total_pt']/t if t else 0.0
        summary.append(row)

    out_path = OUTPUT_DIR / 'mingguan' / f"REKAP_MINGGUAN_{tgl_dari.replace('-','')}_{tgl_sampai.replace('-','')}.xlsx"
    buat_excel_mingguan(summary, dates, tgl_dari, tgl_sampai, str(out_path), bermasalah_all)
    return {'dates': dates, 'summary': summary, 'output': str(out_path)}


def proses_bulanan(tahun, bulan):
    """Proses rekap bulanan — agregasi dari proses_lokasi() per hari."""
    import calendar
    _, n_days = calendar.monthrange(tahun, bulan)
    dates = [f"{tahun}-{bulan:02d}-{d:02d}" for d in range(1, n_days+1)]

    start_date_map = _build_start_date_map()
    summary        = []
    bermasalah_all = []

    for cfg in LOKASI_CONFIG:
        row = {
            'nama': cfg['nama'], 'hari': {},
            'total_jml': 0, 'total_ci': 0, 'total_co': 0, 'total_pt': 0,
        }
        for d in dates:
            r = proses_lokasi(cfg, d, skip_excel=True)
            if r['status'] == 'OK':
                jml_hari = r['total_shift']
                row['hari'][d] = {
                    'jml': jml_hari,
                    'ci':  r['total_cekin'],
                    'co':  r['total_cekout'],
                    'pt':  r['total_patroli'],
                }
                row['total_jml'] += jml_hari
                row['total_ci']  += r['total_cekin']
                row['total_co']  += r['total_cekout']
                row['total_pt']  += r['total_patroli']
                # Kumpulkan bermasalah untuk Tabel 3
                for sk in ['shift_pagi', 'shift_siang', 'shift_malam']:
                    for a in r.get(sk, {}).get('bermasalah', []):
                        mulai = start_date_map.get(a['nik'])
                        if mulai and d < mulai:
                            continue
                        bermasalah_all.append({
                            'tanggal': d, 'lokasi': cfg['nama'],
                            'nik': a['nik'], 'nama': a['nama'],
                            'shift': a['shift'], 'alasan': a['alasan'],
                        })
            else:
                row['hari'][d] = {'jml': 0, 'ci': 0, 'co': 0, 'pt': 0}
        t = row['total_jml']
        row['pct_ci'] = row['total_ci']/t if t else 0.0
        row['pct_co'] = row['total_co']/t if t else 0.0
        row['pct_pt'] = row['total_pt']/t if t else 0.0
        summary.append(row)

    out_path = OUTPUT_DIR / 'bulanan' / f"REKAP_BULANAN_{MONTHS_ID[bulan].upper()}_{tahun}.xlsx"
    buat_excel_bulanan(summary, dates, tahun, bulan, str(out_path), bermasalah_all)
    return {'summary': summary, 'output': str(out_path)}


# ── EXCEL BUILDER ────────────────────────────────────────────────

XL_FONT  = 'Aptos Display'
XL_NAVY  = '1F3864'   # header utama
XL_BLUE  = '2E75B6'   # header tabel
XL_PAGI_H= 'DEEAF1'   # sub-header pagi
XL_SIANG_H='E2EFDA'   # sub-header siang
XL_MALAM_H='EAE0F0'   # sub-header malam
XL_PAGI_R= 'F2F8FC'   # data pagi
XL_SIANG_R='F4FAF2'   # data siang
XL_MALAM_R='F7F3FB'   # data malam
XL_ALT   = 'F5F5F5'   # baris selang-seling
XL_TOTAL = 'D6E4F0'   # baris total
XL_SEP   = 'D6DCE4'   # separator antar tabel
XL_WHITE = 'FFFFFF'
XL_T3H   = 'C55A11'   # header tabel 3
XL_T3R   = 'FCE4D6'   # data tabel 3
XL_T3R2  = 'FAD7C3'   # data tabel 3 selang-seling
# % conditional
XL_GREEN = 'C6EFCE'
XL_YELLOW= 'FFEB9C'
XL_RED   = 'FFC7CE'


def _pct_color(val):
    """Warna kondisional untuk sel persentase (terima float 0-1 atau string %)."""
    try:
        n = float(str(val).replace('%','').replace(',','.'))
        if n > 1: n /= 100
        return XL_GREEN if n >= 0.95 else XL_YELLOW if n >= 0.80 else XL_RED
    except: return XL_YELLOW

def _xl_thin(): return Side(style='thin', color='CCCCCC')
def _xl_thin_border():
    s = _xl_thin()
    return Border(left=s, right=s, top=s, bottom=s)

def _outline_table(ws, r1, r2, c1, c2, color='1F3864'):
    """Border medium mengelilingi seluruh area tabel, thin di dalam."""
    med  = Side(style='medium', color=color)
    thin = _xl_thin()
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            l = med  if cell.column == c1 else thin
            r = med  if cell.column == c2 else thin
            t = med  if cell.row    == r1 else thin
            b = med  if cell.row    == r2 else thin
            cell.border = Border(left=l, right=r, top=t, bottom=b)

def _sep_row(ws, row, max_col):
    """Baris pemisah abu-abu tipis antar tabel."""
    ws.row_dimensions[row].height = 7
    ws.merge_cells(f'A{row}:{get_column_letter(max_col)}{row}')
    ws[f'A{row}'].fill   = PatternFill('solid', fgColor=XL_SEP)
    ws[f'A{row}'].border = Border()

def _sc(cell, val=None, bold=False, sz=10, bg=None, fc='1F1F1F', ha='center', wrap=False, fmt=None):
    if val is not None: cell.value = val
    cell.font      = Font(name=XL_FONT, bold=bold, size=sz, color=fc)
    cell.alignment = Alignment(horizontal=ha, vertical='center', wrap_text=wrap)
    if bg: cell.fill = PatternFill('solid', fgColor=bg)
    cell.border = _xl_thin_border()
    if fmt: cell.number_format = fmt

def _mc(ws, r1, c1, r2, c2, val=None, bold=False, sz=10, bg=None, fc='1F1F1F', ha='center', wrap=False):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    tl  = ws.cell(r1, c1)
    bdr = _xl_thin_border()
    if val is not None: tl.value = val
    tl.font      = Font(name=XL_FONT, bold=bold, size=sz, color=fc)
    tl.alignment = Alignment(horizontal=ha, vertical='center', wrap_text=wrap)
    if bg:
        f = PatternFill('solid', fgColor=bg)
        for row in ws.iter_rows(r1, r2, c1, c2):
            for cell in row:
                cell.fill   = f
                cell.border = bdr
    return tl

def _tabel1_gabungan(ws, results, row_start, tgl_display):
    """Tabel 1 — Jumlah shift/cek-in/cek-out/patroli per lokasi."""
    r = row_start
    cw = lambda c,w: setattr(ws.column_dimensions[get_column_letter(c)], 'width', w)
    for i,w in enumerate([5,32,11,12,12,12, 11,12,12,12, 11,12,12,12, 12],1): cw(i,w)

    ws.row_dimensions[r].height = 28
    _mc(ws,r,1,r,15,'REKAP ABSENSI & PATROLI HARIAN — SEMUA LOKASI',
        bold=True,sz=14,bg=XL_NAVY,fc='FFFFFF')
    T1_START = r; r+=1

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,9,'TABEL 1 — JUMLAH SHIFT, CEK-IN, CEK-OUT & PATROLI PER LOKASI',
        bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')
    _mc(ws,r,10,r,15,f'Tanggal: {tgl_display}',bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='right')
    r+=1

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r+1,1,'NO',         bold=True,bg=XL_NAVY,fc='FFFFFF')
    _mc(ws,r,2,r+1,2,'NAMA LOKASI',bold=True,bg=XL_NAVY,fc='FFFFFF')
    _mc(ws,r,3,r,6, 'SHIFT PAGI',  bold=True,bg=XL_PAGI_H)
    _mc(ws,r,7,r,10,'SHIFT SIANG', bold=True,bg=XL_SIANG_H)
    _mc(ws,r,11,r,14,'SHIFT MALAM',bold=True,bg=XL_MALAM_H)
    _mc(ws,r,15,r+1,15,'TOTAL',    bold=True,bg=XL_BLUE,fc='FFFFFF',wrap=True)
    r+=1

    ws.row_dimensions[r].height = 18
    for base,bg in [(3,XL_PAGI_H),(7,XL_SIANG_H),(11,XL_MALAM_H)]:
        for j,s in enumerate(['JML','CEK-IN','CEK-OUT','PATROLI']):
            _sc(ws.cell(r,base+j),s,bold=True,bg=bg,wrap=True)
    r+=1

    data_start = r
    lokasi_rows = []
    for idx,res in enumerate(results,1):
        ws.row_dimensions[r].height = 19
        sp = res.get('shift_pagi',{}); ss = res.get('shift_siang',{})
        sm = res.get('shift_malam',{})
        is2 = res['sistem_shift'] == '2_SHIFT'
        row_alt = XL_ALT if idx % 2 == 0 else XL_WHITE
        lokasi_rows.append(r)
        _sc(ws.cell(r,1),idx,bg=row_alt)
        _sc(ws.cell(r,2),res['nama'],ha='left',bold=True,bg=row_alt)
        for j,v in enumerate([sp.get('jml',0),sp.get('cekin',0),sp.get('cekout',0),sp.get('patroli',0)]):
            _sc(ws.cell(r,3+j),v,bg=XL_PAGI_R,fmt='#,##0;-#,##0;"-"')
        for j,v in enumerate(['—','—','—','—'] if is2 else
                              [ss.get('jml',0),ss.get('cekin',0),ss.get('cekout',0),ss.get('patroli',0)]):
            _sc(ws.cell(r,7+j),v,bg=XL_SIANG_R,fmt='#,##0;-#,##0;"-"' if not is2 else None)
        for j,v in enumerate([sm.get('jml',0),sm.get('cekin',0),sm.get('cekout',0),sm.get('patroli',0)]):
            _sc(ws.cell(r,11+j),v,bg=XL_MALAM_R,fmt='#,##0;-#,##0;"-"')
        c = ws.cell(r,15)
        c.value = (f'=IF(ISNUMBER(C{r}),C{r},0)'
                   f'+IF(ISNUMBER(G{r}),G{r},0)'
                   f'+IF(ISNUMBER(K{r}),K{r},0)')
        c.font      = Font(name=XL_FONT, bold=True, size=10)
        c.fill      = PatternFill('solid', fgColor=XL_TOTAL)
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border    = _xl_thin_border()
        r+=1

    data_end = r - 1

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,2,'TOTAL',bold=True,bg=XL_BLUE,fc='FFFFFF')
    for col in range(3, 15):
        cl = get_column_letter(col)
        c  = ws.cell(r,col)
        c.value      = f'=SUMIF({cl}{data_start}:{cl}{data_end},"<>—")'
        c.font       = Font(name=XL_FONT, bold=True, size=10, color='FFFFFF')
        c.fill       = PatternFill('solid', fgColor=XL_BLUE)
        c.alignment  = Alignment(horizontal='center', vertical='center')
        c.border     = _xl_thin_border()
    ct = ws.cell(r,15)
    ct.value     = f'=SUM(O{data_start}:O{data_end})'
    ct.font      = Font(name=XL_FONT, bold=True, size=10, color='FFFFFF')
    ct.fill      = PatternFill('solid', fgColor=XL_BLUE)
    ct.alignment = Alignment(horizontal='center', vertical='center')
    ct.border    = _xl_thin_border()
    T1_END = r

    _outline_table(ws, T1_START, T1_END, 1, 15)
    return r+1, lokasi_rows, data_start, data_end


def _tabel2_persentase(ws, results, row_start, lokasi_rows=None):
    """Tabel 2 — Persentase cek-in, cek-out, patroli per lokasi."""
    _sep_row(ws, row_start, 15)
    r = row_start + 1
    T2_START = r

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,7,'TABEL 2 — PERSENTASE CEK-IN, CEK-OUT & PATROLI PER LOKASI',
        bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')
    r+=1

    ws.row_dimensions[r].height = 18
    for j,h in enumerate(['NO','NAMA LOKASI','JML ANGGOTA','LIBUR','% CEK-IN','% CEK-OUT','% PATROLI'],1):
        _sc(ws.cell(r,j),h,bold=True,bg=XL_NAVY,fc='FFFFFF')
    r+=1

    data_start2 = r
    for idx,res in enumerate(results,1):
        ws.row_dimensions[r].height = 19
        row_alt = XL_ALT if idx % 2 == 0 else XL_WHITE
        _sc(ws.cell(r,1),idx,bg=row_alt)
        _sc(ws.cell(r,2),res['nama'],ha='left',bold=True,bg=row_alt)
        angg  = res.get('total_anggota',0)
        libur = res.get('libur',0)
        _sc(ws.cell(r,3),angg, bg=row_alt)
        _sc(ws.cell(r,4),libur,bg=XL_TOTAL)

        if lokasi_rows and idx <= len(lokasi_rows):
            t1r   = lokasi_rows[idx-1]
            jml_f = f'O{t1r}'
            ci_f  = f'(D{t1r}+IF(ISNUMBER(H{t1r}),H{t1r},0)+L{t1r})'
            co_f  = f'(E{t1r}+IF(ISNUMBER(I{t1r}),I{t1r},0)+M{t1r})'
            pat_f = f'(F{t1r}+IF(ISNUMBER(J{t1r}),J{t1r},0)+N{t1r})'
            # Ambil nilai aktual untuk menentukan warna
            pci_val = res.get('pct_cekin','0%')
            pco_val = res.get('pct_cekout','0%')
            ppt_val = res.get('pct_patroli','0%')
            for col, num_f, pval in [(5,ci_f,pci_val),(6,co_f,pco_val),(7,pat_f,ppt_val)]:
                c = ws.cell(r,col)
                c.value         = f'=IF({jml_f}=0,0,{num_f}/{jml_f})'
                c.number_format = '0.00%'
                c.font          = Font(name=XL_FONT, bold=True, size=10)
                c.fill          = PatternFill('solid', fgColor=_pct_color(pval))
                c.alignment     = Alignment(horizontal='center', vertical='center')
                c.border        = _xl_thin_border()
        else:
            pci = res.get('pct_cekin','0%')
            pco = res.get('pct_cekout','0%')
            ppt = res.get('pct_patroli','0%')
            for j,v in enumerate([pci,pco,ppt],5):
                _sc(ws.cell(r,j),v,bg=_pct_color(v),bold=True,fmt='0.00%')
        r += 1

    data_end2 = r - 1

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,2,'TOTAL',bold=True,bg=XL_BLUE,fc='FFFFFF')
    for col in [3,4]:
        cl = get_column_letter(col)
        c  = ws.cell(r,col)
        c.value     = f'=SUM({cl}{data_start2}:{cl}{data_end2})'
        c.font      = Font(name=XL_FONT, bold=True, size=10, color='FFFFFF')
        c.fill      = PatternFill('solid', fgColor=XL_BLUE)
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border    = _xl_thin_border()
    for col in [5,6,7]:
        cl        = get_column_letter(col)
        c         = ws.cell(r,col)
        pct_range = f'{cl}{data_start2}:{cl}{data_end2}'
        jml_range = f'C{data_start2}:C{data_end2}'
        c.value         = (f'=IF(SUM({jml_range})=0,0,'
                           f'SUMPRODUCT({pct_range},{jml_range})/SUM({jml_range}))')
        c.number_format = '0.00%'
        c.font          = Font(name=XL_FONT, bold=True, size=10, color='FFFFFF')
        c.fill          = PatternFill('solid', fgColor=XL_BLUE)
        c.alignment     = Alignment(horizontal='center', vertical='center')
        c.border        = _xl_thin_border()

    _outline_table(ws, T2_START, r, 1, 7)
    return r+1


def _tabel3_tidak_patroli(ws, results, row_start, tanggal, ket_map=None, ket_def=None):
    """Tabel 3 — Anggota yang tidak checkout ATAU tidak patroli.
    ket_map: {(nik, tanggal): keterangan manual}; ket_def: {LOKASI: default}.
    Bila None, dibaca dari CSV input."""
    if ket_map is None: ket_map = load_keterangan()
    if ket_def is None: ket_def = load_keterangan_default_lokasi()

    _sep_row(ws, row_start, 15)
    r = row_start + 1
    T3_START = r

    # Lebar kolom 7-9 tidak diubah — kolom KETERANGAN memakai merge 3 kolom
    # agar tidak merusak lebar kolom Tabel 1 di sheet yang sama
    for c,w in [(1,5),(2,32),(3,16),(4,11),(5,28),(6,22)]:
        setattr(ws.column_dimensions[get_column_letter(c)], 'width', w)

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,9,'TABEL 3 — ANGGOTA TIDAK CHECK-OUT / TIDAK PATROLI',
        bold=True,sz=10,bg=XL_T3H,fc='FFFFFF',ha='left')
    r+=1

    ws.row_dimensions[r].height = 18
    for j,h in enumerate(['NO','NAMA ANGGOTA','NIK','SHIFT','ALASAN','LOKASI'],1):
        _sc(ws.cell(r,j),h,bold=True,bg=XL_T3H,fc='FFFFFF')
    _mc(ws,r,7,r,9,'KETERANGAN',bold=True,bg=XL_T3H,fc='FFFFFF')

    # Kumpulkan semua anggota bermasalah dari semua lokasi & shift
    semua_bermasalah = []
    for res in results:
        nama_lokasi = res.get('nama', '')
        for shift_key in ['shift_pagi', 'shift_siang', 'shift_malam']:
            s = res.get(shift_key, {})
            for anggota in s.get('bermasalah', []):
                semua_bermasalah.append({
                    'nama':    anggota['nama'],
                    'nik':     anggota['nik'],
                    'shift':   anggota['shift'],
                    'alasan':  anggota['alasan'],
                    'lokasi':  nama_lokasi,
                })

    r += 1
    if not semua_bermasalah:
        ws.row_dimensions[r].height = 19
        _mc(ws,r,1,r,9,'Semua anggota sudah Check-Out dan Patroli',
            bold=True,sz=10,bg=XL_GREEN,fc='375623')
        r += 1
    else:
        urutan = ['Tidak Check-Out', 'Tidak Check-Out & Tidak Patroli', 'Tidak Patroli']
        semua_bermasalah.sort(key=lambda x: (urutan.index(x['alasan']) if x['alasan'] in urutan else 99,
                                              x['lokasi'], x['shift'], x['nama']))
        for no, anggota in enumerate(semua_bermasalah, 1):
            ws.row_dimensions[r].height = 18
            alasan = anggota['alasan']
            bg_row = XL_T3R if no % 2 == 1 else XL_T3R2
            ket = (ket_map.get((anggota['nik'], tanggal), '')
                   or ket_def.get(str(anggota['lokasi']).upper(), '') or '-')
            _sc(ws.cell(r,1), no,                bg=bg_row)
            _sc(ws.cell(r,2), anggota['nama'],   bg=bg_row, ha='left', bold=True)
            _sc(ws.cell(r,3), anggota['nik'],    bg=bg_row)
            _sc(ws.cell(r,4), anggota['shift'],  bg=bg_row)
            _sc(ws.cell(r,5), alasan,            bg=bg_row, bold=True,
                fc='C00000' if 'Check-Out' in alasan else 'C55A11')
            _sc(ws.cell(r,6), anggota['lokasi'], bg=bg_row, ha='left')
            _mc(ws,r,7,r,9, ket, bg=bg_row, ha='left', wrap=True, sz=9)
            r += 1

    _outline_table(ws, T3_START, r-1, 1, 9, color='C55A11')
    return r


def buat_excel_lokasi(S, tanggal, out_path):
    """Buat Excel rekap 1 lokasi — format persis PDF."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'REKAP HARIAN'
    ws.sheet_view.showGridLines = False

    d_arr = tanggal.split('-')
    tgl_display = f"{d_arr[2]}-{d_arr[1]}-{d_arr[0]}"

    # Bungkus dalam list untuk pakai fungsi gabungan
    results = [S]
    r, lokasi_rows, _, _ = _tabel1_gabungan(ws, results, 1, tgl_display)
    r = _tabel2_persentase(ws, results, r, lokasi_rows)
    _tabel3_tidak_patroli(ws, results, r, tanggal)

    wb.save(out_path)


def buat_excel_gabungan(results, tanggal, out_path):
    """Buat Excel gabungan semua lokasi — format persis PDF (Tabel 1+2+3)."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'REKAP GABUNGAN'
    ws.sheet_view.showGridLines = False

    d_arr = tanggal.split('-')
    tgl_display = f"{d_arr[2]}-{d_arr[1]}-{d_arr[0]}"

    r, lokasi_rows, _, _ = _tabel1_gabungan(ws, results, 1, tgl_display)
    r = _tabel2_persentase(ws, results, r, lokasi_rows)
    _tabel3_tidak_patroli(ws, results, r, tanggal)

    wb.save(out_path)


def buat_excel_mingguan(summary, dates, tgl_dari, tgl_sampai, out_path, bermasalah_all=None):
    wb = Workbook()
    ws = wb.active; ws.title = 'REKAP MINGGUAN'
    ws.sheet_view.showGridLines = False

    n       = len(dates)
    day_lbl = [d.split('-')[2]+'/'+d.split('-')[1] for d in dates]
    last_col= 2 + n + 6

    # Lebar kolom
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 32
    for ci in range(3, 3+n):
        ws.column_dimensions[get_column_letter(ci)].width = 9
    for ci in range(3+n, 3+n+6):
        ws.column_dimensions[get_column_letter(ci)].width = 12

    ws.freeze_panes = 'C3'  # freeze NO+LOKASI dan baris header

    r = 1
    ws.row_dimensions[r].height = 28
    _mc(ws,r,1,r,last_col,'REKAP ABSENSI & PATROLI MINGGUAN — SEMUA LOKASI',
        bold=True,sz=14,bg=XL_NAVY,fc='FFFFFF')
    T_START = r; r+=1

    ws.row_dimensions[r].height = 20
    periode = f"{tgl_dari.split('-')[2]}-{tgl_dari.split('-')[1]}-{tgl_dari.split('-')[0]}  s/d  {tgl_sampai.split('-')[2]}-{tgl_sampai.split('-')[1]}-{tgl_sampai.split('-')[0]}"
    _mc(ws,r,1,r,last_col,f'Periode: {periode}',
        bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')
    r+=1

    ws.row_dimensions[r].height = 20
    _sc(ws.cell(r,1),'NO',    bold=True,bg=XL_NAVY,fc='FFFFFF')
    _sc(ws.cell(r,2),'LOKASI',bold=True,bg=XL_NAVY,fc='FFFFFF',ha='left')
    for di,lbl in enumerate(day_lbl):
        bg = XL_BLUE if di % 2 == 0 else '3A86C8'
        _sc(ws.cell(r,3+di),lbl,bold=True,bg=bg,fc='FFFFFF')
    for j,lbl in enumerate(['TTL CEK-IN','TTL CEK-OUT','TTL PATROLI','% CEK-IN','% CEK-OUT','% PATROLI']):
        _sc(ws.cell(r,3+n+j),lbl,bold=True,bg=XL_NAVY,fc='FFFFFF',wrap=True)
    DS = r; r+=1

    for idx,row in enumerate(summary,1):
        ws.row_dimensions[r].height = 19
        row_alt = XL_ALT if idx % 2 == 0 else XL_WHITE
        _sc(ws.cell(r,1),idx,bg=row_alt)
        _sc(ws.cell(r,2),row['nama'],ha='left',bold=True,bg=row_alt)
        for di,d in enumerate(dates):
            v = row['hari'].get(d,{}).get('ci',0)
            bg = XL_PAGI_R if di % 2 == 0 else XL_SIANG_R
            _sc(ws.cell(r,3+di), v if v else '-', bg=bg)
        _sc(ws.cell(r,3+n),  row['total_ci'], bold=True, bg=XL_TOTAL)
        _sc(ws.cell(r,3+n+1),row['total_co'], bold=True, bg=XL_TOTAL)
        _sc(ws.cell(r,3+n+2),row['total_pt'], bold=True, bg=XL_TOTAL)
        for j,pv in enumerate([row['pct_ci'],row['pct_co'],row['pct_pt']]):
            _sc(ws.cell(r,3+n+3+j),pv,bold=True,bg=_pct_color(pv),fmt='0.0%')
        r+=1

    DE = r-1
    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,2,'TOTAL',bold=True,bg=XL_BLUE,fc='FFFFFF')
    for di in range(n):
        cl = get_column_letter(3+di)
        c  = ws.cell(r,3+di)
        c.value     = f'=SUM({cl}{DS}:{cl}{DE})'
        c.font      = Font(name=XL_FONT,bold=True,size=10,color='FFFFFF')
        c.fill      = PatternFill('solid',fgColor=XL_BLUE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.border    = _xl_thin_border()
    for j in range(6):
        cl = get_column_letter(3+n+j)
        c  = ws.cell(r,3+n+j)
        c.value     = (f'=SUM({cl}{DS}:{cl}{DE})' if j < 3
                       else f'=AVERAGE({cl}{DS}:{cl}{DE})')
        c.number_format = '0.0%' if j >= 3 else 'General'
        c.font      = Font(name=XL_FONT,bold=True,size=10,color='FFFFFF')
        c.fill      = PatternFill('solid',fgColor=XL_BLUE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.border    = _xl_thin_border()

    _outline_table(ws, T_START, r, 1, last_col)
    if bermasalah_all is not None:
        periode_lbl = f"{tgl_dari.split('-')[2]}-{tgl_dari.split('-')[1]}-{tgl_dari.split('-')[0]} sd {tgl_sampai.split('-')[2]}-{tgl_sampai.split('-')[1]}-{tgl_sampai.split('-')[0]}"
        _tabel3_sheet(wb, bermasalah_all, label=f'TABEL 3 ({periode_lbl})')
    # Sheet kejadian
    kjd_list = load_kejadian(tgl_dari, tgl_sampai)
    _kejadian_sheet(wb, kjd_list, label='KEJADIAN')
    wb.save(out_path)


def buat_excel_bulanan(summary, dates, tahun, bulan, out_path, bermasalah_all=None):
    wb = Workbook()
    ws = wb.active; ws.title = 'REKAP BULANAN'
    ws.sheet_view.showGridLines = False

    n        = len(dates)
    day_lbl  = [d.split('-')[2] for d in dates]
    last_col = 2 + n + 6
    bln_nama = MONTHS_ID[bulan]

    # Lebar kolom
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 32
    for ci in range(3, 3+n):
        ws.column_dimensions[get_column_letter(ci)].width = 5
    for ci in range(3+n, 3+n+6):
        ws.column_dimensions[get_column_letter(ci)].width = 11

    ws.freeze_panes = 'C3'

    r = 1
    ws.row_dimensions[r].height = 28
    _mc(ws,r,1,r,last_col,'REKAP ABSENSI & PATROLI BULANAN — SEMUA LOKASI',
        bold=True,sz=14,bg=XL_NAVY,fc='FFFFFF')
    T_START = r; r+=1

    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,last_col,f'Periode: {bln_nama} {tahun}',
        bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')
    r+=1

    ws.row_dimensions[r].height = 20
    _sc(ws.cell(r,1),'NO',    bold=True,bg=XL_NAVY,fc='FFFFFF')
    _sc(ws.cell(r,2),'LOKASI',bold=True,bg=XL_NAVY,fc='FFFFFF',ha='left')
    for di,lbl in enumerate(day_lbl):
        bg = XL_BLUE if di % 2 == 0 else '3A86C8'
        _sc(ws.cell(r,3+di),lbl,bold=True,bg=bg,fc='FFFFFF')
    for j,lbl in enumerate(['TTL CEK-IN','TTL CEK-OUT','TTL PATROLI','% CEK-IN','% CEK-OUT','% PATROLI']):
        _sc(ws.cell(r,3+n+j),lbl,bold=True,bg=XL_NAVY,fc='FFFFFF',wrap=True)
    DS = r; r+=1

    for idx,row in enumerate(summary,1):
        ws.row_dimensions[r].height = 19
        row_alt = XL_ALT if idx % 2 == 0 else XL_WHITE
        _sc(ws.cell(r,1),idx,bg=row_alt)
        _sc(ws.cell(r,2),row['nama'],ha='left',bold=True,bg=row_alt)
        for di,d in enumerate(dates):
            ci = row['hari'].get(d,{}).get('ci',0)
            bg = XL_PAGI_R if di % 2 == 0 else XL_SIANG_R
            _sc(ws.cell(r,3+di), ci if ci else '-', bg=bg)
        _sc(ws.cell(r,3+n),  row['total_ci'], bold=True, bg=XL_TOTAL)
        _sc(ws.cell(r,3+n+1),row['total_co'], bold=True, bg=XL_TOTAL)
        _sc(ws.cell(r,3+n+2),row['total_pt'], bold=True, bg=XL_TOTAL)
        for j,pv in enumerate([row['pct_ci'],row['pct_co'],row['pct_pt']]):
            _sc(ws.cell(r,3+n+3+j),pv,bold=True,bg=_pct_color(pv),fmt='0.0%')
        r+=1

    DE = r-1
    ws.row_dimensions[r].height = 20
    _mc(ws,r,1,r,2,'TOTAL',bold=True,bg=XL_BLUE,fc='FFFFFF')
    for di in range(n):
        cl = get_column_letter(3+di)
        c  = ws.cell(r,3+di)
        c.value     = f'=SUM({cl}{DS}:{cl}{DE})'
        c.font      = Font(name=XL_FONT,bold=True,size=10,color='FFFFFF')
        c.fill      = PatternFill('solid',fgColor=XL_BLUE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.border    = _xl_thin_border()
    for j in range(6):
        cl = get_column_letter(3+n+j)
        c  = ws.cell(r,3+n+j)
        c.value     = (f'=SUM({cl}{DS}:{cl}{DE})' if j < 3
                       else f'=AVERAGE({cl}{DS}:{cl}{DE})')
        c.number_format = '0.0%' if j >= 3 else 'General'
        c.font      = Font(name=XL_FONT,bold=True,size=10,color='FFFFFF')
        c.fill      = PatternFill('solid',fgColor=XL_BLUE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.border    = _xl_thin_border()

    _outline_table(ws, T_START, r, 1, last_col)
    if bermasalah_all is not None:
        _tabel3_sheet(wb, bermasalah_all, label=f'TABEL 3 ({bln_nama} {tahun})')
    # Sheet kejadian
    import calendar as _cal
    _, n_days = _cal.monthrange(tahun, bulan)
    tgl_dari_bln  = f'{tahun}-{bulan:02d}-01'
    tgl_sampai_bln= f'{tahun}-{bulan:02d}-{n_days:02d}'
    kjd_list = load_kejadian(tgl_dari_bln, tgl_sampai_bln)
    _kejadian_sheet(wb, kjd_list, label=f'KEJADIAN {MONTHS_ID[bulan][:3].upper()} {tahun}')
    wb.save(out_path)


# ── API HELPERS ──────────────────────────────────────────────────

def buat_rekap_tidak_patroli(tgl_dari, tgl_sampai):
    """Hasilkan Excel daftar anggota tidak patroli/tidak checkout dalam rentang tanggal."""
    from collections import defaultdict

    d0 = datetime.strptime(tgl_dari,  '%Y-%m-%d').date()
    d1 = datetime.strptime(tgl_sampai,'%Y-%m-%d').date()
    dates = []
    cur = d0
    while cur <= d1:
        dates.append(str(cur))
        cur += timedelta(days=1)

    # rekap per lokasi: {nama_lokasi: {(nik,nama): {...}}}
    rekap_per_lokasi = {cfg['nama']: defaultdict(
        lambda: {'count':0,'hari':[],'alasan_set':set(),'kets':set()}
    ) for cfg in LOKASI_CONFIG}

    # ── Bangun map TanggalMulai dari semua file master ────────────
    start_date_map = _build_start_date_map()

    # Keterangan manual per (NIK, tanggal) + default per lokasi → kolom KETERANGAN
    ket_map = load_keterangan()
    ket_def = load_keterangan_default_lokasi()

    for tanggal in dates:
        dd = tanggal[8:]
        bulan = tanggal[:7]
        folder = INPUT_DIR / 'harian' / bulan / tanggal
        if not folder.exists():
            folder = INPUT_DIR / 'harian' / tanggal
        if not folder.exists():
            continue
        for cfg in LOKASI_CONFIG:
            res = proses_lokasi(cfg, tanggal, skip_excel=True)
            if res['status'] != 'OK':
                continue
            for shift_key in ['shift_pagi','shift_siang','shift_malam']:
                s = res.get(shift_key, {})
                for a in s.get('bermasalah', []):
                    # Skip anggota yang belum aktif pada tanggal ini
                    mulai = start_date_map.get(a['nik'])
                    if mulai and tanggal < mulai:
                        continue
                    key = (a['nik'], a['nama'])
                    rekap_per_lokasi[cfg['nama']][key]['count'] += 1
                    rekap_per_lokasi[cfg['nama']][key]['hari'].append(dd)
                    rekap_per_lokasi[cfg['nama']][key]['alasan_set'].add(a['alasan'])
                    k = ket_map.get((a['nik'], tanggal), '')
                    if k:
                        rekap_per_lokasi[cfg['nama']][key]['kets'].add(k)

    total_bermasalah = sum(len(v) for v in rekap_per_lokasi.values())

    # ── Buat Excel ───────────────────────────────────────────────
    XL_NAVY  = '1F3864'; XL_BLUE = '2E75B6'
    RED_H    = 'C00000'; RED_R   = 'FFDAD9'; RED_R2  = 'FFC7CE'
    ORG_H    = 'C55A11'; ORG_R   = 'FCE4D6'; ORG_R2  = 'FAD7C3'

    def _f(c): return PatternFill('solid', fgColor=c)
    def _t():
        s = Side(style='thin', color='BBBBBB')
        return Border(left=s,right=s,top=s,bottom=s)
    def _outline(ws, r1,r2,c1,c2,color=XL_NAVY):
        med=Side(style='medium',color=color); thn=Side(style='thin',color='BBBBBB')
        for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
            for cell in row:
                l=med if cell.column==c1 else thn; r_=med if cell.column==c2 else thn
                t=med if cell.row==r1 else thn;    b=med if cell.row==r2 else thn
                cell.border=Border(left=l,right=r_,top=t,bottom=b)
    def sc(cell,val=None,bold=False,sz=10,fc='1F1F1F',bg=None,ha='center',fmt=None):
        if val is not None: cell.value=val
        cell.font=Font(name=XL_FONT,bold=bold,size=sz,color=fc)
        cell.alignment=Alignment(horizontal=ha,vertical='center',wrap_text=True)
        if bg: cell.fill=_f(bg)
        cell.border=_t()
        if fmt: cell.number_format=fmt
    def mc(ws,r1,c1,r2,c2,val=None,bold=False,sz=10,bg=None,fc='1F1F1F',ha='center'):
        ws.merge_cells(start_row=r1,start_column=c1,end_row=r2,end_column=c2)
        cell=ws.cell(r1,c1)
        if val is not None: cell.value=val
        cell.font=Font(name=XL_FONT,bold=bold,size=sz,color=fc)
        cell.alignment=Alignment(horizontal=ha,vertical='center',wrap_text=True)
        if bg: cell.fill=_f(bg)
        cell.border=_t()

    wb = Workbook()
    ws = wb.active; ws.title='TIDAK PATROLI'
    ws.sheet_view.showGridLines = False

    bln_dari   = tgl_dari[5:7]+'-'+tgl_dari[:4]
    bln_sampai = tgl_sampai[5:7]+'-'+tgl_sampai[:4]
    periode    = (f'{int(tgl_dari[8:])}–{int(tgl_sampai[8:])} {MONTHS_ID[int(tgl_dari[5:7])]} {tgl_dari[:4]}'
                  if tgl_dari[:7]==tgl_sampai[:7]
                  else f'{tgl_dari} s.d. {tgl_sampai}')

    for col,w in [(1,5),(2,35),(3,18),(4,24),(5,9),(6,28),(7,30)]:
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 28
    mc(ws,1,1,1,7,
       f'REKAP ANGGOTA TIDAK PATROLI / TIDAK CHECK-OUT  —  {periode}',
       bold=True,sz=12,bg=XL_NAVY,fc='FFFFFF')

    ws.row_dimensions[2].height = 18
    mc(ws,2,1,2,7,
       f'Total anggota bermasalah: {total_bermasalah} orang  |  Dikelompokkan per lokasi, diurutkan dari yang paling sering',
       bold=False,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')

    # Header kolom (baris 3) — tanpa kolom LOKASI karena sudah dikelompokkan
    ws.row_dimensions[3].height = 20
    for j,(lbl,ha) in enumerate([
        ('NO','center'),('NAMA ANGGOTA','left'),('NIK','center'),
        ('ALASAN','center'),('FREK.','center'),('TANGGAL','center'),
        ('KETERANGAN','left')
    ],1):
        sc(ws.cell(3,j),lbl,bold=True,bg=XL_NAVY,fc='FFFFFF',ha=ha)

    r = 4
    no_global = 1
    ada_data  = False

    for cfg in LOKASI_CONFIG:
        nama_lokasi = cfg['nama']
        anggota_dict = rekap_per_lokasi[nama_lokasi]
        if not anggota_dict:
            continue
        ada_data = True

        # Baris sub-header lokasi
        ws.row_dimensions[r].height = 18
        mc(ws,r,1,r,7, f'  {nama_lokasi}',
           bold=True,sz=10,bg=XL_BLUE,fc='FFFFFF',ha='left')
        r += 1

        # Urutkan: frekuensi tertinggi dulu
        anggota_sorted = sorted(anggota_dict.items(), key=lambda x: x[1]['count'], reverse=True)

        for idx,((nik,nama),info) in enumerate(anggota_sorted,1):
            ws.row_dimensions[r].height = 18
            alasan = ' & '.join(sorted(info['alasan_set']))
            tgl    = ', '.join(sorted(set(info['hari'])))
            if 'Check-Out' in alasan:
                bg = RED_R if idx%2==1 else RED_R2; hc = RED_H
            else:
                bg = ORG_R if idx%2==1 else ORG_R2; hc = ORG_H
            ket = ('; '.join(sorted(info['kets']))
                   or ket_def.get(str(nama_lokasi).upper(), '') or '-')
            sc(ws.cell(r,1), no_global, bg=bg)
            sc(ws.cell(r,2), nama,      bg=bg, ha='left', bold=True)
            sc(ws.cell(r,3), nik,       bg=bg)
            sc(ws.cell(r,4), alasan,    bg=bg, bold=True, fc=hc)
            sc(ws.cell(r,5), info['count'], bg=bg, bold=True, fc=hc)
            sc(ws.cell(r,6), tgl,       bg=bg)
            sc(ws.cell(r,7), ket,       bg=bg, ha='left', sz=9)
            r += 1
            no_global += 1

    if not ada_data:
        ws.row_dimensions[r].height = 20
        mc(ws,r,1,r,7,'Semua anggota sudah Check-Out dan Patroli dalam periode ini',
           bold=True,sz=10,bg='C6EFCE',fc='375623')
        r += 1

    _outline(ws,1,r-1,1,7,color=XL_NAVY)

    tgl_str  = tgl_dari.replace('-','')+'_'+tgl_sampai.replace('-','')
    out_path = OUTPUT_DIR / f'REKAP_TIDAK_PATROLI_{tgl_str}.xlsx'
    wb.save(str(out_path))
    return {'total': total_bermasalah, 'output': str(out_path)}


# ── KEJADIAN ─────────────────────────────────────────────────────

KEJADIAN_FILE = INPUT_DIR / 'kejadian.csv'
KEJADIAN_FIELDS = ['id','tanggal','jam','lokasi','jenis_kejadian',
                   'deskripsi','jumlah_pelaku','barang_bukti',
                   'tindakan','nama_penemu']

JENIS_KEJADIAN_LIST = [
    'Pencurian Sawit', 'Pencurian Aset', 'Pencurian Lainnya',
    'Pelanggaran Ketertiban', 'Kebakaran', 'Kecelakaan Kerja',
    'Tindak Kekerasan', 'Penyusupan', 'Vandalisme', 'Lainnya',
]


def _validasi_kejadian(data):
    """Validasi server-side untuk simpan/edit kejadian.
    Return pesan error (str) bila tidak valid, None bila lolos."""
    tgl = str(data.get('tanggal', '')).strip()
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', tgl, re.ASCII):
        return 'Tanggal wajib diisi dengan format YYYY-MM-DD'
    if not str(data.get('lokasi', '')).strip():
        return 'Lokasi wajib diisi'
    if not str(data.get('jenis_kejadian', '')).strip():
        return 'Jenis kejadian wajib diisi'
    if not str(data.get('deskripsi', '')).strip():
        return 'Deskripsi wajib diisi'
    return None


def _safe_upload_target(filename, tanggal):
    """Validasi nama file & tanggal untuk /api/upload_file.
    Return (path_tujuan, None) bila valid, atau (None, pesan_error).
    Menolak path traversal: nama file tidak boleh mengandung pemisah folder/'..'."""
    raw = str(filename).strip()
    if not raw or '/' in raw or '\\' in raw or '..' in raw:
        return None, 'Nama file tidak valid (tidak boleh mengandung path)'
    if not re.fullmatch(r'[A-Za-z0-9 ._()\-]+', raw):
        return None, 'Nama file mengandung karakter yang tidak diizinkan'
    if Path(raw).suffix.lower() not in ('.xls', '.xlsx'):
        return None, 'Hanya file .xls / .xlsx yang diizinkan'
    # Nama device Windows (NUL.xlsx dll) → open() menulis ke device, bukan file
    if re.fullmatch(r'(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?', raw, re.IGNORECASE):
        return None, 'Nama file tidak diizinkan'
    tgl = str(tanggal).strip()
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', tgl, re.ASCII):
        return None, 'Format tanggal harus YYYY-MM-DD'
    return INPUT_DIR / 'harian' / tgl[:7] / tgl / raw, None


def _cek_token(token):
    """Verifikasi token untuk endpoint otomatis (/api/upload_file, /api/trigger_harian).

    Token yang benar dibaca HANYA dari environment variable API_TOKEN — tidak
    ada nilai bawaan di dalam kode, supaya tidak ikut terbawa saat kode
    dibagikan atau diunggah ke GitHub.

    Bila API_TOKEN belum diatur, kedua endpoint otomatis ditolak. Pemakaian
    lokal (double-click JALANKAN.bat) tidak terpengaruh: UI di browser tidak
    memakai endpoint ini sama sekali.

    Perbandingan memakai hmac.compare_digest (waktu tetap) di atas bytes,
    supaya token non-ASCII pun tidak melempar error.

    Return pesan error (str) bila ditolak, None bila lolos.
    """
    benar = os.environ.get('API_TOKEN', '').strip()
    if not benar:
        return ('Endpoint otomatis dinonaktifkan: environment variable '
                'API_TOKEN belum diatur di server')
    diberi = str(token if token is not None else '').strip()
    if not hmac.compare_digest(diberi.encode('utf-8'), benar.encode('utf-8')):
        return 'Token tidak valid'
    return None


def load_kejadian(tgl_dari=None, tgl_sampai=None):
    """Baca semua kejadian dari CSV, opsional filter by tanggal."""
    import csv
    rows = []
    if not KEJADIAN_FILE.exists():
        return rows
    try:
        with open(KEJADIAN_FILE, encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                tgl = row.get('tanggal', '')
                if tgl_dari and tgl < tgl_dari: continue
                if tgl_sampai and tgl > tgl_sampai: continue
                rows.append(dict(row))
        rows.sort(key=lambda x: (x.get('tanggal',''), x.get('jam','')), reverse=True)
    except Exception as e:
        print(f'[WARN] Gagal baca kejadian.csv: {e}')
    return rows


def save_kejadian(data):
    """Simpan 1 kejadian baru ke CSV. Return id baru."""
    import csv, uuid
    rows = []
    if KEJADIAN_FILE.exists():
        with open(KEJADIAN_FILE, encoding='utf-8-sig', newline='') as f:
            rows = list(csv.DictReader(f))
    new_id = str(uuid.uuid4())[:8].upper()
    new_row = {
        'id':            new_id,
        'tanggal':       str(data.get('tanggal','')).strip(),
        'jam':           str(data.get('jam','')).strip(),
        'lokasi':        str(data.get('lokasi','')).strip(),
        'jenis_kejadian':str(data.get('jenis_kejadian','')).strip(),
        'deskripsi':     str(data.get('deskripsi','')).strip(),
        'jumlah_pelaku': str(data.get('jumlah_pelaku','')).strip(),
        'barang_bukti':  str(data.get('barang_bukti','')).strip(),
        'tindakan':      str(data.get('tindakan','')).strip(),
        'nama_penemu':   str(data.get('nama_penemu','')).strip(),
    }
    rows.append(new_row)
    with open(KEJADIAN_FILE, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=KEJADIAN_FIELDS)
        w.writeheader()
        w.writerows(rows)
    print(f'[KEJADIAN] Disimpan: {new_row["tanggal"]} {new_row["jenis_kejadian"]} @ {new_row["lokasi"]}')
    return new_id


def hapus_kejadian(kjd_id):
    """Hapus kejadian berdasarkan id."""
    import csv
    if not KEJADIAN_FILE.exists():
        return False
    rows = []
    found = False
    with open(KEJADIAN_FILE, encoding='utf-8-sig', newline='') as f:
        for row in csv.DictReader(f):
            if row.get('id') == kjd_id:
                found = True
                continue
            rows.append(row)
    if found:
        with open(KEJADIAN_FILE, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.DictWriter(f, fieldnames=KEJADIAN_FIELDS)
            w.writeheader()
            w.writerows(rows)
    return found


def edit_kejadian(kjd_id, data):
    """Update kejadian berdasarkan id. Return True jika ditemukan."""
    import csv
    if not KEJADIAN_FILE.exists():
        return False
    rows = []
    found = False
    with open(KEJADIAN_FILE, encoding='utf-8-sig', newline='') as f:
        for row in csv.DictReader(f):
            if row.get('id') == kjd_id:
                found = True
                row['tanggal']        = str(data.get('tanggal','')).strip()
                row['jam']            = str(data.get('jam','')).strip()
                row['lokasi']         = str(data.get('lokasi','')).strip()
                row['jenis_kejadian'] = str(data.get('jenis_kejadian','')).strip()
                row['deskripsi']      = str(data.get('deskripsi','')).strip()
                row['jumlah_pelaku']  = str(data.get('jumlah_pelaku','')).strip()
                row['barang_bukti']   = str(data.get('barang_bukti','')).strip()
                row['tindakan']       = str(data.get('tindakan','')).strip()
                row['nama_penemu']    = str(data.get('nama_penemu','')).strip()
            rows.append(row)
    if found:
        with open(KEJADIAN_FILE, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.DictWriter(f, fieldnames=KEJADIAN_FIELDS)
            w.writeheader()
            w.writerows(rows)
        print(f'[KEJADIAN] Diupdate: id={kjd_id}')
    return found


def dashboard_stats():
    """Hitung statistik kejadian untuk Dashboard."""
    from collections import defaultdict
    rows = load_kejadian()
    total        = len(rows)
    bulan_ini    = datetime.now().strftime('%Y-%m')
    bln_ini_total = sum(1 for r in rows if r.get('tanggal','').startswith(bulan_ini))

    # Per bulan — 6 bulan terakhir
    per_bulan: dict = defaultdict(int)
    for r in rows:
        tgl = r.get('tanggal','')
        if len(tgl) >= 7:
            per_bulan[tgl[:7]] += 1

    now = datetime.now()
    bln_labels, bln_counts = [], []
    for i in range(5, -1, -1):
        m = now.month - i
        y = now.year
        while m <= 0:
            m += 12; y -= 1
        key = f'{y:04d}-{m:02d}'
        bln_labels.append(MONTHS_ID[m][:3] + ' ' + str(y))
        bln_counts.append(per_bulan.get(key, 0))

    # Per jenis
    per_jenis: dict = defaultdict(int)
    for r in rows:
        j = r.get('jenis_kejadian','') or 'Lainnya'
        per_jenis[j] += 1

    # Per lokasi
    per_lokasi: dict = defaultdict(int)
    for r in rows:
        lok = r.get('lokasi','') or 'Tidak Diketahui'
        per_lokasi[lok] += 1

    return {
        'total':      total,
        'bulan_ini':  bln_ini_total,
        'per_bulan':  {'labels': bln_labels, 'data': bln_counts},
        'per_jenis':  {'labels': list(per_jenis.keys()),  'data': list(per_jenis.values())},
        'per_lokasi': {'labels': list(per_lokasi.keys()), 'data': list(per_lokasi.values())},
    }


def _kejadian_sheet(wb, kejadian_list, label='KEJADIAN'):
    """Buat sheet Kejadian di workbook wb."""
    ws = wb.create_sheet(title=label[:31])
    ws.sheet_view.showGridLines = False

    XL_KH  = '7B2D8B'   # ungu — header kejadian
    XL_KR  = 'F3E5F5'   # ungu muda baris
    XL_KR2 = 'EDD5F5'

    # Lebar kolom: NO|TGL|JAM|LOKASI|JENIS|DESKRIPSI|PELAKU|BB|TINDAKAN|PENEMU
    for c, w in [(1,4),(2,13),(3,7),(4,20),(5,18),(6,38),(7,12),(8,22),(9,28),(10,22)]:
        ws.column_dimensions[get_column_letter(c)].width = w

    r = 1
    ws.row_dimensions[r].height = 22
    _mc(ws, r, 1, r, 10, f'DAFTAR KEJADIAN — {label}',
        bold=True, sz=11, bg=XL_NAVY, fc='FFFFFF', ha='left')
    T_START = r; r += 1

    ws.row_dimensions[r].height = 20
    headers = ['NO','TANGGAL','JAM','LOKASI','JENIS KEJADIAN',
               'DESKRIPSI','JML PELAKU','BARANG BUKTI','TINDAKAN','DITEMUKAN OLEH']
    for j, h in enumerate(headers, 1):
        _sc(ws.cell(r, j), h, bold=True, bg=XL_KH, fc='FFFFFF', wrap=True)
    r += 1

    if not kejadian_list:
        ws.row_dimensions[r].height = 18
        _mc(ws, r, 1, r, 10, 'Tidak ada kejadian pada periode ini',
            bold=True, sz=10, bg=XL_GREEN, fc='375623')
        _outline_table(ws, T_START, r, 1, 10, color=XL_KH)
        return

    # Urutkan tanggal terlama dulu (kronologis)
    sorted_kjd = sorted(kejadian_list, key=lambda x: (x.get('tanggal',''), x.get('jam','')))

    for no, k in enumerate(sorted_kjd, 1):
        ws.row_dimensions[r].height = 40
        bg_row = XL_KR if no % 2 == 1 else XL_KR2
        tgl_fmt = ''
        t = k.get('tanggal','')
        if len(t) == 10:
            tgl_fmt = f"{t[8:]}-{t[5:7]}-{t[:4]}"
        _sc(ws.cell(r, 1),  no,                        bg=bg_row)
        _sc(ws.cell(r, 2),  tgl_fmt,                   bg=bg_row)
        _sc(ws.cell(r, 3),  k.get('jam',''),            bg=bg_row)
        _sc(ws.cell(r, 4),  k.get('lokasi',''),         bg=bg_row, ha='left', bold=True)
        _sc(ws.cell(r, 5),  k.get('jenis_kejadian',''), bg=bg_row, bold=True,
            fc='C00000' if 'Pencurian' in k.get('jenis_kejadian','') else XL_KH)
        _sc(ws.cell(r, 6),  k.get('deskripsi',''),      bg=bg_row, ha='left', wrap=True)
        _sc(ws.cell(r, 7),  k.get('jumlah_pelaku',''),  bg=bg_row)
        _sc(ws.cell(r, 8),  k.get('barang_bukti',''),   bg=bg_row, ha='left', wrap=True)
        _sc(ws.cell(r, 9),  k.get('tindakan',''),       bg=bg_row, ha='left', wrap=True)
        _sc(ws.cell(r, 10), k.get('nama_penemu',''),    bg=bg_row, ha='left')
        r += 1

    _outline_table(ws, T_START, r - 1, 1, 10, color=XL_KH)


def scan_input_folder():
    """Scan folder input dan kembalikan info file yang ada.
    Mendukung struktur lama (harian/YYYY-MM-DD/) dan baru (harian/YYYY-MM/YYYY-MM-DD/).
    """
    info = {'master': {}, 'harian': {}}
    for cfg in LOKASI_CONFIG:
        f = find_master(cfg['kode'])
        info['master'][cfg['kode']] = str(f) if f else None

    harian_root = INPUT_DIR / 'harian'
    if not harian_root.exists():
        return info

    tanggal_dirs = []
    for item in harian_root.iterdir():
        if not item.is_dir():
            continue
        # Struktur baru: YYYY-MM/ berisi YYYY-MM-DD/
        if item.name.count('-') == 1 and len(item.name) == 7:
            for sub in item.iterdir():
                if sub.is_dir() and sub.name.count('-') == 2 and len(sub.name) == 10:
                    tanggal_dirs.append(sub)
        # Struktur lama: YYYY-MM-DD/ langsung
        elif item.name.count('-') == 2 and len(item.name) == 10:
            tanggal_dirs.append(item)

    for d in sorted(tanggal_dirs, key=lambda x: x.name, reverse=True)[:30]:
        files = [f.name for f in d.iterdir() if f.suffix.lower() in ('.xls', '.xlsx')]
        info['harian'][d.name] = files

    return info


# ── HTTP SERVER ──────────────────────────────────────────────────

HTML_PAGE = r"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<title>Rekap Absensi</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Space+Grotesk:wght@500;600;700&display=swap" rel="stylesheet">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@tabler/icons-webfont@latest/tabler-icons.min.css">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
*{box-sizing:border-box;margin:0;padding:0}
:root{
  --navy:#0A1929;--navy2:#0D2137;--navy3:#132A4A;--navy4:#1A3660;
  --accent:#1976D2;--accent2:#2196F3;--accent3:#BBDEFB;
  --success:#2E7D32;--danger:#C62828;--warn:#E65100;--gold:#F57C00;
  --bg:#EEF4FC;--card:#FFFFFF;--border:#D0DFF0;--border2:#E8F0FB;
  --text1:#0A1929;--text2:#34506A;--text3:#7890B0;
  --shadow:0 2px 12px rgba(10,25,41,.08);
  --shadow-md:0 4px 20px rgba(10,25,41,.12);
  --shadow-lg:0 8px 32px rgba(10,25,41,.16);
  --radius:14px;
}
html,body{height:100%;font-family:'Inter',sans-serif;background:var(--bg);color:var(--text1);font-size:14px}

/* ── LAYOUT ── */
.layout{display:flex;height:100vh;overflow:hidden}

/* ── SIDEBAR ── */
.sidebar{
  width:240px;min-width:240px;
  background:linear-gradient(180deg,#0A1929 0%,#0D2137 60%,#102540 100%);
  display:flex;flex-direction:column;
  box-shadow:3px 0 20px rgba(0,0,0,.2);
  position:relative;z-index:10;
}
.sb-head{padding:20px 18px 16px;border-bottom:1px solid rgba(255,255,255,.06)}
.sb-logo{display:flex;align-items:center;gap:12px}
.sb-icon{
  width:40px;height:40px;
  background:linear-gradient(135deg,var(--accent),var(--accent2));
  border-radius:10px;
  display:flex;align-items:center;justify-content:center;
  box-shadow:0 4px 12px rgba(25,118,210,.4);
}
.sb-icon i{color:#fff;font-size:20px}
.sb-title{font-family:'Space Grotesk',sans-serif;font-size:13.5px;font-weight:700;color:#fff;line-height:1.3}
.sb-sub{font-size:10px;color:rgba(255,255,255,.35);letter-spacing:.6px;margin-top:2px;text-transform:uppercase}
.sb-nav{flex:1;overflow-y:auto;padding:12px 10px}
.sb-nav::-webkit-scrollbar{width:4px}
.sb-nav::-webkit-scrollbar-thumb{background:rgba(255,255,255,.1);border-radius:4px}
.nav-label{font-size:9px;text-transform:uppercase;letter-spacing:1.5px;color:rgba(255,255,255,.22);padding:12px 8px 6px;font-weight:600}
.nav-item{
  display:flex;align-items:center;gap:10px;
  padding:10px 12px;
  cursor:pointer;
  color:rgba(255,255,255,.5);
  font-size:13px;font-weight:500;
  transition:all .2s;
  border-radius:10px;
  margin-bottom:2px;
  position:relative;
}
.nav-item:hover{background:rgba(255,255,255,.07);color:rgba(255,255,255,.9);transform:translateX(2px)}
.nav-item.active{
  background:linear-gradient(135deg,rgba(25,118,210,.35),rgba(33,150,243,.2));
  color:#fff;
  box-shadow:inset 0 0 0 1px rgba(33,150,243,.3);
}
.nav-item.active::before{
  content:'';position:absolute;left:0;top:50%;transform:translateY(-50%);
  width:3px;height:60%;background:var(--accent2);border-radius:0 3px 3px 0;
}
.nav-item i{font-size:18px;width:22px;text-align:center;flex-shrink:0}
.sb-foot{
  padding:14px 18px;
  border-top:1px solid rgba(255,255,255,.06);
  font-size:11px;color:rgba(255,255,255,.25);
  text-align:center;
}
.sb-version{
  display:inline-block;
  background:rgba(255,255,255,.07);
  padding:3px 10px;border-radius:20px;
  font-size:10px;color:rgba(255,255,255,.35);
  margin-top:4px;
}

/* ── MAIN ── */
.main{flex:1;display:flex;flex-direction:column;overflow:hidden}
.topbar{
  background:var(--card);
  border-bottom:1px solid var(--border);
  padding:0 26px;height:58px;
  display:flex;align-items:center;justify-content:space-between;
  flex-shrink:0;
  box-shadow:0 1px 8px rgba(10,25,41,.06);
}
.topbar-left{display:flex;align-items:center;gap:10px}
.topbar-crumb{font-size:12px;color:var(--text3)}
.topbar-crumb::after{content:'›';margin:0 6px}
.page-title{font-family:'Space Grotesk',sans-serif;font-size:17px;font-weight:700}
.topbar-right{display:flex;align-items:center;gap:8px}
.topbar-date{
  font-size:12px;color:var(--text2);
  background:var(--bg);border:1px solid var(--border);
  padding:6px 12px;border-radius:8px;
  display:flex;align-items:center;gap:5px;
}
.content{flex:1;overflow-y:auto;padding:22px 26px}
.content::-webkit-scrollbar{width:6px}
.content::-webkit-scrollbar-thumb{background:var(--border);border-radius:6px}

/* ── PAGE TRANSITIONS ── */
.page{display:none;animation:fadeIn .22s ease}
.page.active{display:block}
@keyframes fadeIn{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:translateY(0)}}

/* ── CARDS ── */
.card{
  background:var(--card);
  border-radius:var(--radius);
  border:1px solid var(--border);
  margin-bottom:18px;
  box-shadow:var(--shadow);
  transition:box-shadow .2s;
  overflow:hidden;
}
.card:hover{box-shadow:var(--shadow-md)}
.card-head{
  padding:15px 20px;
  border-bottom:1px solid var(--border2);
  display:flex;align-items:center;justify-content:space-between;
  background:linear-gradient(to right,#FAFCFF,#FFFFFF);
}
.card-title{font-family:'Space Grotesk',sans-serif;font-size:13.5px;font-weight:700;display:flex;align-items:center;gap:8px}
.card-title i{font-size:17px;color:var(--accent)}
.card-body{padding:20px}

/* ── STAT CARDS ── */
.stat-card{
  background:var(--card);
  border-radius:var(--radius);
  padding:18px 20px;
  border:1px solid var(--border);
  box-shadow:var(--shadow);
  transition:all .2s;
  position:relative;overflow:hidden;
}
.stat-card:hover{box-shadow:var(--shadow-md);transform:translateY(-2px)}
.stat-card::after{
  content:'';position:absolute;top:0;right:0;width:80px;height:80px;
  border-radius:50%;opacity:.06;transform:translate(20px,-20px);
  background:var(--accent);
}
.stat-label{font-size:11px;color:var(--text3);font-weight:600;text-transform:uppercase;letter-spacing:.7px;margin-bottom:8px}
.stat-value{font-family:'Space Grotesk',sans-serif;font-size:30px;font-weight:700;color:var(--text1);line-height:1}
.stat-sub{font-size:11.5px;color:var(--text3);margin-top:6px}

/* ── BUTTONS ── */
.btn{
  display:inline-flex;align-items:center;gap:6px;
  padding:9px 18px;border-radius:9px;
  font-size:13px;font-weight:600;
  cursor:pointer;border:none;
  transition:all .18s;
  font-family:'Inter',sans-serif;
  letter-spacing:.01em;
}
.btn i{font-size:16px}
.btn:active{transform:scale(.97)}
.btn-primary{
  background:linear-gradient(135deg,var(--accent),var(--accent2));
  color:#fff;
  box-shadow:0 3px 12px rgba(25,118,210,.3);
}
.btn-primary:hover{box-shadow:0 4px 18px rgba(25,118,210,.45);filter:brightness(1.05)}
.btn-success{
  background:linear-gradient(135deg,#2E7D32,#43A047);
  color:#fff;
  box-shadow:0 3px 12px rgba(46,125,50,.28);
}
.btn-success:hover{box-shadow:0 4px 18px rgba(46,125,50,.4);filter:brightness(1.05)}
.btn-outline{background:transparent;border:1.5px solid var(--border);color:var(--text2)}
.btn-outline:hover{background:var(--bg);border-color:var(--accent3)}
.btn-lg{padding:13px 26px;font-size:15px;border-radius:11px}

/* ── FORMS ── */
.form-group{display:flex;flex-direction:column;gap:5px;margin-bottom:14px}
.form-label{font-size:12px;font-weight:600;color:var(--text2);letter-spacing:.02em}
.form-control{
  padding:10px 13px;
  border:1.5px solid var(--border);
  border-radius:9px;
  font-size:13.5px;
  font-family:'Inter',sans-serif;
  color:var(--text1);background:#fff;
  outline:none;
  transition:all .18s;
}
.form-control:focus{border-color:var(--accent2);box-shadow:0 0 0 3px rgba(33,150,243,.12)}
.form-row{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:14px}

/* ── ALERTS ── */
.alert{padding:13px 16px;border-radius:10px;font-size:13px;display:flex;align-items:flex-start;gap:9px;margin-bottom:14px;border-left:4px solid}
.alert-info{background:#EFF6FF;border-color:var(--accent);color:#1E40AF}
.alert-success{background:#F0FDF4;border-color:var(--success);color:#166534}
.alert-warn{background:#FFF8F0;border-color:var(--warn);color:#7C2800}
.alert-danger{background:#FEF2F2;border-color:var(--danger);color:#991B1B}
.alert i{font-size:17px;flex-shrink:0;margin-top:1px}

/* ── TABLES ── */
table{width:100%;border-collapse:collapse;font-size:13px}
thead th{
  background:linear-gradient(to right,var(--navy),var(--navy3));
  color:rgba(255,255,255,.9);
  font-weight:600;padding:11px 13px;
  text-align:left;font-size:11.5px;
  white-space:nowrap;letter-spacing:.02em;
}
thead th:first-child{border-radius:8px 0 0 0}
thead th:last-child{border-radius:0 8px 0 0}
tbody tr{transition:background .12s}
tbody tr:nth-child(even){background:#FAFCFF}
tbody tr:hover{background:#EEF6FF}
tbody td{padding:10px 13px;border-bottom:1px solid var(--border2);vertical-align:middle}
tbody tr:last-child td{border-bottom:none}

/* ── BADGES ── */
.badge{display:inline-flex;align-items:center;gap:4px;padding:4px 10px;border-radius:20px;font-size:11.5px;font-weight:600}
.badge-ok{background:#E8F5E9;color:#1B5E20}
.badge-miss{background:#FFEBEE;color:#B71C1C}
.badge-skip{background:#ECEFF1;color:#455A64}
.badge-warn{background:#FFF3E0;color:#7C2800}
.badge-err{background:#FFEBEE;color:#B71C1C}
.badge-int{background:#EDE7F6;color:#4527A0}
.tbl-wrap{overflow-x:auto;border-radius:0 0 var(--radius) var(--radius)}

/* ── PROGRESS ── */
.pbar-wrap{background:#E3EDF8;border-radius:20px;height:7px;overflow:hidden;margin-top:4px}
.pbar{height:100%;border-radius:20px;background:linear-gradient(to right,var(--accent),var(--accent2));transition:width .4s ease}

/* ── LOG BOX ── */
.spinner{display:inline-block;width:18px;height:18px;border:2.5px solid rgba(255,255,255,.3);border-top-color:#fff;border-radius:50%;animation:spin .7s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.log-box{
  background:#071521;
  border-radius:10px;
  padding:14px 16px;
  font-family:'Cascadia Code','Consolas',monospace;
  font-size:12px;color:#7EB8F7;
  max-height:260px;overflow-y:auto;
  line-height:1.8;margin-top:14px;
  border:1px solid rgba(255,255,255,.05);
}
.log-box::-webkit-scrollbar{width:4px}
.log-box::-webkit-scrollbar-thumb{background:rgba(255,255,255,.1)}
.log-ok{color:#69F0AE}.log-err{color:#FF5252}.log-warn{color:#FFD740}

/* ── MISC ── */
.step-item{display:flex;align-items:flex-start;gap:14px;padding:14px 16px;border-radius:11px;background:var(--bg);border:1px solid var(--border);margin-bottom:10px;transition:all .15s}
.step-item:hover{border-color:var(--accent3);background:#F0F7FF}
.step-num{width:32px;height:32px;background:linear-gradient(135deg,var(--navy),var(--navy3));color:#fff;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:13px;flex-shrink:0;box-shadow:0 3px 8px rgba(10,25,41,.2)}
.step-text{font-size:13px;color:var(--text2);line-height:1.6;padding-top:5px}
.step-text b{color:var(--text1)}
.folder-tree{background:#F5F9FF;border:1px solid var(--border2);border-radius:10px;padding:16px;font-family:'Cascadia Code','Consolas',monospace;font-size:12.5px;color:var(--text2);line-height:2.1}
.folder-tree .dir{color:var(--accent);font-weight:700}
.folder-tree .file{color:var(--text2)}
.folder-tree .note{color:var(--text3);font-style:italic}
.two-col{display:grid;grid-template-columns:1fr 1fr;gap:16px}

/* ── TOAST ── */
.toast{
  position:fixed;bottom:26px;right:26px;
  background:linear-gradient(135deg,var(--navy),var(--navy3));
  color:#fff;padding:13px 20px;border-radius:12px;
  font-size:13px;font-weight:500;z-index:9999;
  box-shadow:0 8px 28px rgba(10,25,41,.35);
  display:flex;align-items:center;gap:10px;
  transform:translateY(80px);opacity:0;
  transition:all .3s cubic-bezier(.34,1.56,.64,1);
  pointer-events:none;
  border:1px solid rgba(255,255,255,.08);
}
.toast.show{transform:translateY(0);opacity:1}
.toast i{font-size:18px;color:var(--accent3)}

/* ── MISC UTILS ── */
.dot{width:8px;height:8px;border-radius:50%;display:inline-block;margin-right:6px}
.dot-ok{background:var(--success)}.dot-skip{background:var(--text3)}.dot-err{background:var(--danger)}
.green i{color:#69F0AE}
</style>
</head>
<body>
<div class="layout">

<aside class="sidebar">
  <div class="sb-head">
    <div class="sb-logo">
      <div class="sb-icon"><i class="ti ti-shield-check"></i></div>
      <div>
        <div class="sb-title">Rekap Absensi</div>
        <div class="sb-sub">Rekap Absensi & Patroli</div>
      </div>
    </div>
  </div>
  <nav class="sb-nav">
    <div class="nav-label">Rekap</div>
    <div class="nav-item active" onclick="goPage('panduan')"><i class="ti ti-home"></i> Beranda</div>
    <div class="nav-item" onclick="goPage('harian')"><i class="ti ti-calendar-day"></i> Harian</div>
    <div class="nav-item" onclick="goPage('mingguan')"><i class="ti ti-calendar-week"></i> Mingguan</div>
    <div class="nav-item" onclick="goPage('bulanan')"><i class="ti ti-calendar-month"></i> Bulanan</div>
    <div class="nav-label">Analisis</div>
    <div class="nav-item" onclick="goPage('tidakpatroli')"><i class="ti ti-shield-x"></i> Tidak Patroli</div>
    <div class="nav-item" onclick="goPage('kejadian')"><i class="ti ti-alert-octagon"></i> Kejadian</div>
    <div class="nav-item" onclick="goPage('dashboard')"><i class="ti ti-chart-bar"></i> Dashboard</div>
    <div class="nav-label">Sistem</div>
    <div class="nav-item" onclick="goPage('scan')"><i class="ti ti-folder-search"></i> Cek File Input</div>
  </nav>
  <div class="sb-foot">
    <span class="sb-version">v3.2</span>
  </div>
</aside>

<div class="main">
  <div class="topbar">
    <div class="topbar-left">
      <span class="topbar-crumb"></span>
      <div class="page-title" id="pageTitle">Beranda</div>
    </div>
    <div class="topbar-right">
      <div class="topbar-date"><i class="ti ti-calendar" style="font-size:13px;color:var(--accent)"></i><span id="topDate"></span></div>
    </div>
  </div>
  <div class="content">

    <!-- PANDUAN -->
    <div class="page active" id="page-panduan">
      <div class="card">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-book"></i> Cara Pakai Aplikasi Ini</div>
        </div>
        <div class="card-body">
          <div class="alert alert-info"><i class="ti ti-info-circle"></i>
            <span>Aplikasi ini <b>otomatis membaca file XLS</b> dari folder input. Anda <b>tidak perlu input manual</b> — cukup taruh file, klik proses, selesai!</span>
          </div>

          <div class="step-item"><div class="step-num">1</div>
            <div class="step-text"><b>Siapkan file master anggota</b> (1x saja, update jika ada perubahan)<br>
            Taruh di folder: <code style="background:#EFF6FF;padding:2px 6px;border-radius:4px;color:#1D4ED8">input/master/</code> dengan nama mengandung nama lokasi<br>
            Contoh: <code>anggota_lokasi_satu.xls</code>, <code>lokasi_dua_anggota.xls</code></div>
          </div>

          <div class="step-item"><div class="step-num">2</div>
            <div class="step-text"><b>Setiap hari:</b> Buat folder tanggal di <code style="background:#EFF6FF;padding:2px 6px;border-radius:4px;color:#1D4ED8">input/harian/</code><br>
            Contoh: <code>input/harian/2026-05-07/</code><br>
            Taruh semua file absen & patroli dari sistem TIME di dalam folder itu</div>
          </div>

          <div class="step-item"><div class="step-num">3</div>
            <div class="step-text"><b>Nama file bebas</b>, asal mengandung nama lokasi & tipe.<br>
            <span style="color:var(--success)">✔ Contoh valid:</span> <code>lokasi_satu_absen.xls</code> · <code>absen_lokasi_dua_07052026.xls</code> · <code>LOKASI TIGA_PATROLI.xls</code></div>
          </div>

          <div class="step-item"><div class="step-num">4</div>
            <div class="step-text"><b>Klik menu "Proses Harian"</b> → isi tanggal → klik tombol hijau → tunggu selesai<br>
            Output Excel tersimpan otomatis di folder <code style="background:#EFF6FF;padding:2px 6px;border-radius:4px;color:#1D4ED8">output/</code></div>
          </div>

          <hr style="border:none;border-top:1px solid var(--border2);margin:16px 0">

          <p style="font-size:13px;font-weight:600;color:var(--text1);margin-bottom:10px">Struktur Folder:</p>
          <div class="folder-tree">
            <span class="dir">📁 rekap_app/</span><br>
            &nbsp;&nbsp;<span class="dir">📁 input/</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;<span class="dir">📁 master/</span> &nbsp;<span class="note">← file anggota per lokasi (sekali saja)</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 anggota_lokasi_satu.xls</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 anggota_lokasi_dua.xls</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 ... (9 lokasi)</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;<span class="dir">📁 harian/</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="dir">📁 2026-05-07/</span> &nbsp;<span class="note">← buat folder baru tiap hari</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 lokasi_satu_absen.xls</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 lokasi_satu_patroli.xls</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 lokasi_dua_absen.xls</span><br>
            &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="file">📄 ... dst</span><br>
            &nbsp;&nbsp;<span class="dir">📁 output/</span> &nbsp;<span class="note">← hasil Excel otomatis tersimpan di sini</span>
          </div>

          <div class="alert alert-warn" style="margin-top:16px"><i class="ti ti-alert-triangle"></i>
            <span><b>Penting:</b> PKS & Lokasi Tujuh ikut sistem internal. File mereka tetap bisa diproses asal ada di folder harian dengan nama mengandung "pks" atau "lokasi_tujuh".</span>
          </div>
          <div class="alert alert-success" style="margin-top:8px"><i class="ti ti-filter"></i>
            <span><b>Filter Otomatis:</b> Anggota dengan status <b>Resign / Keluar / Nonaktif</b> otomatis dibuang. Hanya jabatan <b>Kapam, Danton, SPV, Admin, Danru, Security Officer, Anggota Security, Satpam</b> yang masuk rekap.</span>
          </div>
        </div>
      </div>
    </div>

    <!-- HARIAN -->
    <div class="page" id="page-harian">

      <!-- Stat Cards — muncul setelah proses -->
      <div id="statCards" style="display:none;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:18px">
        <div class="stat-card" style="border-left:4px solid var(--accent)">
          <div style="display:flex;align-items:center;gap:12px">
            <div style="width:42px;height:42px;background:#E3F2FD;border-radius:10px;display:flex;align-items:center;justify-content:center;flex-shrink:0">
              <i class="ti ti-users" style="font-size:20px;color:var(--accent)"></i>
            </div>
            <div>
              <div class="stat-label">Total Anggota</div>
              <div class="stat-value" id="scTotal">—</div>
              <div class="stat-sub">Semua lokasi aktif</div>
            </div>
          </div>
        </div>
        <div class="stat-card" style="border-left:4px solid var(--success)">
          <div style="display:flex;align-items:center;justify-content:space-between">
            <div style="display:flex;align-items:center;gap:12px">
              <div style="width:42px;height:42px;background:#E8F5E9;border-radius:10px;display:flex;align-items:center;justify-content:center;flex-shrink:0">
                <i class="ti ti-login" style="font-size:20px;color:var(--success)"></i>
              </div>
              <div>
                <div class="stat-label">% Cek-In</div>
                <div class="stat-value" id="scCekin" style="color:var(--success)">—</div>
                <div class="stat-sub">Semua shift</div>
              </div>
            </div>
            <canvas id="chartCekin" width="58" height="58"></canvas>
          </div>
        </div>
        <div class="stat-card" style="border-left:4px solid var(--warn)">
          <div style="display:flex;align-items:center;justify-content:space-between">
            <div style="display:flex;align-items:center;gap:12px">
              <div style="width:42px;height:42px;background:#FFF3E0;border-radius:10px;display:flex;align-items:center;justify-content:center;flex-shrink:0">
                <i class="ti ti-shield-check" style="font-size:20px;color:var(--warn)"></i>
              </div>
              <div>
                <div class="stat-label">% Patroli</div>
                <div class="stat-value" id="scPatroli" style="color:var(--warn)">—</div>
                <div class="stat-sub">Semua shift</div>
              </div>
            </div>
            <canvas id="chartPatroli" width="58" height="58"></canvas>
          </div>
        </div>
      </div>

      <div class="two-col">
        <div class="card">
          <div class="card-head">
            <div class="card-title"><i class="ti ti-calendar-day"></i> Proses Rekap Harian</div>
          </div>
          <div class="card-body">
            <div class="form-group">
              <label class="form-label">Tanggal Rekap</label>
              <input type="date" class="form-control" id="harianTgl">
            </div>
            <div class="alert alert-info"><i class="ti ti-info-circle"></i>
              <span>Pastikan file XLS sudah ada di <b>input/harian/[tanggal]/</b> sebelum proses.</span>
            </div>
            <button class="btn btn-success btn-lg" id="btnHarian" onclick="prosesHarian()" style="width:100%;justify-content:center">
              <i class="ti ti-play"></i> Proses Rekap Harian
            </button>
          </div>
        </div>
        <div class="card">
          <div class="card-head"><div class="card-title"><i class="ti ti-chart-bar"></i> Hasil Proses</div></div>
          <div class="card-body">
            <div id="harianStats" style="color:var(--text3);font-size:13px;text-align:center;padding:20px 0">
              <i class="ti ti-clock" style="font-size:32px;display:block;margin-bottom:8px;color:var(--border)"></i>
              Belum ada hasil. Klik "Proses" untuk mulai.
            </div>
          </div>
        </div>
      </div>
      <div class="card">
        <div class="card-head"><div class="card-title"><i class="ti ti-terminal"></i> Log Proses</div></div>
        <div class="card-body" style="padding:0 18px 18px">
          <div class="log-box" id="harianLog">Menunggu proses dimulai...</div>
        </div>
      </div>
      <div class="card" id="harianTable" style="display:none">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-table"></i> Ringkasan Per Lokasi</div>
          <button class="btn btn-success" id="btnDownload" onclick="downloadOutput()"><i class="ti ti-file-spreadsheet"></i> Buka Folder Output</button>
        </div>
        <div class="card-body" style="padding:0">
          <div class="tbl-wrap">
            <table>
              <thead><tr><th>#</th><th>Lokasi</th><th>Sistem Shift</th><th>Total Anggota</th><th>Cek-In</th><th>Cek-Out</th><th>Patroli</th><th>% Cek-In</th><th>% Patroli</th><th>Status</th></tr></thead>
              <tbody id="tbHarian"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- Tabel 3 Bermasalah + Input Keterangan -->
      <div class="card" id="cardBermasalah" style="display:none">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-alert-triangle" style="color:#C55A11"></i> Anggota Bermasalah — Tabel 3</div>
          <span id="badgeBermasalah" style="background:#C55A11;color:#fff;padding:3px 12px;border-radius:20px;font-size:12px;font-weight:700"></span>
        </div>
        <div class="card-body" style="padding:0">
          <div class="tbl-wrap">
            <table>
              <thead><tr>
                <th>#</th><th>Nama Anggota</th><th>NIK</th><th>Shift</th>
                <th>Alasan</th><th>Lokasi</th><th>Keterangan</th><th>Aksi</th>
              </tr></thead>
              <tbody id="tbBermasalah"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- Keterangan Default Per Lokasi -->
      <div class="card" style="margin-top:18px">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-map-pin" style="color:#2E75B6"></i> Keterangan Default Per Lokasi</div>
          <span style="font-size:11px;color:var(--text3)">Otomatis muncul di Tabel 3 jika tidak ada keterangan manual</span>
        </div>
        <div class="card-body" style="padding:0">
          <div class="tbl-wrap">
            <table>
              <thead><tr>
                <th>Lokasi</th>
                <th>Keterangan Default</th>
                <th style="width:90px">Aksi</th>
              </tr></thead>
              <tbody id="tbKetDefault"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- Modal input keterangan anggota -->
      <div id="modalKet" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:999;align-items:center;justify-content:center">
        <div style="background:var(--card);border-radius:14px;padding:28px;width:420px;max-width:95vw;box-shadow:0 8px 40px rgba(0,0,0,.3)">
          <div style="font-weight:700;font-size:15px;margin-bottom:4px">Tambah / Edit Keterangan</div>
          <div id="modalKetNama" style="font-size:12px;color:var(--text3);margin-bottom:16px"></div>
          <input type="hidden" id="modalKetNIK">
          <input type="hidden" id="modalKetTgl">
          <label class="form-label">Keterangan Alasan</label>
          <textarea id="modalKetText" rows="3" class="form-control" placeholder="Contoh: Baterai HP habis, tidak bisa input patroli"
            style="width:100%;resize:vertical;margin-bottom:16px"></textarea>
          <div style="display:flex;gap:10px;justify-content:flex-end">
            <button class="btn" onclick="tutupModalKet()">Batal</button>
            <button class="btn btn-primary" onclick="simpanKeterangan()"><i class="ti ti-device-floppy"></i> Simpan</button>
          </div>
        </div>
      </div>

      <!-- Modal edit keterangan default lokasi -->
      <div id="modalKetDefault" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:999;align-items:center;justify-content:center">
        <div style="background:var(--card);border-radius:14px;padding:28px;width:460px;max-width:95vw;box-shadow:0 8px 40px rgba(0,0,0,.3)">
          <div style="font-weight:700;font-size:15px;margin-bottom:4px">Edit Keterangan Default Lokasi</div>
          <div id="modalDefLokasi" style="font-size:12px;color:var(--text3);margin-bottom:16px;font-weight:600"></div>
          <input type="hidden" id="modalDefLokasiHidden">
          <label class="form-label">Keterangan Default</label>
          <textarea id="modalDefText" rows="3" class="form-control"
            placeholder="Contoh: Kendala sinyal dan keterbatasan listrik di area kebun"
            style="width:100%;resize:vertical;margin-bottom:6px"></textarea>
          <div style="font-size:11px;color:var(--text3);margin-bottom:16px">Kosongkan untuk menghapus keterangan default lokasi ini.</div>
          <div style="display:flex;gap:10px;justify-content:flex-end">
            <button class="btn" onclick="tutupModalDefault()">Batal</button>
            <button class="btn btn-primary" onclick="simpanKetDefault()"><i class="ti ti-device-floppy"></i> Simpan</button>
          </div>
        </div>
      </div>
    </div>

    <!-- MINGGUAN -->
    <div class="page" id="page-mingguan">
      <div class="card">
        <div class="card-head"><div class="card-title"><i class="ti ti-calendar-week"></i> Proses Rekap Mingguan</div></div>
        <div class="card-body">
          <div class="form-row">
            <div class="form-group">
              <label class="form-label">Tanggal Dari</label>
              <input type="date" class="form-control" id="mingDari">
            </div>
            <div class="form-group">
              <label class="form-label">Tanggal Sampai</label>
              <input type="date" class="form-control" id="mingSampai">
            </div>
          </div>
          <button class="btn btn-success btn-lg" onclick="prosesMingguan()" style="width:100%;justify-content:center;margin-top:8px">
            <i class="ti ti-play"></i> Buat Rekap Mingguan
          </button>
          <div class="log-box" id="mingguanLog" style="margin-top:14px">Menunggu proses...</div>
        </div>
      </div>
    </div>

    <!-- BULANAN -->
    <div class="page" id="page-bulanan">
      <div class="card">
        <div class="card-head"><div class="card-title"><i class="ti ti-calendar-month"></i> Proses Rekap Bulanan</div></div>
        <div class="card-body">
          <div class="form-row">
            <div class="form-group">
              <label class="form-label">Bulan</label>
              <input type="month" class="form-control" id="bulananBln">
            </div>
          </div>
          <button class="btn btn-success btn-lg" onclick="prosesBulanan()" style="width:100%;justify-content:center;margin-top:8px">
            <i class="ti ti-play"></i> Buat Rekap Bulanan
          </button>
          <div class="log-box" id="bulananLog" style="margin-top:14px">Menunggu proses...</div>
        </div>
      </div>
    </div>

    <!-- SCAN -->
    <div class="page" id="page-scan">
      <div class="card">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-folder-search"></i> Status File Input</div>
          <button class="btn btn-outline" onclick="scanFiles()"><i class="ti ti-refresh"></i> Refresh</button>
        </div>
        <div class="card-body">
          <div class="two-col">
            <div>
              <p style="font-size:12px;font-weight:600;color:var(--text2);margin-bottom:10px;text-transform:uppercase;letter-spacing:.5px">File Master Anggota</p>
              <div id="masterStatus"></div>
            </div>
            <div>
              <p style="font-size:12px;font-weight:600;color:var(--text2);margin-bottom:10px;text-transform:uppercase;letter-spacing:.5px">Folder Harian Tersedia</p>
              <div id="harianStatus"></div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div class="page" id="page-tidakpatroli">
      <div class="card">
        <div class="card-head"><div class="card-title"><i class="ti ti-alert-triangle"></i> Rekap Anggota Tidak Patroli / Tidak Check-Out</div></div>
        <div class="card-body">
          <div style="display:flex;gap:12px;align-items:flex-end;flex-wrap:wrap">
            <div class="form-group" style="margin:0">
              <label class="form-label">Tanggal Mulai</label>
              <input type="date" class="form-control" id="tpDari">
            </div>
            <div class="form-group" style="margin:0">
              <label class="form-label">Tanggal Selesai</label>
              <input type="date" class="form-control" id="tpSampai">
            </div>
            <button class="btn btn-success btn-lg" id="btnTP" onclick="prosesTP()" style="height:40px">
              <i class="ti ti-file-spreadsheet"></i> Generate Excel
            </button>
          </div>
          <div class="log-box" id="tpLog" style="margin-top:14px;min-height:60px"></div>
        </div>
      </div>
    </div>

    <!-- KEJADIAN — WIZARD STEP BY STEP -->
    <div class="page" id="page-kejadian">

      <!-- WIZARD FORM -->
      <div style="max-width:640px;margin:0 auto 28px">

        <!-- HEADER -->
        <div style="text-align:center;margin-bottom:24px">
          <div style="font-size:19px;font-weight:700;color:#0A1929">📋 Catat Kejadian Baru</div>
          <div style="font-size:12px;color:#7890B0;margin-top:4px">Isi langkah demi langkah — lebih mudah, tidak bingung</div>
        </div>

        <!-- EDIT BANNER (hanya muncul saat mode edit) -->
        <div id="wizEditBanner" style="display:none;background:#FFF3CD;border:1px solid #FFC107;border-radius:10px;padding:10px 16px;margin-bottom:14px;align-items:center;justify-content:space-between">
          <div style="display:flex;align-items:center;gap:8px;font-size:13px;font-weight:600;color:#7B5400">
            <i class="ti ti-pencil" style="font-size:16px"></i>
            <span id="wizEditLabel">Mode Edit Kejadian</span>
          </div>
          <button onclick="batalEdit()" style="background:#e53e3e;color:#fff;border:none;border-radius:7px;padding:4px 12px;cursor:pointer;font-size:12px;font-weight:600">
            <i class="ti ti-x"></i> Batal Edit
          </button>
        </div>

        <!-- STEPS BAR -->
        <div id="wizStepsBar" style="display:flex;align-items:center;margin-bottom:24px"></div>

        <!-- PANEL 1: INFO DASAR -->
        <div id="wizPanel1" style="background:#fff;border-radius:14px;box-shadow:0 4px 24px rgba(0,0,0,.07);padding:28px">
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
            <i class="ti ti-calendar" style="color:#1976D2;font-size:18px"></i>
            <span style="font-size:15px;font-weight:700;color:#0A1929">Info Dasar</span>
          </div>
          <div style="font-size:12px;color:#7890B0;margin-bottom:20px">Kapan dan di mana kejadian terjadi?</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:16px">
            <div>
              <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Tanggal *</label>
              <input type="date" id="wiz_tgl" class="form-control">
            </div>
            <div>
              <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Jam</label>
              <input type="time" id="wiz_jam" class="form-control">
            </div>
          </div>
          <div>
            <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Lokasi *</label>
            <select id="wiz_lokasi" class="form-control">
              <option value="">-- Pilih Lokasi --</option>
            </select>
          </div>
        </div>

        <!-- PANEL 2: JENIS KEJADIAN -->
        <div id="wizPanel2" style="display:none;background:#fff;border-radius:14px;box-shadow:0 4px 24px rgba(0,0,0,.07);padding:28px">
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
            <i class="ti ti-category" style="color:#1976D2;font-size:18px"></i>
            <span style="font-size:15px;font-weight:700;color:#0A1929">Jenis Kejadian</span>
          </div>
          <div style="font-size:12px;color:#7890B0;margin-bottom:20px">Pilih jenis kejadian yang paling sesuai</div>
          <input type="hidden" id="wiz_jenis">
          <div id="wizJenisGrid" style="display:grid;grid-template-columns:repeat(3,1fr);gap:10px"></div>
        </div>

        <!-- PANEL 3: DETAIL -->
        <div id="wizPanel3" style="display:none;background:#fff;border-radius:14px;box-shadow:0 4px 24px rgba(0,0,0,.07);padding:28px">
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
            <i class="ti ti-file-text" style="color:#1976D2;font-size:18px"></i>
            <span style="font-size:15px;font-weight:700;color:#0A1929">Detail Kejadian</span>
          </div>
          <div style="font-size:12px;color:#7890B0;margin-bottom:20px">Ceritakan apa yang terjadi</div>
          <div style="margin-bottom:16px">
            <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Deskripsi / Detail Kejadian *</label>
            <textarea id="wiz_deskripsi" class="form-control" rows="4"
              placeholder="Contoh: Ditemukan 3 motor dengan 6 orang membawa sawit curian di area perkebunan blok B"
              style="resize:vertical"></textarea>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px">
            <div>
              <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Jumlah Pelaku</label>
              <input type="text" id="wiz_pelaku" class="form-control" placeholder="Contoh: 6 orang">
            </div>
            <div>
              <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Barang Bukti</label>
              <input type="text" id="wiz_bb" class="form-control" placeholder="Contoh: 3 motor, 120 kg sawit">
            </div>
          </div>
        </div>

        <!-- PANEL 4: TINDAKAN -->
        <div id="wizPanel4" style="display:none;background:#fff;border-radius:14px;box-shadow:0 4px 24px rgba(0,0,0,.07);padding:28px">
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
            <i class="ti ti-shield-check" style="color:#1976D2;font-size:18px"></i>
            <span style="font-size:15px;font-weight:700;color:#0A1929">Tindakan &amp; Petugas</span>
          </div>
          <div style="font-size:12px;color:#7890B0;margin-bottom:20px">Apa yang sudah dilakukan?</div>
          <div style="margin-bottom:16px">
            <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Tindakan yang Diambil</label>
            <input type="text" id="wiz_tindakan" class="form-control" placeholder="Contoh: Diserahkan ke pihak kepolisian">
          </div>
          <div style="margin-bottom:20px">
            <label style="font-size:12px;font-weight:600;color:#34506A;display:block;margin-bottom:6px">Ditemukan Oleh</label>
            <input type="text" id="wiz_penemu" class="form-control" placeholder="Nama anggota security">
          </div>
          <div id="wizSummary" style="background:#EEF4FC;border-radius:10px;padding:14px 16px;border:1px solid #D0DFF0;font-size:12px;color:#34506A;line-height:1.8"></div>
        </div>

        <!-- NAVIGASI -->
        <div style="display:flex;gap:12px;justify-content:space-between;margin-top:16px">
          <button id="wizBtnBack" onclick="wizBack()"
            style="display:none;background:#f1f5f9;color:#475569;border:none;padding:11px 24px;border-radius:10px;font-weight:600;font-size:13px;cursor:pointer;align-items:center;gap:8px">
            <i class="ti ti-arrow-left"></i> Kembali
          </button>
          <button id="wizBtnNext" onclick="wizNext()"
            style="background:#1976D2;color:#fff;border:none;padding:11px 24px;border-radius:10px;font-weight:600;font-size:13px;cursor:pointer;display:flex;align-items:center;gap:8px;margin-left:auto">
            Lanjut <i class="ti ti-arrow-right"></i>
          </button>
        </div>

      </div>

      <!-- DAFTAR KEJADIAN -->
      <div style="max-width:640px;margin:0 auto">
        <div class="card">
          <div class="card-head">
            <div class="card-title"><i class="ti ti-list"></i> Daftar Kejadian</div>
            <div style="display:flex;gap:8px;align-items:center">
              <input type="date" class="form-control" id="kjdFilterDari" style="width:130px">
              <span style="color:var(--text3);font-size:12px">s/d</span>
              <input type="date" class="form-control" id="kjdFilterSampai" style="width:130px">
              <button class="btn btn-outline" onclick="muatKejadian()" style="height:36px;padding:0 12px">
                <i class="ti ti-search"></i> Filter
              </button>
            </div>
          </div>
          <div class="card-body" style="padding:0">
            <div id="kjdTabel" style="overflow-x:auto"></div>
          </div>
        </div>
      </div>

    </div>

    <!-- DASHBOARD STATISTIK PAGE -->
    <div class="page" id="page-dashboard">
      <!-- Stat Cards -->
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:16px;margin-bottom:22px">
        <div class="stat-card" style="border-left:4px solid #1976D2">
          <div class="stat-label"><i class="ti ti-alert-octagon"></i> Total Kejadian</div>
          <div class="stat-value" id="dashTotal">—</div>
          <div class="stat-sub">Semua waktu</div>
        </div>
        <div class="stat-card" style="border-left:4px solid #10b981">
          <div class="stat-label"><i class="ti ti-calendar-month"></i> Bulan Ini</div>
          <div class="stat-value" id="dashBulanIni">—</div>
          <div class="stat-sub">Bulan berjalan</div>
        </div>
      </div>
      <!-- Charts Row 1: Per Bulan -->
      <div class="card" style="margin-bottom:18px">
        <div class="card-head">
          <div class="card-title"><i class="ti ti-chart-bar"></i> Kejadian Per Bulan (6 Bulan Terakhir)</div>
          <button class="btn btn-outline" onclick="inisialisasiDashboard()" style="font-size:12px;padding:5px 12px">
            <i class="ti ti-refresh"></i> Refresh
          </button>
        </div>
        <div class="card-body">
          <div style="height:220px;position:relative">
            <canvas id="chartPerBulan"></canvas>
          </div>
        </div>
      </div>
      <!-- Charts Row 2: Per Jenis + Per Lokasi -->
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:18px">
        <div class="card">
          <div class="card-head">
            <div class="card-title"><i class="ti ti-chart-donut"></i> Per Jenis Kejadian</div>
          </div>
          <div class="card-body">
            <div style="height:260px;position:relative">
              <canvas id="chartPerJenis"></canvas>
            </div>
          </div>
        </div>
        <div class="card">
          <div class="card-head">
            <div class="card-title"><i class="ti ti-map-pin"></i> Per Lokasi</div>
          </div>
          <div class="card-body">
            <div style="height:260px;position:relative">
              <canvas id="chartPerLokasi"></canvas>
            </div>
          </div>
        </div>
      </div>
    </div>

  </div>
</div>
</div>

<div class="toast green" id="toast"><i class="ti ti-check"></i><span id="toastMsg"></span></div>

<script>
const PAGES = {
  panduan:'Panduan Pakai', harian:'Proses Harian',
  mingguan:'Proses Mingguan', bulanan:'Proses Bulanan',
  scan:'Cek File Input', tidakpatroli:'Rekap Tidak Patroli',
  kejadian:'Catat Kejadian', dashboard:'Dashboard Statistik'
};

function goPage(pg){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(n=>n.classList.remove('active'));
  document.getElementById('page-'+pg).classList.add('active');
  document.querySelectorAll('.nav-item').forEach(n=>{
    if(n.getAttribute('onclick')&&n.getAttribute('onclick').includes("'"+pg+"'")) n.classList.add('active');
  });
  document.getElementById('pageTitle').textContent = PAGES[pg]||pg;
  if(pg==='scan') scanFiles();
  if(pg==='dashboard') inisialisasiDashboard();
}

// Set default dates — WAJIB tanggal lokal (toISOString = UTC → sebelum jam 08:00 WITA tanggalnya mundur 1 hari)
function tglLokal(d){
  d = d || new Date();
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
const today = tglLokal();
document.getElementById('harianTgl').value = today;
document.getElementById('bulananBln').value = today.slice(0,7);
const _skrg = new Date();
// Senin minggu berjalan (hari Minggu tetap dihitung bagian minggu berjalan, bukan minggu depan)
const mon = new Date(_skrg); mon.setDate(_skrg.getDate() - ((_skrg.getDay()+6)%7));
const sun = new Date(mon); sun.setDate(mon.getDate() + 6);
document.getElementById('mingDari').value  = tglLokal(mon);
document.getElementById('mingSampai').value = tglLokal(sun);
document.getElementById('tpDari').value    = tglLokal(mon);
document.getElementById('tpSampai').value  = tglLokal(sun);

const days_id=['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
const months_id=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
const now=new Date();
document.getElementById('topDate').textContent =
  `${days_id[now.getDay()]}, ${now.getDate()} ${months_id[now.getMonth()]} ${now.getFullYear()}`;

function log(boxId, msg, cls=''){
  const box=document.getElementById(boxId);
  const line=document.createElement('div');
  line.className = cls;
  line.textContent = msg;
  box.appendChild(line);
  box.scrollTop = box.scrollHeight;
}

function clearLog(boxId){
  document.getElementById(boxId).innerHTML='';
}

// Escape HTML — data isian user (nama, deskripsi, keterangan) tidak boleh
// disuntik mentah ke innerHTML (karakter <, ", ' bisa merusak tabel/tombol)
function esc(s){
  return String(s==null?'':s)
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}

async function prosesHarian(){
  const tgl = document.getElementById('harianTgl').value;
  if(!tgl){ showToast('Pilih tanggal terlebih dahulu!'); return }

  const btn = document.getElementById('btnHarian');
  btn.innerHTML = '<span class="spinner"></span> Memproses...';
  btn.disabled = true;
  clearLog('harianLog');
  document.getElementById('harianTable').style.display='none';
  log('harianLog','⏳ Memulai proses rekap harian '+tgl+'...');

  try{
    const res = await fetch('/api/proses_harian?tgl='+tgl);
    const data = await res.json();
    if(data.error){
      log('harianLog','❌ Error: '+data.error,'log-err');
      showToast('Proses gagal: '+data.error);
      return;
    }

    clearLog('harianLog');
    let ok=0, skip=0, err=0;
    const tbHarian = document.getElementById('tbHarian');
    tbHarian.innerHTML='';

    data.results.forEach((r,i)=>{
      const cls = r.status==='OK'?'log-ok':r.status==='ERROR'?'log-err':'';
      const icon = r.status==='OK'?'✔':r.status==='ERROR'?'✘':'—';
      log('harianLog', `${icon} ${r.nama}: ${r.pesan}`, cls);

      if(r.status==='OK') ok++;
      else if(r.status==='ERROR') err++;
      else skip++;

      const badgeCls = r.status==='OK'?'badge-ok':r.status==='ERROR'?'badge-err':'badge-skip';
      tbHarian.innerHTML += `<tr>
        <td style="color:var(--text3)">${i+1}</td>
        <td><b>${r.nama}</b></td>
        <td><span class="badge badge-int">${r.sistem_shift}</span></td>
        <td style="text-align:center">${r.total_anggota||'—'}</td>
        <td style="text-align:center">${r.total_cekin||0}</td>
        <td style="text-align:center">${r.total_cekout||0}</td>
        <td style="text-align:center">${r.total_patroli||0}</td>
        <td style="text-align:center;font-weight:600;color:var(--success)">${r.pct_cekin||'—'}</td>
        <td style="text-align:center;font-weight:600;color:var(--accent)">${r.pct_patroli||'—'}</td>
        <td><span class="badge ${badgeCls}">${r.status}</span></td>
      </tr>`;
    });

    log('harianLog','');
    log('harianLog',`✅ Selesai: ${ok} OK · ${skip} Skip · ${err} Error`,'log-ok');
    if(data.gabungan) log('harianLog','📊 File gabungan: '+data.gabungan,'log-ok');

    document.getElementById('harianStats').innerHTML = `
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px">
        <div style="background:var(--bg);border-radius:9px;padding:12px;text-align:center">
          <div style="font-size:24px;font-weight:700;color:var(--success)">${ok}</div>
          <div style="font-size:11px;color:var(--text3);margin-top:4px">LOKASI BERHASIL</div>
        </div>
        <div style="background:var(--bg);border-radius:9px;padding:12px;text-align:center">
          <div style="font-size:24px;font-weight:700;color:${err>0?'var(--danger)':'var(--text3)'}">${err}</div>
          <div style="font-size:11px;color:var(--text3);margin-top:4px">ERROR</div>
        </div>
      </div>
      <div style="margin-top:10px;font-size:12px;color:var(--text3);text-align:center">Output: output/harian/${tgl}/</div>
    `;
    // Hitung & tampilkan stat cards
    const okRes = data.results.filter(r=>r.status==='OK');
    const totAnggota  = okRes.reduce((s,r)=>s+(r.total_anggota||0),0);
    const totShift    = okRes.reduce((s,r)=>s+(r.total_shift||0),0);
    const totCekin    = okRes.reduce((s,r)=>s+(r.total_cekin||0),0);
    const totPatroli  = okRes.reduce((s,r)=>s+(r.total_patroli||0),0);
    const pctCekin    = totShift>0 ? (totCekin/totShift*100).toFixed(2)+'%' : '—';
    const pctPatroli  = totShift>0 ? (totPatroli/totShift*100).toFixed(2)+'%' : '—';
    document.getElementById('scTotal').textContent   = totAnggota || '—';
    document.getElementById('scCekin').textContent   = pctCekin;
    document.getElementById('scPatroli').textContent = pctPatroli;
    const sc = document.getElementById('statCards');
    sc.style.display = 'grid';

    // Donut charts
    const valCekin   = totShift>0 ? +(totCekin/totShift*100).toFixed(1) : 0;
    const valPatroli = totShift>0 ? +(totPatroli/totShift*100).toFixed(1) : 0;
    function makeDonut(id, val, color){
      const ctx = document.getElementById(id);
      if(!ctx) return;
      if(ctx._chart) ctx._chart.destroy();
      ctx._chart = new Chart(ctx, {
        type:'doughnut',
        data:{datasets:[{data:[val,100-val],backgroundColor:[color,'#E8F0FB'],borderWidth:0,borderRadius:4}]},
        options:{cutout:'72%',plugins:{legend:{display:false},tooltip:{enabled:false}},animation:{duration:800,easing:'easeInOutQuart'}}
      });
    }
    makeDonut('chartCekin',   valCekin,   '#2E7D32');
    makeDonut('chartPatroli', valPatroli, '#E65100');

    document.getElementById('harianTable').style.display='block';
    showToast('Proses selesai! '+ok+' lokasi berhasil.');
    tampilkanBermasalah(data.results, tgl);

  } catch(e){
    log('harianLog','❌ Error koneksi: '+e.message,'log-err');
    showToast('Error: '+e.message);
  } finally {
    btn.innerHTML = '<i class="ti ti-play"></i> Proses Rekap Harian';
    btn.disabled = false;
  }
}

// ── Tabel 3 Bermasalah ──────────────────────────────────────────
let _tglHarian = '';
let _ketMap    = {};   // { "NIK|tgl": keterangan manual }
let _ketDefMap = {};   // { "LOKASI": keterangan default }

async function tampilkanBermasalah(results, tgl) {
  _tglHarian = tgl;
  // Kumpulkan semua bermasalah dari semua lokasi & shift
  const semua = [];
  for(const r of results){
    if(r.status !== 'OK') continue;
    const nama_lok = r.nama || '';
    for(const sk of ['shift_pagi','shift_siang','shift_malam']){
      const s = r[sk] || {};
      for(const a of (s.bermasalah || [])){
        semua.push({ nama: a.nama, nik: a.nik, shift: a.shift,
                     alasan: a.alasan, lokasi: nama_lok });
      }
    }
  }

  const card = document.getElementById('cardBermasalah');
  if(!semua.length){ card.style.display='none'; return; }
  card.style.display='block';
  document.getElementById('badgeBermasalah').textContent = semua.length + ' orang';

  // Muat keterangan manual + default lokasi (bila gagal, tabel tetap dirender)
  _ketMap = {};
  _ketDefMap = {};
  try {
    const ketRes = await fetch('/api/keterangan?tgl='+tgl);
    const ketData = await ketRes.json();
    for(const row of (ketData.rows||[])){
      _ketMap[row.nik+'|'+row.tanggal] = row.keterangan;
    }
    const defRes  = await fetch('/api/keterangan_default');
    const defData = await defRes.json();
    for(const row of (defData.rows||[])){
      if(row.keterangan) _ketDefMap[(row.lokasi||'').toUpperCase()] = row.keterangan;
    }
  } catch(e){
    console.warn('[Keterangan] Gagal memuat:', e.message);
  }

  const urutan = ['Tidak Check-Out','Tidak Check-Out & Tidak Patroli','Tidak Patroli'];
  semua.sort((a,b)=>{
    const ia = urutan.indexOf(a.alasan); const ib = urutan.indexOf(b.alasan);
    return (ia<0?99:ia)-(ib<0?99:ib) || a.lokasi.localeCompare(b.lokasi) || a.nama.localeCompare(b.nama);
  });

  const tb = document.getElementById('tbBermasalah');
  tb.innerHTML = '';
  window._bermasalahData = semua;   // dipakai bukaModalKet(idx) — aman utk nama ber-tanda kutip
  semua.forEach((a,i)=>{
    const ket    = _ketMap[a.nik+'|'+tgl] || '';
    const ketDef = _ketDefMap[(a.lokasi||'').toUpperCase()] || '';
    const alasanClr = a.alasan.includes('Check-Out') ? '#C00000' : '#C55A11';
    const ketCell = ket
      ? `<span style="color:#1F497D;font-size:12px">${esc(ket)}</span>`
      : ketDef
        ? `<span style="color:#8a6d3b;font-size:12px;font-style:italic" title="Keterangan default lokasi">${esc(ketDef)} <span style="color:#bbb">(default)</span></span>`
        : `<span style="color:#aaa;font-size:12px;font-style:italic">—</span>`;
    tb.innerHTML += `<tr>
      <td style="color:var(--text3)">${i+1}</td>
      <td><b>${esc(a.nama)}</b></td>
      <td style="font-size:12px">${esc(a.nik)}</td>
      <td><span class="badge badge-int">${esc(a.shift)}</span></td>
      <td style="font-weight:700;color:${alasanClr}">${esc(a.alasan)}</td>
      <td style="font-size:12px">${esc(a.lokasi)}</td>
      <td id="ket_${i}">${ketCell}</td>
      <td><button class="btn" style="padding:4px 12px;font-size:12px"
          onclick="bukaModalKet(${i})">
          <i class="ti ti-pencil"></i> ${ket ? 'Edit' : 'Tambah'}
        </button></td>
    </tr>`;
  });
}

function bukaModalKet(idx){
  const a = (window._bermasalahData||[])[idx];
  if(!a){ showToast('Data tidak ditemukan. Proses ulang rekap harian.'); return; }
  document.getElementById('modalKetNIK').value  = a.nik;
  document.getElementById('modalKetTgl').value  = _tglHarian;
  document.getElementById('modalKetNama').textContent = a.nama + ' · ' + _tglHarian;
  document.getElementById('modalKetText').value = _ketMap[a.nik+'|'+_tglHarian] || '';
  const modal = document.getElementById('modalKet');
  modal.style.display = 'flex';
  document.getElementById('modalKetText').focus();
  window._modalIdx = idx;
}

function tutupModalKet(){
  document.getElementById('modalKet').style.display = 'none';
}

async function simpanKeterangan(){
  const nik = document.getElementById('modalKetNIK').value;
  const tgl = document.getElementById('modalKetTgl').value;
  const ket = document.getElementById('modalKetText').value.trim();
  try {
    const res = await fetch('/api/keterangan/save',{
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body: JSON.stringify({nik, tanggal:tgl, keterangan:ket})
    });
    const data = await res.json();
    if(data.ok){
      _ketMap[nik+'|'+tgl] = ket;
      const idx = window._modalIdx;
      const ketCell = document.getElementById('ket_'+idx);
      if(ketCell){
        // Keterangan manual dihapus → kembali tampilkan default lokasi (seperti render awal)
        const a = (window._bermasalahData||[])[idx] || {};
        const ketDef = _ketDefMap[(a.lokasi||'').toUpperCase()] || '';
        ketCell.innerHTML = ket
          ? `<span style="color:#1F497D;font-size:12px">${esc(ket)}</span>`
          : ketDef
            ? `<span style="color:#8a6d3b;font-size:12px;font-style:italic" title="Keterangan default lokasi">${esc(ketDef)} <span style="color:#bbb">(default)</span></span>`
            : `<span style="color:#aaa;font-size:12px;font-style:italic">—</span>`;
      }
      tutupModalKet();
      showToast(ket ? 'Keterangan disimpan!' : 'Keterangan dihapus!');
    } else {
      showToast('Gagal menyimpan: '+(data.error||''));
    }
  } catch(e){
    showToast('Koneksi gagal: '+e.message);
  }
}

// Tutup modal klik di luar
document.getElementById('modalKet').addEventListener('click', function(e){
  if(e.target === this) tutupModalKet();
});

// ── Keterangan Default Per Lokasi ───────────────────────────────
async function muatKeteranganDefault(){
  try {
    const res  = await fetch('/api/keterangan_default');
    const data = await res.json();
    const tb   = document.getElementById('tbKetDefault');
    tb.innerHTML = '';
    window._ketDefRows = data.rows || [];   // dipakai editKetDefault(idx)
    window._ketDefRows.forEach((r,i)=>{
      tb.innerHTML += `<tr>
        <td style="font-weight:700;font-size:13px">${esc(r.lokasi)}</td>
        <td id="kdText_${i}" style="font-size:12px;color:${r.keterangan?'#5a4000':'#bbb'};font-style:${r.keterangan?'normal':'italic'}">
          ${esc(r.keterangan) || '— belum diisi —'}
        </td>
        <td>
          <button class="btn" style="padding:4px 12px;font-size:12px;border-color:#C55A11;color:#C55A11"
            onclick="editKetDefault(${i})">
            ✏ ${r.keterangan ? 'Edit' : 'Isi'}
          </button>
        </td>
      </tr>`;
    });
  } catch(e){
    console.warn('[KetDefault] Gagal memuat:', e.message);
  }
}

function editKetDefault(idx){
  const r = (window._ketDefRows||[])[idx];
  if(!r){ showToast('Data tidak ditemukan.'); return; }
  document.getElementById('modalDefLokasi').textContent = r.lokasi;
  document.getElementById('modalDefLokasiHidden').value = r.lokasi;
  document.getElementById('modalDefText').value = r.keterangan || '';
  document.getElementById('modalKetDefault').style.display = 'flex';
  window._defIdx = idx;
  document.getElementById('modalDefText').focus();
}

function tutupModalDefault(){
  document.getElementById('modalKetDefault').style.display = 'none';
}

async function simpanKetDefault(){
  const lok = document.getElementById('modalDefLokasiHidden').value;
  const ket = document.getElementById('modalDefText').value.trim();
  try {
    const res = await fetch('/api/keterangan_default/save',{
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body: JSON.stringify({lokasi: lok, keterangan: ket})
    });
    const data = await res.json();
    if(data.ok){
      tutupModalDefault();
      showToast('Keterangan default disimpan!');
      muatKeteranganDefault();
    } else {
      showToast('Gagal: '+(data.error||''));
    }
  } catch(e){
    showToast('Koneksi gagal: '+e.message);
  }
}

document.getElementById('modalKetDefault').addEventListener('click', function(e){
  if(e.target === this) tutupModalDefault();
});

async function prosesMingguan(){
  const dari   = document.getElementById('mingDari').value;
  const sampai = document.getElementById('mingSampai').value;
  if(!dari||!sampai){ showToast('Isi tanggal dari & sampai!'); return }
  clearLog('mingguanLog');
  log('mingguanLog','⏳ Memproses rekap mingguan '+dari+' s/d '+sampai+'...');
  try{
    const res  = await fetch(`/api/proses_mingguan?dari=${dari}&sampai=${sampai}`);
    const data = await res.json();
    if(data.error){
      log('mingguanLog','❌ Error: '+data.error,'log-err');
      if(data.detail) console.error(data.detail);
      return;
    }
    log('mingguanLog','✅ Selesai! File: '+data.output,'log-ok');
    showToast('Rekap mingguan selesai!');
  } catch(e){ log('mingguanLog','❌ Gagal terhubung ke server: '+e.message+'. Pastikan app.py masih berjalan.','log-err') }
}

async function prosesBulanan(){
  const bln = document.getElementById('bulananBln').value;
  if(!bln){ showToast('Pilih bulan!'); return }
  clearLog('bulananLog');
  log('bulananLog','⏳ Memproses rekap bulanan '+bln+'...');
  try{
    const res  = await fetch('/api/proses_bulanan?bln='+bln);
    const data = await res.json();
    if(data.error){
      log('bulananLog','❌ Error: '+data.error,'log-err');
      if(data.detail) console.error(data.detail);
      showToast('Rekap bulanan gagal!');
      return;
    }
    log('bulananLog','✅ Selesai! File: '+data.output,'log-ok');
    showToast('Rekap bulanan selesai!');
  } catch(e){ log('bulananLog','❌ Gagal terhubung ke server: '+e.message+'. Pastikan app.py masih berjalan.','log-err') }
}

async function scanFiles(){
  try {
    const res  = await fetch('/api/scan');
    const data = await res.json();

    const mEl = document.getElementById('masterStatus');
    mEl.innerHTML = '';
    Object.entries(data.master).forEach(([kode,path])=>{
      const ok = path !== null;
      mEl.innerHTML += `<div style="display:flex;align-items:center;gap:8px;padding:6px 0;border-bottom:1px solid var(--border2);font-size:13px">
        <span class="dot ${ok?'dot-ok':'dot-err'}"></span>
        <span style="flex:1;font-weight:500">${kode.replace(/_/g,' ').toUpperCase()}</span>
        <span style="font-size:11px;color:${ok?'var(--success)':'var(--danger)'}">${ok?'Ada':'Tidak ada'}</span>
      </div>`;
    });

    const hEl = document.getElementById('harianStatus');
    hEl.innerHTML = '';
    const dates = Object.keys(data.harian).sort().reverse();
    if(!dates.length){
      hEl.innerHTML = '<div style="font-size:13px;color:var(--text3)">Belum ada folder harian.</div>';
      return;
    }
    dates.slice(0,10).forEach(d=>{
      const files = data.harian[d];
      hEl.innerHTML += `<div style="padding:7px 0;border-bottom:1px solid var(--border2)">
        <div style="font-weight:600;font-size:13px;color:var(--text1);margin-bottom:4px">
          <span class="dot dot-ok"></span>${d} <span style="font-size:11px;color:var(--text3);font-weight:400">(${files.length} file)</span>
        </div>
        <div style="font-size:11px;color:var(--text3);padding-left:14px">${files.slice(0,5).join(' · ')+(files.length>5?` + ${files.length-5} lainnya`:'')}</div>
      </div>`;
    });
  } catch(e){
    console.warn('[Scan] Gagal:', e.message);
    showToast('Gagal memuat status file: '+e.message);
  }
}

function downloadOutput(){
  fetch('/api/open_output');
  showToast('Membuka folder output...');
}

async function prosesTP(){
  const dari   = document.getElementById('tpDari').value;
  const sampai = document.getElementById('tpSampai').value;
  if(!dari||!sampai){ showToast('Pilih tanggal mulai dan selesai!'); return; }
  if(dari>sampai){ showToast('Tanggal mulai tidak boleh lebih besar dari selesai!'); return; }

  const btn = document.getElementById('btnTP');
  btn.innerHTML = '<span class="spinner"></span> Memproses...';
  btn.disabled  = true;
  clearLog('tpLog');
  log('tpLog', `⏳ Menganalisis data ${dari} s.d. ${sampai}...`);

  try{
    const res  = await fetch(`/api/rekap_tidak_patroli?dari=${dari}&sampai=${sampai}`);
    const data = await res.json();
    if(data.error){ log('tpLog','❌ '+data.error,'log-err'); return; }
    log('tpLog', `✅ Selesai! Ditemukan ${data.total} anggota bermasalah.`, 'log-ok');
    log('tpLog', `📄 File: ${data.output}`, 'log-ok');
    showToast('File Excel berhasil dibuat!');
  } catch(e){ log('tpLog','❌ '+e.message,'log-err'); }
  finally{
    btn.innerHTML = '<i class="ti ti-file-spreadsheet"></i> Generate Excel';
    btn.disabled  = false;
  }
}

let toastTimer;
function showToast(msg){
  const t=document.getElementById('toast');
  document.getElementById('toastMsg').textContent=msg;
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer=setTimeout(()=>t.classList.remove('show'),3500);
}

scanFiles();
muatKeteranganDefault();

// ── KEJADIAN — WIZARD STEP BY STEP ───────────────────────────────

// Daftar jenis di wizard = sama persis dgn JENIS_KEJADIAN_LIST backend & JENIS_COLORS dashboard
const WIZ_JENIS_LIST = [
  {icon:'ti-plant-2',        color:'#ef4444', label:'Pencurian Sawit'},
  {icon:'ti-box',            color:'#6366f1', label:'Pencurian Aset'},
  {icon:'ti-basket',         color:'#a855f7', label:'Pencurian Lainnya'},
  {icon:'ti-alert-triangle', color:'#06b6d4', label:'Pelanggaran Ketertiban'},
  {icon:'ti-flame',          color:'#f97316', label:'Kebakaran'},
  {icon:'ti-heart-broken',   color:'#ec4899', label:'Kecelakaan Kerja'},
  {icon:'ti-hand-stop',      color:'#dc2626', label:'Tindak Kekerasan'},
  {icon:'ti-eye-off',        color:'#f59e0b', label:'Penyusupan'},
  {icon:'ti-hammer',         color:'#78716c', label:'Vandalisme'},
  {icon:'ti-dots',           color:'#64748b', label:'Lainnya'},
];

const WIZ_STEP_LABELS = ['Info Dasar','Jenis Kejadian','Detail','Tindakan'];
let wizStep   = 1;
let wizEditId = null;   // null = mode Tambah; 'XXXXXXXX' = mode Edit
let _kjdRows  = {};     // cache: id → row object

function renderWizSteps(){
  const bar = document.getElementById('wizStepsBar');
  let html = '';
  WIZ_STEP_LABELS.forEach((label, i) => {
    const n = i + 1;
    const isDone   = n < wizStep;
    const isActive = n === wizStep;
    const numStyle = isDone   ? 'background:#10b981;color:#fff;border:2px solid #10b981'
                   : isActive ? 'background:#1976D2;color:#fff;border:2px solid #1976D2'
                   :            'background:#fff;color:#94a3b8;border:2px solid #e2e8f0';
    const lblColor = isDone ? '#10b981' : isActive ? '#1976D2' : '#94a3b8';
    const lineColor = isDone ? '#10b981' : '#e2e8f0';
    const numHtml  = isDone ? '<i class="ti ti-check"></i>' : n;
    html += `<div style="flex:1;text-align:center;position:relative">`;
    if(i < WIZ_STEP_LABELS.length - 1)
      html += `<div style="position:absolute;top:16px;left:60%;width:80%;height:2px;background:${lineColor}"></div>`;
    html += `<div style="width:32px;height:32px;border-radius:50%;display:inline-flex;align-items:center;justify-content:center;font-weight:700;font-size:13px;margin-bottom:6px;${numStyle}">${numHtml}</div>`;
    html += `<div style="font-size:11px;font-weight:600;color:${lblColor};text-transform:uppercase;letter-spacing:.5px">${label}</div>`;
    html += '</div>';
  });
  bar.innerHTML = html;
}

function buildJenisGrid(){
  const grid = document.getElementById('wizJenisGrid');
  let html = '';
  WIZ_JENIS_LIST.forEach(j => {
    html += `<button type="button" onclick="pilihWizJenis(this,'${j.label}')" data-jenis="${j.label}"
      style="padding:12px 8px;border:1.5px solid #e2e8f0;border-radius:10px;background:#fff;cursor:pointer;
             text-align:center;font-size:12px;font-weight:600;color:#64748b;
             display:flex;flex-direction:column;align-items:center;gap:6px;transition:all .2s">
      <i class="ti ${j.icon}" style="font-size:22px;color:${j.color}"></i>
      ${j.label}
    </button>`;
  });
  grid.innerHTML = html;
}

function pilihWizJenis(btn, label){
  document.querySelectorAll('#wizJenisGrid button').forEach(b=>{
    b.style.borderColor='#e2e8f0'; b.style.background='#fff'; b.style.color='#64748b';
  });
  btn.style.borderColor='#1976D2'; btn.style.background='#EEF4FC'; btn.style.color='#1976D2';
  document.getElementById('wiz_jenis').value = label;
}

function setWizStep(n){
  wizStep = n;
  for(let i=1;i<=4;i++)
    document.getElementById('wizPanel'+i).style.display = i===n ? 'block' : 'none';
  const btnBack = document.getElementById('wizBtnBack');
  const btnNext = document.getElementById('wizBtnNext');
  btnBack.style.display = n>1 ? 'inline-flex' : 'none';
  if(n===4){
    if(wizEditId){
      btnNext.innerHTML='<i class="ti ti-device-floppy"></i> Update Kejadian';
      btnNext.style.background='#f59e0b';
    } else {
      btnNext.innerHTML='<i class="ti ti-device-floppy"></i> Simpan Kejadian';
      btnNext.style.background='#10b981';
    }
  } else {
    btnNext.innerHTML='Lanjut <i class="ti ti-arrow-right"></i>';
    btnNext.style.background='#1976D2';
  }
  // Tampilkan/sembunyikan banner edit
  const banner = document.getElementById('wizEditBanner');
  banner.style.display = wizEditId ? 'flex' : 'none';
  if(n===4) renderWizSummary();
  renderWizSteps();
}

function renderWizSummary(){
  const tgl    = document.getElementById('wiz_tgl').value;
  const jam    = document.getElementById('wiz_jam').value;
  const lokasi = document.getElementById('wiz_lokasi').value;
  const jenis  = document.getElementById('wiz_jenis').value;
  const desk   = document.getElementById('wiz_deskripsi').value;
  const tglFmt = tgl ? tgl.slice(8)+'-'+tgl.slice(5,7)+'-'+tgl.slice(0,4) : '-';
  document.getElementById('wizSummary').innerHTML = `
    <div style="font-weight:700;color:#0A1929;margin-bottom:8px">📋 Ringkasan Kejadian</div>
    <div>📅 <b>Tanggal:</b> ${tglFmt}${jam?' pukul '+esc(jam):''}</div>
    <div>📍 <b>Lokasi:</b> ${esc(lokasi)||'-'}</div>
    <div>⚡ <b>Jenis:</b> ${esc(jenis)||'-'}</div>
    <div>📝 <b>Deskripsi:</b> ${esc(desk)||'-'}</div>
  `;
}

function wizNext(){
  if(wizStep===1){
    if(!document.getElementById('wiz_tgl').value||!document.getElementById('wiz_lokasi').value){
      showToast('Tanggal dan Lokasi wajib diisi!'); return;
    }
    setWizStep(2);
  } else if(wizStep===2){
    if(!document.getElementById('wiz_jenis').value){
      showToast('Pilih jenis kejadian terlebih dahulu!'); return;
    }
    setWizStep(3);
  } else if(wizStep===3){
    if(!document.getElementById('wiz_deskripsi').value.trim()){
      showToast('Deskripsi kejadian wajib diisi!'); return;
    }
    setWizStep(4);
  } else if(wizStep===4){
    simpanKejadian();
  }
}

function wizBack(){
  if(wizStep>1) setWizStep(wizStep-1);
}

async function inisialisasiKejadian(){
  try {
    const res  = await fetch('/api/kejadian');
    const data = await res.json();

    // Isi dropdown lokasi di wizard
    const selLok = document.getElementById('wiz_lokasi');
    (data.lokasi_list||[]).forEach(l=>{
      const o=document.createElement('option'); o.value=l; o.textContent=l;
      selLok.appendChild(o);
    });

    // Bangun grid jenis kejadian
    buildJenisGrid();

    // Default tanggal hari ini & jam sekarang
    document.getElementById('wiz_tgl').value = today;
    const now2 = new Date();
    document.getElementById('wiz_jam').value = now2.toTimeString().slice(0,5);

    // Default filter: bulan ini
    const bln = today.slice(0,7);
    document.getElementById('kjdFilterDari').value   = bln+'-01';
    document.getElementById('kjdFilterSampai').value = today;

    // Init wizard di step 1
    setWizStep(1);
    renderKejadianTabel(data.rows||[]);
  } catch(e){
    console.warn('[Kejadian] Gagal memuat:', e.message);
    showToast('Koneksi server terputus. Refresh halaman untuk mencoba lagi.');
  }
}

async function muatKejadian(){
  try {
    const dari   = document.getElementById('kjdFilterDari').value;
    const sampai = document.getElementById('kjdFilterSampai').value;
    const res    = await fetch(`/api/kejadian?dari=${dari}&sampai=${sampai}`);
    const data   = await res.json();
    renderKejadianTabel(data.rows||[]);
  } catch(e){
    showToast('Gagal memuat daftar kejadian: '+e.message);
  }
}

function renderKejadianTabel(rows){
  // Cache semua row agar editKejadian(id) bisa lookup data
  _kjdRows = {};
  rows.forEach(r => { _kjdRows[r.id] = r; });

  const el = document.getElementById('kjdTabel');
  if(!rows.length){
    el.innerHTML='<div style="padding:24px;text-align:center;color:var(--text3);font-size:13px">Belum ada kejadian pada periode ini.</div>';
    return;
  }
  const cols = ['TANGGAL','JAM','LOKASI','JENIS KEJADIAN','DESKRIPSI','JML PELAKU','BARANG BUKTI','TINDAKAN','DITEMUKAN OLEH','AKSI'];
  let html = '<table style="width:100%;border-collapse:collapse;font-size:12px">';
  html += '<thead><tr>';
  cols.forEach(c=>{
    html += `<th style="padding:8px 10px;background:#1F3864;color:#fff;white-space:nowrap;text-align:left">${c}</th>`;
  });
  html += '</tr></thead><tbody>';
  rows.forEach((r,i)=>{
    const bg = i%2===0?'#fff':'#f8f0fd';
    const tgl = r.tanggal? r.tanggal.slice(8)+'-'+r.tanggal.slice(5,7)+'-'+r.tanggal.slice(0,4) : '';
    const isPencurian = (r.jenis_kejadian||'').includes('Pencurian');
    html += `<tr style="background:${bg}">
      <td style="padding:7px 10px;white-space:nowrap">${tgl}</td>
      <td style="padding:7px 10px">${esc(r.jam)||'-'}</td>
      <td style="padding:7px 10px;font-weight:600">${esc(r.lokasi)}</td>
      <td style="padding:7px 10px;font-weight:600;color:${isPencurian?'#C00000':'#7B2D8B'}">${esc(r.jenis_kejadian)}</td>
      <td style="padding:7px 10px;max-width:260px">${esc(r.deskripsi)}</td>
      <td style="padding:7px 10px;text-align:center">${esc(r.jumlah_pelaku)||'-'}</td>
      <td style="padding:7px 10px">${esc(r.barang_bukti)||'-'}</td>
      <td style="padding:7px 10px">${esc(r.tindakan)||'-'}</td>
      <td style="padding:7px 10px">${esc(r.nama_penemu)||'-'}</td>
      <td style="padding:7px 10px;text-align:center;white-space:nowrap">
        <button onclick="editKejadian('${r.id}')"
          style="background:#1976D2;color:#fff;border:none;border-radius:6px;padding:3px 9px;cursor:pointer;font-size:11px;margin-right:4px"
          title="Edit kejadian ini">
          <i class="ti ti-pencil"></i>
        </button>
        <button onclick="hapusKejadian('${r.id}')"
          style="background:#C00000;color:#fff;border:none;border-radius:6px;padding:3px 9px;cursor:pointer;font-size:11px"
          title="Hapus kejadian ini">
          <i class="ti ti-trash"></i>
        </button>
      </td>
    </tr>`;
  });
  html += '</tbody></table>';
  el.innerHTML = html;
}

async function simpanKejadian(){
  const tgl    = document.getElementById('wiz_tgl').value;
  const lokasi = document.getElementById('wiz_lokasi').value;
  const jenis  = document.getElementById('wiz_jenis').value;
  const desk   = document.getElementById('wiz_deskripsi').value.trim();
  if(!tgl||!lokasi||!jenis||!desk){
    showToast('Data tidak lengkap. Kembali dan isi semua field wajib!'); return;
  }
  const body = {
    tanggal:        tgl,
    jam:            document.getElementById('wiz_jam').value,
    lokasi:         lokasi,
    jenis_kejadian: jenis,
    deskripsi:      desk,
    jumlah_pelaku:  document.getElementById('wiz_pelaku').value.trim(),
    barang_bukti:   document.getElementById('wiz_bb').value.trim(),
    tindakan:       document.getElementById('wiz_tindakan').value.trim(),
    nama_penemu:    document.getElementById('wiz_penemu').value.trim(),
  };
  const isEdit = !!wizEditId;
  if(isEdit) body.id = wizEditId;
  const url = isEdit ? '/api/kejadian/edit' : '/api/kejadian/save';
  try {
    const res  = await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
    const data = await res.json();
    if(data.ok){
      showToast(isEdit ? 'Kejadian berhasil diupdate!' : 'Kejadian berhasil disimpan!');
      wizEditId = null;
      // Reset wizard
      document.getElementById('wiz_deskripsi').value='';
      document.getElementById('wiz_pelaku').value='';
      document.getElementById('wiz_bb').value='';
      document.getElementById('wiz_tindakan').value='';
      document.getElementById('wiz_penemu').value='';
      document.getElementById('wiz_jenis').value='';
      document.querySelectorAll('#wizJenisGrid button').forEach(b=>{
        b.style.borderColor='#e2e8f0'; b.style.background='#fff'; b.style.color='#64748b';
      });
      setWizStep(1);
      muatKejadian();
    } else {
      showToast('Gagal menyimpan: '+(data.error||'Server error'));
    }
  } catch(e){
    showToast('Koneksi gagal: '+e.message+'. Pastikan app.py masih berjalan.');
  }
}

async function hapusKejadian(id){
  if(!confirm('Hapus kejadian ini?')) return;
  try {
    const res  = await fetch('/api/kejadian/hapus',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})});
    const data = await res.json();
    if(data.ok){ showToast('Kejadian dihapus.'); muatKejadian(); }
    else showToast('Gagal menghapus: '+(data.error||''));
  } catch(e){
    showToast('Koneksi gagal: '+e.message);
  }
}

function editKejadian(id){
  const r = _kjdRows[id];
  if(!r){ showToast('Data tidak ditemukan.'); return; }
  wizEditId = id;
  // Pre-fill semua field wizard
  document.getElementById('wiz_tgl').value = r.tanggal || '';
  document.getElementById('wiz_jam').value = r.jam     || '';
  // Pilih lokasi dengan loop — lebih aman dari sekadar set .value
  const selLok = document.getElementById('wiz_lokasi');
  const lokasiVal = (r.lokasi || '').trim();
  selLok.selectedIndex = 0; // reset dulu
  for(let i = 0; i < selLok.options.length; i++){
    if(selLok.options[i].value.trim() === lokasiVal){
      selLok.selectedIndex = i; break;
    }
  }
  // Highlight pilihan jenis
  document.getElementById('wiz_jenis').value = r.jenis_kejadian || '';
  document.querySelectorAll('#wizJenisGrid button').forEach(b=>{
    if(b.dataset.jenis === r.jenis_kejadian){
      b.style.borderColor='#1976D2'; b.style.background='#EEF4FC'; b.style.color='#1976D2';
    } else {
      b.style.borderColor='#e2e8f0'; b.style.background='#fff'; b.style.color='#64748b';
    }
  });
  document.getElementById('wiz_deskripsi').value = r.deskripsi      || '';
  document.getElementById('wiz_pelaku').value    = r.jumlah_pelaku  || '';
  document.getElementById('wiz_bb').value        = r.barang_bukti   || '';
  document.getElementById('wiz_tindakan').value  = r.tindakan       || '';
  document.getElementById('wiz_penemu').value    = r.nama_penemu    || '';
  // Tampilkan label di banner
  document.getElementById('wizEditLabel').textContent =
    'Mode Edit — ' + (r.jenis_kejadian||'Kejadian') + ' (' + (r.tanggal||'') + ')';
  setWizStep(1);
  // Scroll ke atas form
  document.getElementById('wizStepsBar').scrollIntoView({behavior:'smooth', block:'start'});
  showToast('Data kejadian dimuat — silakan edit lalu klik Update.');
}

function batalEdit(){
  wizEditId = null;
  // Reset semua field
  const now2 = new Date();
  document.getElementById('wiz_tgl').value   = today;
  document.getElementById('wiz_jam').value   = now2.toTimeString().slice(0,5);
  document.getElementById('wiz_lokasi').selectedIndex = 0;
  document.getElementById('wiz_deskripsi').value = '';
  document.getElementById('wiz_pelaku').value    = '';
  document.getElementById('wiz_bb').value        = '';
  document.getElementById('wiz_tindakan').value  = '';
  document.getElementById('wiz_penemu').value    = '';
  document.getElementById('wiz_jenis').value     = '';
  document.querySelectorAll('#wizJenisGrid button').forEach(b=>{
    b.style.borderColor='#e2e8f0'; b.style.background='#fff'; b.style.color='#64748b';
  });
  setWizStep(1);
  showToast('Edit dibatalkan.');
}

// ── DASHBOARD STATISTIK ───────────────────────────────────────────

let _dashCharts = {};

async function inisialisasiDashboard(){
  try {
    const res  = await fetch('/api/dashboard/stats');
    const data = await res.json();
    renderDashboard(data);
  } catch(e){ console.warn('Dashboard gagal dimuat:', e); }
}

function renderDashboard(d){
  // Stat cards
  document.getElementById('dashTotal').textContent    = d.total      || 0;
  document.getElementById('dashBulanIni').textContent = d.bulan_ini  || 0;

  // Warna per jenis
  const JENIS_COLORS = {
    'Pencurian Sawit':'#ef4444','Pencurian Aset':'#6366f1',
    'Pencurian Lainnya':'#a855f7','Penyusupan':'#f59e0b',
    'Kebakaran':'#f97316','Kecelakaan Kerja':'#ec4899',
    'Kecelakaan':'#ec4899',  // data lama sebelum label diseragamkan
    'Tindak Kekerasan':'#dc2626','Vandalisme':'#78716c',
    'Pelanggaran Ketertiban':'#06b6d4','Lainnya':'#64748b',
  };
  const getColor = (label, i) =>
    JENIS_COLORS[label] || ['#1976D2','#10b981','#f59e0b','#ef4444','#8b5cf6','#06b6d4'][i%6];

  // Helper: hancurkan chart lama lalu buat baru
  function makeChart(id, cfg){
    if(_dashCharts[id]){ _dashCharts[id].destroy(); delete _dashCharts[id]; }
    const ctx = document.getElementById(id);
    if(!ctx) return;
    _dashCharts[id] = new Chart(ctx, cfg);
  }

  // Chart 1: Per bulan (bar)
  makeChart('chartPerBulan', {
    type: 'bar',
    data: {
      labels: d.per_bulan.labels,
      datasets:[{
        label:'Jumlah Kejadian',
        data: d.per_bulan.data,
        backgroundColor:'rgba(25,118,210,.7)',
        borderColor:'#1976D2',
        borderWidth:1,
        borderRadius:6,
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false,
      plugins:{legend:{display:false}},
      scales:{y:{beginAtZero:true,ticks:{stepSize:1},grid:{color:'#E8F0FB'}},
              x:{grid:{display:false}}},
    }
  });

  // Chart 2: Per jenis (doughnut)
  const jenisColors = (d.per_jenis.labels||[]).map((l,i)=>getColor(l,i));
  makeChart('chartPerJenis', {
    type: 'doughnut',
    data: {
      labels: d.per_jenis.labels,
      datasets:[{
        data: d.per_jenis.data,
        backgroundColor: jenisColors,
        borderWidth:2, borderColor:'#fff',
        hoverOffset:8,
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false,
      plugins:{
        legend:{position:'bottom', labels:{padding:12,font:{size:11}}},
        tooltip:{callbacks:{label:ctx=>`${ctx.label}: ${ctx.parsed} kejadian`}},
      },
      cutout:'58%',
    }
  });

  // Chart 3: Per lokasi (horizontal bar)
  makeChart('chartPerLokasi', {
    type: 'bar',
    data: {
      labels: d.per_lokasi.labels,
      datasets:[{
        label:'Jumlah',
        data: d.per_lokasi.data,
        backgroundColor: (d.per_lokasi.labels||[]).map((_,i)=>
          ['#1976D2','#10b981','#f59e0b','#ef4444','#8b5cf6','#06b6d4','#ec4899','#f97316','#64748b'][i%9]
        ),
        borderRadius:5,
        borderWidth:0,
      }]
    },
    options:{
      indexAxis:'y',
      responsive:true, maintainAspectRatio:false,
      plugins:{legend:{display:false}},
      scales:{x:{beginAtZero:true,ticks:{stepSize:1},grid:{color:'#E8F0FB'}},
              y:{grid:{display:false}}},
    }
  });
}

inisialisasiKejadian();
</script>


</body>
</html>"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args): pass  # Silent

    def do_GET(self):
        import traceback as _tb
        try:
            parsed = urlparse(self.path)
            path   = parsed.path
            qs     = parse_qs(parsed.query)

            if path == '/':
                self._html(HTML_PAGE)

            elif path == '/api/proses_harian':
                tgl = qs.get('tgl',[''])[0]
                if not tgl:
                    self._json({'error':'Tanggal kosong'})
                    return
                print(f"\n[HARIAN] Memproses tanggal {tgl}...")
                results = proses_semua_lokasi(tgl)
                gabungan = None
                tgl_str  = tgl.replace('-','')
                gf = OUTPUT_DIR / 'harian' / tgl[:7] / tgl / f"REKAP_GABUNGAN_SEMUA_LOKASI_{tgl_str}.xlsx"
                if gf.exists(): gabungan = str(gf)
                safe = []
                for r in results:
                    safe.append({k:v for k,v in r.items() if k not in ('master','absen_detail','traceback','patroli_raw')})
                self._json({'results': safe, 'gabungan': gabungan})

            elif path == '/api/proses_mingguan':
                dari   = qs.get('dari',[''])[0]
                sampai = qs.get('sampai',[''])[0]
                if not dari or not sampai:
                    self._json({'error': 'Tanggal dari/sampai tidak boleh kosong'})
                    return
                print(f"\n[MINGGUAN] Memproses {dari} s.d. {sampai}...")
                result = proses_mingguan(dari, sampai)
                self._json(result)

            elif path == '/api/proses_bulanan':
                bln = qs.get('bln',[''])[0]
                if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', bln, re.ASCII):
                    self._json({'error': 'Parameter bulan tidak valid (format YYYY-MM)'})
                    return
                y,m = bln.split('-')
                print(f"\n[BULANAN] Memproses {bln}...")
                result = proses_bulanan(int(y), int(m))
                self._json(result)

            elif path == '/api/rekap_tidak_patroli':
                dari   = qs.get('dari',[''])[0]
                sampai = qs.get('sampai',[''])[0]
                if not dari or not sampai:
                    self._json({'error':'Tanggal tidak lengkap'})
                    return
                print(f"\n[TIDAK PATROLI] Menganalisis {dari} s.d. {sampai}...")
                result = buat_rekap_tidak_patroli(dari, sampai)
                self._json(result)

            elif path == '/api/keterangan_default':
                data = load_keterangan_default_lokasi()
                lokasi_list = [cfg['nama'] for cfg in LOKASI_CONFIG]
                rows = [{'lokasi': l, 'keterangan': data.get(l.upper(), '')} for l in lokasi_list]
                self._json({'rows': rows})

            elif path == '/api/keterangan':
                tgl = qs.get('tgl',[''])[0]
                ket_map = load_keterangan()
                rows = []
                for (nik, t), ket in ket_map.items():
                    if not tgl or t == tgl:
                        rows.append({'nik': nik, 'tanggal': t, 'keterangan': ket})
                self._json({'rows': rows})

            elif path == '/api/kejadian':
                dari   = qs.get('dari',[''])[0]
                sampai = qs.get('sampai',[''])[0]
                rows   = load_kejadian(dari or None, sampai or None)
                self._json({'rows': rows, 'jenis_list': JENIS_KEJADIAN_LIST,
                            'lokasi_list': [c['nama'] for c in LOKASI_CONFIG]})

            elif path == '/api/dashboard/stats':
                self._json(dashboard_stats())

            elif path == '/api/scan':
                self._json(scan_input_folder())

            elif path == '/api/open_output':
                import subprocess
                out = str(OUTPUT_DIR)
                if sys.platform == 'win32': os.startfile(out)
                elif sys.platform == 'darwin': subprocess.Popen(['open', out])
                else: subprocess.Popen(['xdg-open', out])
                self._json({'ok': True})

            else:
                self.send_response(404)
                self.end_headers()

        except Exception as _e:
            err_msg = str(_e)
            err_tb  = _tb.format_exc()
            print(f"[ERROR] do_GET {self.path}\n{err_tb}")
            try:
                self._json({'error': err_msg, 'detail': err_tb})
            except Exception:
                pass

    def do_POST(self):
        import traceback as _tb
        parsed = urlparse(self.path)
        path   = parsed.path
        length = int(self.headers.get('Content-Length', 0))
        try:
            body = json.loads(self.rfile.read(length)) if length else {}
        except Exception as _je:
            self._json({'ok': False, 'error': f'Request body tidak valid JSON: {_je}'})
            return

        try:
            if path == '/api/keterangan/save':
                # Simpan atau update 1 entri keterangan
                nik = str(body.get('nik','')).strip()
                tgl = str(body.get('tanggal','')).strip()
                ket = str(body.get('keterangan','')).strip()
                if not nik or not tgl:
                    self._json({'ok': False, 'error': 'NIK dan tanggal wajib diisi'})
                    return
                import csv
                f = INPUT_DIR / 'keterangan_tabel3.csv'
                # Baca semua, update jika ada, tambah jika baru
                rows = []
                found = False
                if f.exists():
                    with open(f, encoding='utf-8-sig', newline='') as fh:
                        for r in csv.DictReader(fh):
                            if r.get('NIK','').strip() == nik and r.get('Tanggal','').strip() == tgl:
                                if ket:  # update
                                    r['Keterangan'] = ket
                                else:    # hapus (keterangan kosong = delete)
                                    found = True
                                    continue
                                found = True
                            rows.append(r)
                if not found and ket:
                    rows.append({'NIK': nik, 'Tanggal': tgl, 'Keterangan': ket})
                with open(f, 'w', encoding='utf-8-sig', newline='') as fh:
                    w = csv.DictWriter(fh, fieldnames=['NIK','Tanggal','Keterangan'])
                    w.writeheader()
                    w.writerows(rows)
                self._json({'ok': True})

            elif path == '/api/keterangan_default/save':
                # Simpan keterangan default untuk 1 lokasi
                import csv
                lok = str(body.get('lokasi', '')).strip()
                ket = str(body.get('keterangan', '')).strip()
                if not lok:
                    self._json({'ok': False, 'error': 'Lokasi wajib diisi'})
                    return
                f = INPUT_DIR / 'keterangan_default_lokasi.csv'
                rows = []
                found = False
                if f.exists():
                    with open(f, encoding='utf-8-sig', newline='') as fh:
                        for r in csv.DictReader(fh):
                            if r.get('Lokasi','').strip().upper() == lok.upper():
                                r['Keterangan_Default'] = ket
                                found = True
                            rows.append(r)
                if not found:
                    rows.append({'Lokasi': lok, 'Keterangan_Default': ket})
                with open(f, 'w', encoding='utf-8-sig', newline='') as fh:
                    w = csv.DictWriter(fh, fieldnames=['Lokasi','Keterangan_Default'])
                    w.writeheader()
                    w.writerows(rows)
                self._json({'ok': True})

            elif path == '/api/kejadian/save':
                err = _validasi_kejadian(body)
                if err:
                    self._json({'ok': False, 'error': err})
                    return
                new_id = save_kejadian(body)
                self._json({'ok': True, 'id': new_id})

            elif path == '/api/kejadian/hapus':
                kjd_id = str(body.get('id','')).strip()
                ok = hapus_kejadian(kjd_id)
                self._json({'ok': ok, 'error': None if ok else 'ID kejadian tidak ditemukan'})

            elif path == '/api/kejadian/edit':
                kjd_id = str(body.get('id','')).strip()
                err = _validasi_kejadian(body)
                if err:
                    self._json({'ok': False, 'error': err})
                    return
                ok = edit_kejadian(kjd_id, body)
                self._json({'ok': ok, 'error': None if ok else 'ID kejadian tidak ditemukan'})

            elif path == '/api/upload_file':
                # Upload file dari n8n/Google Drive ke folder input
                import base64
                err = _cek_token(body.get('token', ''))
                if err:
                    self._json({'ok': False, 'error': err})
                    return
                filename    = str(body.get('filename', '')).strip()
                tanggal     = str(body.get('tanggal', '')).strip()
                content_b64 = str(body.get('content_base64', '')).strip()
                if not filename or not tanggal or not content_b64:
                    self._json({'ok': False, 'error': 'filename, tanggal, content_base64 wajib diisi'})
                    return
                file_path, err = _safe_upload_target(filename, tanggal)
                if err:
                    self._json({'ok': False, 'error': err})
                    return
                file_path.parent.mkdir(parents=True, exist_ok=True)
                with open(file_path, 'wb') as f:
                    f.write(base64.b64decode(content_b64))
                print(f"[UPLOAD] {filename} → {file_path}")
                self._json({'ok': True, 'path': str(file_path)})

            elif path == '/api/trigger_harian':
                # Trigger proses harian dari n8n
                err = _cek_token(body.get('token', ''))
                if err:
                    self._json({'ok': False, 'error': err})
                    return
                tgl = str(body.get('tanggal', '')).strip()
                if not tgl:
                    self._json({'ok': False, 'error': 'Tanggal kosong'})
                    return
                print(f"\n[TRIGGER] Proses harian {tgl} dari n8n...")
                results = proses_semua_lokasi(tgl)
                tgl_str = tgl.replace('-','')
                gf = OUTPUT_DIR / 'harian' / tgl[:7] / tgl / f"REKAP_GABUNGAN_SEMUA_LOKASI_{tgl_str}.xlsx"
                gabungan = str(gf) if gf.exists() else None
                safe = []
                for r in results:
                    safe.append({k:v for k,v in r.items()
                                 if k not in ('master','absen_detail','traceback','patroli_raw')})
                self._json({'ok': True, 'results': safe, 'gabungan': gabungan})

            else:
                self.send_response(404)
                self.end_headers()

        except Exception as _e:
            err_msg = str(_e)
            err_tb  = _tb.format_exc()
            print(f"[ERROR] do_POST {self.path}\n{err_tb}")
            try:
                self._json({'ok': False, 'error': err_msg, 'detail': err_tb})
            except Exception:
                pass

    def _html(self, content):
        b = content.encode()
        self.send_response(200)
        self.send_header('Content-Type','text/html; charset=utf-8')
        self.send_header('Content-Length', len(b))
        self.end_headers()
        self.wfile.write(b)

    def _json(self, data):
        b = json.dumps(data, ensure_ascii=False, default=str).encode()
        self.send_response(200)
        self.send_header('Content-Type','application/json')
        self.send_header('Content-Length', len(b))
        self.end_headers()
        self.wfile.write(b)


def run():
    PORT = int(os.environ.get('PORT', 5000))
    # Fix encoding untuk Windows console
    if sys.stdout and hasattr(sys.stdout, 'reconfigure'):
        try: sys.stdout.reconfigure(encoding='utf-8')
        except Exception: pass
    # Lokal: bind 127.0.0.1 agar tidak terekspos ke jaringan (WiFi kantor/umum).
    # Cloud (Railway) set env PORT → wajib 0.0.0.0. Butuh akses LAN? set env HOST=0.0.0.0
    host = os.environ.get('HOST') or ('0.0.0.0' if os.environ.get('PORT') else '127.0.0.1')
    server = HTTPServer((host, PORT), Handler)
    print(f"REKAP ABSENSI — Server berjalan di http://localhost:{PORT}")
    # Buka browser hanya jika bukan di Railway (tidak ada env PORT)
    if not os.environ.get('PORT'):
        threading.Timer(1.5, lambda: webbrowser.open(f'http://localhost:{PORT}')).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer dihentikan.")


if __name__ == '__main__':
    run()
