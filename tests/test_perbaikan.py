"""
Tes untuk perbaikan audit 2026-07-09 — REKAP .
Jalankan: python tests\test_perbaikan.py   (dari folder proyek)
Pakai unittest bawaan Python, tidak butuh pytest.
"""
import sys
import unittest
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
import app
from openpyxl import Workbook


def _buat_file_patroli_xlsx(path, nik, tanda='V', jam='07:00:00'):
    """Bikin file patroli mini format TIME: baris0=header, baris1=jam, baris2+=data."""
    wb = Workbook()
    ws = wb.active
    ws.append(['NIK', 'Plant', 'Nama', 'Tanggal'])
    ws.append([None, None, None, jam])
    ws.append([nik, 'PLANT-X', 'Budi Test', tanda])
    wb.save(str(path))


def _semua_nilai_sheet(ws):
    vals = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                vals.append(str(cell.value))
    return vals


class TestParsePatroliNikMap(unittest.TestCase):
    """Bug: tanda patroli anggota ber-NIK ganda (A. vs ABC.) tidak dipetakan
    ke NIK kanonis, sehingga anggota bisa salah vonis 'Tidak Patroli'."""

    def test_nik_alternatif_dipetakan_ke_kanonis(self):
        with tempfile.TemporaryDirectory() as td:
            f = Path(td) / 'PATROLI_TEST_1.xlsx'
            _buat_file_patroli_xlsx(f, nik='A.0101-238')
            hasil = app.parse_patroli(
                f, None, valid_niks={'ABC.0101-150'}, sistem_shift='3_SHIFT',
                nik_map={'A.0101-238': 'ABC.0101-150'},
            )
            self.assertTrue(hasil['ABC.0101-150']['patroli_pagi'],
                            'Tanda patroli NIK alternatif harus tercatat di NIK kanonis')
            self.assertIn(7, hasil['ABC.0101-150']['jam_valid'])

    def test_tanpa_nik_map_tetap_jalan(self):
        with tempfile.TemporaryDirectory() as td:
            f = Path(td) / 'PATROLI_TEST_1.xlsx'
            _buat_file_patroli_xlsx(f, nik='ABC.0001')
            hasil = app.parse_patroli(f, None, valid_niks={'ABC.0001'},
                                      sistem_shift='3_SHIFT')
            self.assertTrue(hasil['ABC.0001']['patroli_pagi'])


class TestSafeUploadTarget(unittest.TestCase):
    """Bug keamanan: /api/upload_file tidak menyaring nama file → path traversal."""

    def test_nama_file_normal_diterima(self):
        path, err = app._safe_upload_target('ABSEN_LOKASI DUA.xlsx', '2026-07-09')
        self.assertIsNone(err)
        self.assertEqual(path.name, 'ABSEN_LOKASI DUA.xlsx')
        harian = (app.INPUT_DIR / 'harian').resolve()
        self.assertTrue(str(path.resolve()).startswith(str(harian)),
                        'File upload harus berada di dalam input/harian/')

    def test_path_traversal_ditolak(self):
        for jahat in (r'..\..\evil.xlsx', '../evil.xlsx', 'sub/dir.xlsx', 'a\\b.xlsx'):
            path, err = app._safe_upload_target(jahat, '2026-07-09')
            self.assertIsNotNone(err, f'{jahat!r} harus ditolak')
            self.assertIsNone(path)

    def test_ekstensi_selain_excel_ditolak(self):
        path, err = app._safe_upload_target('evil.py', '2026-07-09')
        self.assertIsNotNone(err)

    def test_tanggal_salah_format_ditolak(self):
        for t in ('2026-7-9', '09-07-2026', '', 'abcd-ef-gh'):
            path, err = app._safe_upload_target('ABSEN_A.xlsx', t)
            self.assertIsNotNone(err, f'tanggal {t!r} harus ditolak')


class TestValidasiKejadian(unittest.TestCase):
    """Bug: server menerima kejadian kosong (validasi hanya di frontend)."""

    def _lengkap(self):
        return {'tanggal': '2026-07-09', 'lokasi': 'LOKASI DUA',
                'jenis_kejadian': 'Pencurian Sawit', 'deskripsi': 'Tes'}

    def test_data_lengkap_lolos(self):
        self.assertIsNone(app._validasi_kejadian(self._lengkap()))

    def test_field_wajib_kosong_ditolak(self):
        for k in ('tanggal', 'lokasi', 'jenis_kejadian', 'deskripsi'):
            d = self._lengkap()
            d[k] = '  '
            self.assertIsNotNone(app._validasi_kejadian(d), f'{k} kosong harus ditolak')

    def test_tanggal_format_salah_ditolak(self):
        d = self._lengkap()
        d['tanggal'] = '09/07/2026'
        self.assertIsNotNone(app._validasi_kejadian(d))


class TestKeteranganMasukExcel(unittest.TestCase):
    """Bug: keterangan manual & default lokasi tidak pernah muncul di Excel Tabel 3."""

    BERMASALAH = [
        {'tanggal': '2026-05-01', 'lokasi': 'LOKASI DUA', 'nik': 'ABC.1',
         'nama': 'Budi', 'shift': 'PAGI', 'alasan': 'Tidak Patroli'},
        {'tanggal': '2026-05-01', 'lokasi': 'LOKASI TIGA', 'nik': 'ABC.2',
         'nama': 'Cahyo', 'shift': 'MALAM', 'alasan': 'Tidak Check-Out'},
    ]
    KET_MAP = {('ABC.1', '2026-05-01'): 'HP rusak, tidak bisa scan'}
    KET_DEF = {'LOKASI TIGA': 'Kendala sinyal di area kebun'}

    def test_tabel3_ringkasan_ada_keterangan(self):
        wb = Workbook()
        app._tabel3_sheet(wb, list(self.BERMASALAH), label='TES T3',
                          ket_map=dict(self.KET_MAP), ket_def=dict(self.KET_DEF))
        vals = _semua_nilai_sheet(wb['TES T3'])
        self.assertIn('KETERANGAN', vals, 'Header KETERANGAN harus ada di Tabel 3')
        self.assertTrue(any('HP rusak' in v for v in vals),
                        'Keterangan manual harus muncul')
        self.assertTrue(any('Kendala sinyal' in v for v in vals),
                        'Keterangan default lokasi harus jadi fallback')

    def test_tabel3_harian_ada_keterangan(self):
        wb = Workbook()
        ws = wb.active
        results = [{'nama': 'LOKASI DUA',
                    'shift_pagi': {'bermasalah': [self.BERMASALAH[0]]},
                    'shift_siang': {}, 'shift_malam': {}},
                   {'nama': 'LOKASI TIGA',
                    'shift_pagi': {}, 'shift_siang': {},
                    'shift_malam': {'bermasalah': [self.BERMASALAH[1]]}}]
        app._tabel3_tidak_patroli(ws, results, 1, '2026-05-01',
                                  ket_map=dict(self.KET_MAP), ket_def=dict(self.KET_DEF))
        vals = _semua_nilai_sheet(ws)
        self.assertIn('KETERANGAN', vals)
        self.assertTrue(any('HP rusak' in v for v in vals))
        self.assertTrue(any('Kendala sinyal' in v for v in vals))


class TestGetShift(unittest.TestCase):
    """Regresi: batas jam shift tidak boleh bergeser."""

    def test_3_shift(self):
        kasus = [(5, 'MALAM'), (6, 'PAGI'), (14, 'PAGI'), (15, 'SIANG'),
                 (22, 'SIANG'), (23, 'MALAM'), (0, 'MALAM')]
        for jam, harap in kasus:
            self.assertEqual(app.get_shift(jam, '3_SHIFT'), harap, f'jam {jam}')

    def test_2_shift(self):
        kasus = [(5, 'MALAM'), (6, 'PAGI'), (17, 'PAGI'), (18, 'MALAM')]
        for jam, harap in kasus:
            self.assertEqual(app.get_shift(jam, '2_SHIFT'), harap, f'jam {jam}')

# ── Tes token API (perbaikan 2026-08-21) ────────────────────
import os as _os
import re as _re
from unittest import mock as _mock


class TestCekToken(unittest.TestCase):
    """Token endpoint otomatis (/api/upload_file, /api/trigger_harian) wajib
    datang dari environment variable API_TOKEN. Tidak boleh ada token bawaan
    yang tertanam di dalam kode."""

    def test_tanpa_env_endpoint_dinonaktifkan(self):
        with _mock.patch.dict(_os.environ, {}, clear=True):
            pesan = app._cek_token('apa saja')
            self.assertIsNotNone(pesan)
            self.assertIn('API_TOKEN', pesan)

    def test_env_kosong_atau_spasi_tetap_ditolak(self):
        for nilai in ('', '   '):
            with _mock.patch.dict(_os.environ, {'API_TOKEN': nilai}, clear=True):
                self.assertIsNotNone(app._cek_token(nilai))

    def test_token_benar_lolos(self):
        with _mock.patch.dict(_os.environ, {'API_TOKEN': 'rahasia-uji-123'}, clear=True):
            self.assertIsNone(app._cek_token('rahasia-uji-123'))

    def test_token_salah_ditolak(self):
        with _mock.patch.dict(_os.environ, {'API_TOKEN': 'rahasia-uji-123'}, clear=True):
            self.assertEqual(app._cek_token('rahasia-uji-124'), 'Token tidak valid')

    def test_spasi_di_ujung_dimaafkan(self):
        """n8n kadang mengirim token dengan newline/spasi ikut terbawa."""
        with _mock.patch.dict(_os.environ, {'API_TOKEN': 'rahasia-uji-123'}, clear=True):
            self.assertIsNone(app._cek_token('  rahasia-uji-123' + chr(10)))

    def test_token_non_ascii_tidak_bikin_error(self):
        """compare_digest atas str non-ASCII melempar TypeError → harus dibanding sbg bytes."""
        sandi = 'sandi-üñî-✓'
        with _mock.patch.dict(_os.environ, {'API_TOKEN': sandi}, clear=True):
            self.assertIsNone(app._cek_token(sandi))
            self.assertEqual(app._cek_token('sandi-lain'), 'Token tidak valid')

    def test_token_bukan_string_ditolak_tanpa_error(self):
        with _mock.patch.dict(_os.environ, {'API_TOKEN': 'rahasia-uji-123'}, clear=True):
            for aneh in (None, 12345, [], {'a': 1}, True):
                self.assertEqual(app._cek_token(aneh), 'Token tidak valid',
                                 f'input aneh: {aneh!r}')

    def test_tidak_ada_token_bawaan_di_kode(self):
        """Penjaga regresi: jangan sampai nilai bawaan token muncul lagi."""
        sumber = Path(app.__file__).read_text(encoding='utf-8')
        self.assertNotIn('-rahasia', sumber)
        cocok = _re.search(r"API_TOKEN'\s*,\s*'[^']+'", sumber)
        self.assertIsNone(cocok, f'ada nilai bawaan API_TOKEN: {cocok.group(0) if cocok else ""}')



if __name__ == '__main__':
    unittest.main(verbosity=2)
