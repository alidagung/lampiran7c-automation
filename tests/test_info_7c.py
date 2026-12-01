"""Nama Pengguna Layanan & Tanggal Pengujian Lampiran 7C diisi otomatis."""
import io
import os
import sys
from datetime import date
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main as m

INPUT = Path(__file__).resolve().parent.parent / "input"


def _teks(doc_bytes):
    doc = Document(io.BytesIO(doc_bytes))
    return "\n".join(p.text for p in doc.paragraphs)


def _uat(nama):
    hasil = sorted(INPUT.glob(f"UAT Script*{nama}*.xlsx"))
    if not hasil:
        pytest.skip(f"file contoh {nama} tidak ada")
    return hasil[0]


class TestFormatTanggal7C:
    def test_format(self):
        assert m.format_tanggal_7c(date(2026, 9, 4)) == "04 September 2026"
        assert m.format_tanggal_7c(date(2026, 7, 30)) == "30 Juli 2026"


class TestInfo7C:
    def test_diisi_dari_parameter(self):
        profile = m.PRODUCT_PROFILES["FT_VA"]
        data = {name: [None] * count for name, count in profile["sections"]}
        data[profile["sections"][0][0]][0] = {
            "no": 1, "no_full": "1.1", "service": "X", "scenario": "Y",
            "expected_result": "Z", "request": "req", "response": "resp",
            "result": "PASS", "notes": "",
        }
        doc = m.build_lampiran_document(data, profile=profile, pengguna_layanan="PT Contoh Mitra",
                                        tanggal_pengujian=date(2026, 7, 30))
        teks = "\n".join(p.text for p in doc.paragraphs)
        assert "Nama Pengguna Layanan : PT Contoh Mitra" in teks
        assert "Tanggal Pengujian     : 30 Juli 2026" in teks

    @pytest.mark.parametrize("nama, pt", [
        ("Pipo", "PT Fintech Bina Bangsa"),
        ("Kirimo", "PT Sender Integrasi Digital"),
    ])
    def test_otomatis_dari_judul(self, nama, pt):
        src = _uat(nama)
        out = m.convert_uat_to_lampiran_bytes(src.read_bytes(), tanggal_pengujian=date(2026, 9, 4))
        teks = _teks(out[0])
        assert f"Nama Pengguna Layanan : {pt}" in teks
        assert "Tanggal Pengujian     : 04 September 2026" in teks

    def test_tanpa_tanggal_pakai_hari_ini(self):
        src = _uat("Pipo")
        teks = _teks(m.convert_uat_to_lampiran_bytes(src.read_bytes())[0])
        assert f"Tanggal Pengujian     : {m.format_tanggal_7c(date.today())}" in teks


class TestSiapDitesButuhKonfirmasi:
    """Siap dites / Butuh konfirmasi: log -> Request/Response; catatan -> Notes."""

    LOG = ('URL:\nhttps://x/api\n\nHeaders:\nA: b\n\nRequest Body:\n{"a": 1}\n\n'
           'Response:\n{"ok": 1}')

    def _map(self, hasil, remarks):
        uat = {"Balance Services": [{
            "nomor_kasus_tes": "1.1", "langkah_tes": "x", "hasil_aktual": hasil,
            "hasil_diharapkan": "", "nama_modul": "Balance Inquiry", "remarks": remarks}]}
        data = m.map_uat_to_lampiran(uat, profile=m.PRODUCT_PROFILES["FT_VA"], sembunyikan_api_tidak_digunakan=False)
        return next(r for rows in data.values() for r in rows if r)

    @pytest.mark.parametrize("hasil", ["Siap dites", "Butuh konfirmasi"])
    def test_ada_log_dilampirkan_ke_request_response(self, hasil):
        r = self._map(hasil, self.LOG)
        assert "https://x/api" in r["request"] and '"ok"' in r["response"]
        assert r["notes"] == "" and r["result"] == "N/A"

    @pytest.mark.parametrize("hasil", ["Siap dites", "Butuh konfirmasi"])
    def test_hanya_catatan_masuk_notes(self, hasil):
        r = self._map(hasil, "Menunggu update fixing dari vendor.")
        assert r["request"] == "" and r["response"] == ""
        assert r["notes"] == "Menunggu update fixing dari vendor."
        assert r["result"] == "N/A"

    def test_remark_kosong_notes_kosong(self):
        r = self._map("Siap dites", "")
        assert (r["request"], r["response"], r["notes"]) == ("", "", "")


class TestNotesTidakDites:
    def _map(self, hasil, remarks):
        return TestSiapDitesButuhKonfirmasi._map(None, hasil, remarks)

    @pytest.mark.parametrize("hasil", ["Tidak dites", "Belum dites", "Siap dites", "Butuh konfirmasi"])
    def test_remark_kosong_notes_ikut_kosong(self, hasil):
        r = self._map(hasil, "")
        assert r["notes"] == "" and r["result"] == "N/A"

    def test_remark_ada_dipakai_apa_adanya(self):
        assert self._map("Tidak dites", "Tidak dites karena X.")["notes"] == "Tidak dites karena X."

    def test_notifikasi_remark_kosong(self):
        w = m.detect_anomalies({"nomor_kasus_tes": "7.1", "hasil_aktual": "Tidak dites", "remarks": ""})
        assert len(w) == 1 and "7.1" in w[0] and "Remarks kosong" in w[0]
        assert m.detect_anomalies({"nomor_kasus_tes": "7.1", "hasil_aktual": "Tidak dites",
                                   "remarks": "alasan"}) == []


class TestAlasanLevelApi:
    """Remarks case x.1 (API tidak dites) jadi Notes case lain yang Remarks-nya kosong."""

    def _rows(self, first_hasil, first_remark):
        return [
            {"nomor_kasus_tes": "1.1", "langkah_tes": "a", "hasil_aktual": first_hasil,
             "hasil_diharapkan": "", "nama_modul": "Any Service", "remarks": first_remark},
            {"nomor_kasus_tes": "1.2", "langkah_tes": "b", "hasil_aktual": "Belum dites",
             "hasil_diharapkan": "", "nama_modul": "Any Service", "remarks": ""},
            {"nomor_kasus_tes": "1.3", "langkah_tes": "c", "hasil_aktual": "Tidak dites",
             "hasil_diharapkan": "", "nama_modul": "Balance Inquiry", "remarks": "Alasan sendiri"},
        ]

    def _notes(self, rows):
        data, w = m.map_uat_to_lampiran({"Balance Services": rows}, collect_warnings=True,
                                        profile=m.PRODUCT_PROFILES["FT_VA"], sembunyikan_api_tidak_digunakan=False)
        r = data["API Balance Inquiry"]
        return [x["notes"] for x in r[:3]], w

    def test_alasan_x1_dipakai_untuk_remark_kosong(self):
        alasan = "Tidak dites karena Mitra tidak menggunakan Balance Services"
        notes, w = self._notes(self._rows("Belum dites", alasan))
        assert notes == [alasan, alasan, "Alasan sendiri"]
        assert not [x for x in w if "Remarks kosong" in x]

    def test_x1_berhasil_tidak_diwariskan(self):
        notes, _ = self._notes(self._rows("Berhasil", 'URL:\nhttps://x\n\nResponse:\n{"a":1}'))
        assert notes[1] == "" and notes[2] == "Alasan sendiri"

    def test_x1_tanpa_alasan_notes_kosong_dan_notifikasi(self):
        notes, w = self._notes(self._rows("Tidak dites", ""))
        assert notes[:2] == ["", ""]
        assert len([x for x in w if "Remarks kosong" in x]) == 2


class TestVariasiStatus:
    """Variasi penulisan status tidak dites: Remarks tetap pindah ke Notes."""

    VARIASI = ["N/A", "n/a", "NA", "Tidak di test", "Tidak ditest", "Tidak Di-Test", "Tidak dites\xa0",
               "TIDAK DITES", "Belum di test", "Belum ditest", "Not Tested", "Skip", "Siap di test",
               "Butuh Konfirmasi Mitra", "tidak di test", "Tdk di test", "blm dites"]

    @pytest.mark.parametrize("hasil", VARIASI)
    def test_kategori_na(self, hasil):
        assert m.kategori_status(hasil) == "N/A"
        assert m.map_result_value(hasil) == "N/A"

    @pytest.mark.parametrize("hasil, kat", [("Berhasil", "PASS"), ("PASS", "PASS"), ("Gagal", "NOT PASS"),
                                            ("Not Pass", "NOT PASS"), ("", ""), ("Lain", None)])
    def test_kategori_lain(self, hasil, kat):
        assert m.kategori_status(hasil) == kat

    @pytest.mark.parametrize("hasil", VARIASI)
    def test_remark_pindah_ke_notes(self, hasil):
        r = TestSiapDitesButuhKonfirmasi._map(None, hasil, "Tidak dites karena Mitra tidak menggunakan X")
        assert r["request"] == "" and r["response"] == ""
        assert r["notes"] == "Tidak dites karena Mitra tidak menggunakan X"
        assert r["result"] == "N/A"


class TestReferensiVeloka:
    """Remarks kosong -> Notes diambil dari referensi UAT Script Veloka."""

    REF = {"section": {"Transfer VA": {
        "alasan_api": "Tidak di test karena mitra tidak menggunakan Transfer Virtual Account",
        "kasus": [
            {"no": "7.1", "langkah": "Access Token Invalid",
             "remarks": "Tidak di test karena mitra tidak menggunakan Transfer Virtual Account"},
            {"no": "7.2", "langkah": "Unauthorized . Signature", "remarks": ""},
            {"no": "7.11", "langkah": "Input no Virtual Account tidak terdaftar",
             "remarks": "Tidak ditest karena sudah ada validasi saat inquiry"},
        ]}}}

    def _row(self, no, langkah):
        return {"nomor_kasus_tes": no, "langkah_tes": langkah}

    def test_remarks_kasus_yang_cocok(self):
        r = self._row("7.11", "Input no Virtual Account tidak terdaftar")
        assert m.notes_dari_referensi("Transfer VA", r, False, self.REF) == \
            "Tidak ditest karena sudah ada validasi saat inquiry"

    def test_alasan_api_hanya_bila_semua_case_tidak_dites(self):
        r = self._row("7.2", "Unauthorized . Signature")
        assert m.notes_dari_referensi("Transfer VA", r, True, self.REF).startswith("Tidak di test karena mitra")
        assert m.notes_dari_referensi("Transfer VA", r, False, self.REF) == ""
        r1 = self._row("7.1", "Access Token Invalid")
        assert m.notes_dari_referensi("Transfer VA", r1, False, self.REF) == ""

    def test_judul_skenario_beda_tidak_dipakai(self):
        r = self._row("7.11", "Skenario lain sama sekali")
        assert m.notes_dari_referensi("Transfer VA", r, True, self.REF) == ""

    def test_nomor_di_depan_judul_diabaikan(self):
        r = self._row("7.11", "18,9 Input no Virtual Account tidak terdaftar")
        assert m.notes_dari_referensi("Transfer VA", r, False, self.REF) != ""

    def test_file_referensi_ada_dan_dipakai(self):
        assert m.REFERENSI_NOTES.exists()
        rows = [{"nomor_kasus_tes": "7.%d" % i, "langkah_tes": l, "hasil_aktual": "Tidak dites",
                 "hasil_diharapkan": "", "nama_modul": "Inquiry", "remarks": ""}
                for i, l in [(1, "Access Token Invalid"), (11, "Input no Virtual Account tidak terdaftar")]]
        data, w = m.map_uat_to_lampiran({"Transfer VA": rows}, collect_warnings=True,
                                        profile=m.PRODUCT_PROFILES["FT_VA"], sembunyikan_api_tidak_digunakan=False)
        notes = [r["notes"] for rows_ in data.values() for r in rows_ if r]
        assert all(notes) and len(notes) == 2
        assert any("referensi UAT Script Veloka" in x for x in w)

    def test_bisa_dimatikan(self):
        rows = [{"nomor_kasus_tes": "7.11", "langkah_tes": "Input no Virtual Account tidak terdaftar",
                 "hasil_aktual": "Tidak dites", "hasil_diharapkan": "", "nama_modul": "Inquiry", "remarks": ""}]
        data = m.map_uat_to_lampiran({"Transfer VA": rows}, profile=m.PRODUCT_PROFILES["FT_VA"],
                                     pakai_referensi_notes=False, sembunyikan_api_tidak_digunakan=False)
        assert [r["notes"] for rs in data.values() for r in rs if r] == [""]


class TestCashbackBukanApi:
    """Cashback yang terbaca di bawah section SKNBI tidak boleh masuk/menimpa API SKN."""

    def _row(self, no, modul, langkah, hasil="Berhasil"):
        return {"nomor_kasus_tes": no, "langkah_tes": langkah, "hasil_aktual": hasil,
                "hasil_diharapkan": "", "nama_modul": modul,
                "remarks": 'URL:\nhttps://x\n\nHeaders:\nA: b\n\nRequest Body:\n{"a":1}\n\nResponse:\n{"b":1}'}

    def _skn(self, cashback_no):
        rows = [self._row(f"6.{i}", "Any Service", f"Skenario SKN {i}") for i in range(1, 4)]
        rows += [self._row(n, "Cashback", f"Cashback {n}", "Belum dites") for n in cashback_no]
        data, w = m.map_uat_to_lampiran({"SKNBI Transfer": rows}, collect_warnings=True,
                                        profile=m.PRODUCT_PROFILES["FT_VA"], sembunyikan_api_tidak_digunakan=False)
        return data["API SKNBI Transfer"], w

    @pytest.mark.parametrize("nomor", [("10.1", "10.2", "10.3"), ("1.1", "1.2", "1.3"),
                                       ("6.1", "6.2", "6.3")])
    def test_cashback_tidak_menimpa_skn(self, nomor):
        skn, w = self._skn(nomor)
        assert [r["scenario"] for r in skn[:3]] == ["Skenario SKN 1", "Skenario SKN 2", "Skenario SKN 3"]
        assert all("cashback" not in (r or {}).get("service", "").lower() for r in skn)
        assert len([x for x in w if "bukan bagian API" in x]) == 3

    def test_saring_nomor_depan_beda(self):
        rows = [{"nomor_kasus_tes": "6.1", "nama_modul": "A"}, {"nomor_kasus_tes": "6.2", "nama_modul": "A"},
                {"nomor_kasus_tes": "10.1", "nama_modul": "B"}]
        dipakai, dibuang = m._saring_case_section(rows)
        assert [r["nomor_kasus_tes"] for r in dipakai] == ["6.1", "6.2"]
        assert [r["nomor_kasus_tes"] for r in dibuang] == ["10.1"]


class TestNotifBerhasilTapiRemarkTidakDites:
    def _w(self, hasil, remarks, no="7.11"):
        return m.detect_anomalies({"nomor_kasus_tes": no, "hasil_aktual": hasil, "remarks": remarks})

    @pytest.mark.parametrize("remarks", [
        "Tidak ditest karena sudah ada validasi saat inquiry",
        "Tidak di test karena mitra tidak menggunakan X",
        "tidak dites", "Belum di-test, menunggu mitra"])
    def test_notifikasi_muncul(self, remarks):
        w = self._w("Berhasil", remarks)
        assert len(w) == 1 and "7.11" in w[0] and "seharusnya 'Tidak dites'" in w[0]

    def test_log_normal_tidak_dinotif(self):
        log = 'URL:\nhttps://x\n\nHeaders:\nA: b\n\nRequest Body:\n{"a":1}\n\nResponse:\n{"b":1}'
        assert not [x for x in self._w("Berhasil", log) if "seharusnya" in x]

    def test_catatan_lain_tidak_dinotif_sebagai_tidak_dites(self):
        w = self._w("Berhasil", "Mengacu pada transaksi intrabank script 2.9")
        assert not [x for x in w if "seharusnya" in x]

    def test_nomor_ikut_penomoran_7c_dan_data_tidak_berubah(self):
        rows = [{"nomor_kasus_tes": "7.11", "langkah_tes": "x", "hasil_aktual": "Berhasil",
                 "hasil_diharapkan": "", "nama_modul": "Inquiry",
                 "remarks": "Tidak ditest karena sudah ada validasi saat inquiry"}]
        data, w = m.map_uat_to_lampiran({"Transfer VA": rows}, collect_warnings=True,
                                        profile=m.PRODUCT_PROFILES["FT_VA"], sembunyikan_api_tidak_digunakan=False)
        r = [x for rs in data.values() for x in rs if x][0]
        assert r["result"] == "PASS"
        assert any(x.startswith("Kasus 1.11:") and "seharusnya" in x for x in w)


class TestBeautifyJsonRusak:
    """Request Body JSON tidak valid tetap disusun ke bawah; isi tidak berubah."""

    @staticmethod
    def _inti(t):
        out, i = [], 0
        while i < len(t):
            c = t[i]
            if c in "\"'":
                j = i + 1
                while j < len(t) and t[j] != c:
                    j += 2 if t[j] == "\\" else 1
                out.append(t[i:j + 1]); i = j + 1
            elif c.isspace():
                i += 1
            else:
                out.append(c); i += 1
        return "".join(out)

    @pytest.mark.parametrize("raw", [
        '{"a":"1","b":"2",}',
        "{'a':'1','b':'2'}",
        '{"amount":{"value":"10.00","currency":"IDR",},"x":[1,2,]}',
        '{"a": "teks  dua spasi, koma: {x}" "b":1}',
        '[{"a":1},{"b":2},]',
    ])
    def test_disusun_ke_bawah_isi_sama(self, raw):
        out = m._pretty_json(raw)
        assert "\n  " in out
        assert self._inti(out) == self._inti(raw)
        assert "\n\n" not in out and "\n  \n" not in out

    def test_teks_dalam_kutip_tidak_disentuh(self):
        out = m._pretty_json('{"a": "x  y, z: {w}",}')
        assert '"x  y, z: {w}"' in out

    def test_bukan_json_apa_adanya(self):
        assert m._pretty_json("bukan json  sama sekali") == "bukan json  sama sekali"

    def test_di_7c_request_body_rusak_beautify(self):
        t = 'URL:\nhttps://x\n\nHeaders:\nA: b\n\nRequest Body:\n{"a":"1","b":"2",}\n\nResponse:\n{"ok":1}'
        req, _ = m.split_request_response(t)
        assert 'Request Body:\n{\n  "a": "1",\n  "b": "2",\n}' in req


class TestContohUserHeaderMapDanKutipMiring:
    HDR = ("{Authorization=Bearer test,  X-EXTERNAL-ID=32770304324652, "
           "X-TIMESTAMP=2026-11-23T14:20:36+07:00, CHANNEL-ID=12345, "
           "X-SIGNATURE=8iT0kME88aoZqX0vL+9fTJhhxonDwrNfZggJVEVXPydyAW2BoQ1Aok2F+Pb/2SUAA79femokcow0N7fhmMBmOA==, "
           "X-PARTNER-ID=61t1cv6y95qovrm76y2457f0n4mvypsp, Content-Type=application/json}")
    BODY = '{\n \u201cpartnerReferenceNo\u201d: \u201c32770304324652",\u201caccountNo\u201d:\u201c1023659723"\n}'

    def test_header_map_satu_baris(self):
        out = m._format_headers(self.HDR)
        assert out.split("\n")[1:3] == ['  "Authorization=Bearer test",', '  "X-EXTERNAL-ID=32770304324652",']
        assert '  "X-SIGNATURE=8iT0kME88aoZqX0vL+9fTJhhxonDwrNfZggJVEVXPydyAW2BoQ1Aok2F+Pb/2SUAA79femokcow0N7fhmMBmOA==",' in out
        assert out.endswith('  "Content-Type=application/json"\n]')
        assert out.count("\n") == 8

    def test_header_map_multi_baris_dan_tanpa_kurung(self):
        multi = "{Authorization=Bearer test,\n X-EXTERNAL-ID=1,\n Content-Type=application/json}"
        assert m._format_headers(multi) == ('[\n  "Authorization=Bearer test",\n  "X-EXTERNAL-ID=1",\n'
                                            '  "Content-Type=application/json"\n]')
        assert '"X-EXTERNAL-ID=1"' in m._format_headers("Authorization=Bearer t, X-EXTERNAL-ID=1")

    def test_value_berkoma_tidak_dipecah(self):
        out = m._format_headers("{Accept=application/json, text/plain, X-A=1}")
        assert '"Accept=application/json, text/plain"' in out and '"X-A=1"' in out

    def test_body_kutip_miring_direvisi_dan_beautify(self):
        # Disetujui user: JSON yang rusak HANYA karena kutip miring direvisi.
        out = m._pretty_json(self.BODY)
        assert out == '{\n  "partnerReferenceNo": "32770304324652",\n  "accountNo": "1023659723"\n}'

    def test_notifikasi_kutip_miring(self):
        t = f"URL:\nhttps://x\n\nHeaders:\n{self.HDR}\n\nRequest Body:\n{self.BODY}\n\nResponse:\n{{\"a\":1}}"
        w = m.detect_anomalies({"nomor_kasus_tes": "1.1", "hasil_aktual": "Berhasil", "remarks": t})
        assert any("DIREVISI" in x and "kutip miring" in x for x in w)


class TestNotifikasiHeader:
    def _w(self, h):
        t = 'URL:\nhttps://x\n\nHeaders:\n' + h + '\n\nRequest Body:\n{"a":1}\n\nResponse:\n{"b":1}'
        return m.detect_anomalies({"nomor_kasus_tes": "1.1", "hasil_aktual": "Berhasil", "remarks": t})

    def test_value_kosong(self):
        assert any("value-nya kosong" in x for x in self._w("Content-Type: \nX-A: b"))

    def test_kutip_tidak_berpasangan(self):
        assert any("tidak berpasangan" in x for x in self._w('Content-Type=application/json\n"X-PARTNER-ID=abc'))

    def test_key_berspasi(self):
        assert any("mengandung spasi" in x for x in self._w("Content Type: a\nX-A: b"))

    def test_header_normal_tanpa_notifikasi(self):
        assert self._w("Content-Type: application/json\nX-A: b") == []

    def test_data_tidak_diubah(self):
        t = 'URL:\nhttps://x\n\nHeaders:\nContent-Type: \n"X-A=b\n\nRequest Body:\n{"a":1}\n\nResponse:\n{"b":1}'
        req, _ = m.split_request_response(t)
        assert '"Content-Type="' in req and '""X-A=b"' in req


class TestUrlTidakMasukResponse:
    U = "https://ob-sandbox.banksampoerna.co.id/snap/v1.2/balance-inquiry"
    TAIL = '\nHeaders:\nA: b\nRequest Body:\n{"a":1}\nResponse:\n{"b":1}'

    @pytest.mark.parametrize("awal", ["Request/Response:\n{U}", "Request & Response:\n{U}",
                                      "URL Response:\n{U}", "Endpoint {U}", "Request URL {U}"])
    def test_url_di_request(self, awal):
        req, resp = m.split_request_response(awal.format(U=self.U) + self.TAIL)
        assert f"URL Endpoint:\n{self.U}" in req
        assert self.U not in resp and resp == 'Response Body:\n{"b":1}'

    def test_url_terselip_di_header(self):
        req, _ = m.split_request_response(f"Headers:\nA: b\n{self.U}\nRequest Body:\n{{}}\nResponse:\n{{}}")
        assert f"URL Endpoint:\n{self.U}" in req and "https=" not in req

    def test_url_di_bawah_label_response_dipindah_dan_dinotif(self):
        t = f"Response:\n{self.U}\n{{\"b\":1}}"
        req, resp = m.split_request_response(t)
        assert f"URL Endpoint:\n{self.U}" in req and resp == 'Response Body:\n{"b":1}'
        w = m.detect_anomalies({"nomor_kasus_tes": "1.6", "hasil_aktual": "Berhasil", "remarks": t})
        assert any("di bawah label Response" in x for x in w)

    @pytest.mark.parametrize("awal", [
        "Response Body: URL: {U}\n\nHeader Request:\nA: b\n\nRequest Body:\n{{\"a\":1}}\n\nResponse Body:\n{{\"b\":1}}",
        "Response Code: 2001100\nResponse Message: \"Successful\"\nURL: {U}\nHeaders:\nA: b\nRequest Body:\n{{\"a\":1}}\nResponse Body:\n{{\"b\":1}}",
        "Request:\n{U}\n\nHeaders:\nA: b\n\nRequest Body:\n{{\"a\":1}}\n\nResponse:\n{{\"b\":1}}",
    ])
    def test_kasus_16_url_dan_response_body_lengkap(self, awal):
        req, resp = m.split_request_response(awal.format(U=self.U))
        assert f"URL Endpoint:\n{self.U}" in req and 'Request Body:\n{\n  "a": 1\n}' in req
        assert resp == 'Response Body:\n{"b":1}'


class TestRevisiKutipMiring:
    BODY = '{\n \u201cpartnerReferenceNo\u201d: \u201c32770304324652",\u201caccountNo\u201d:\u201c1023659723"\n}'

    def test_hanya_kutip_miring_direvisi(self):
        baru, n = m.revisi_kutip_miring(self.BODY)
        assert n == 6 and baru == '{\n "partnerReferenceNo": "32770304324652","accountNo":"1023659723"\n}'
        assert m._pretty_json(self.BODY) == '{\n  "partnerReferenceNo": "32770304324652",\n  "accountNo": "1023659723"\n}'
        assert m._compress_json('{\u201ca\u201d:\u201c1\u201d}') == '{"a":"1"}'

    def test_masalah_lain_tidak_direvisi(self):
        raw = '{\u201ca\u201d: 1,}'
        assert m.revisi_kutip_miring(raw) == (raw, 0)
        assert "\u201ca\u201d" in m._pretty_json(raw)

    def test_kutip_miring_di_dalam_isi_json_valid_tidak_disentuh(self):
        raw = '{"pesan": "Nama \u201cA\u201d"}'
        assert m.revisi_kutip_miring(raw) == (raw, 0)
        assert "\u201cA\u201d" in m._pretty_json(raw)

    def test_notifikasi_direvisi(self):
        t = f'URL:\nhttps://x\n\nHeaders:\nA: b\n\nRequest Body:\n{self.BODY}\n\nResponse:\n{{"b":1}}'
        w = m.detect_anomalies({"nomor_kasus_tes": "1.6", "hasil_aktual": "Berhasil", "remarks": t})
        assert [x for x in w if x.startswith("Kasus 1.6: DIREVISI - Request Body: 6 tanda")]


class TestSembunyikanApiTidakDigunakan:
    def _row(self, no, hasil):
        return {"nomor_kasus_tes": no, "langkah_tes": f"skenario {no}", "hasil_aktual": hasil,
                "hasil_diharapkan": "", "nama_modul": "X",
                "remarks": 'URL:\nhttps://x\n\nHeaders:\nA: b\n\nRequest Body:\n{"a":1}\n\nResponse:\n{"b":1}'
                if hasil == "Berhasil" else "Tidak dites karena Mitra tidak menggunakan X"}

    def _uat(self):
        return {"Balance Services": [self._row("1.1", "Berhasil")],
                "Intrabank Transfer": [self._row(f"2.{i}", "Tidak dites") for i in range(1, 4)],
                "Interbank Transfer": [self._row("3.1", "Berhasil"), self._row("3.2", "Tidak dites")]}

    def test_api_semua_tidak_dites_hilang_dari_7c(self):
        doc = m.build_lampiran_document(m.map_uat_to_lampiran(self._uat(), profile=m.PRODUCT_PROFILES["FT_VA"]),
                                        profile=m.PRODUCT_PROFILES["FT_VA"], pengguna_layanan="PT A")
        teks = "\n".join(p.text for p in doc.paragraphs)
        assert "Intrabank Transfer" not in teks
        assert teks.count("Nama Layanan API") == 2 and len(doc.tables) == 2
        # API yang masih punya case dites tetap tampil (termasuk baris N/A-nya)
        assert [r.cells[0].text for r in doc.tables[1].rows[1:]] == ["2.1", "2.2"]

    def test_notifikasi(self):
        _, w = m.map_uat_to_lampiran(self._uat(), collect_warnings=True, profile=m.PRODUCT_PROFILES["FT_VA"])
        assert any("'Intrabank Transfer' tidak digunakan (semua 3 case" in x for x in w)

    def test_bisa_dimatikan(self):
        d = m.map_uat_to_lampiran(self._uat(), profile=m.PRODUCT_PROFILES["FT_VA"],
                                  sembunyikan_api_tidak_digunakan=False)
        assert sum(r is not None for r in d["Intrabank Transfer"]) == 3


class TestLabelHeaderMenempel:
    U = "URL: https://ob-sandbox.banksampoerna.co.id/snap/v1.2/balance-inquiry\n"
    H = ("{Authorization=Bearer 8JGGoPCinYjtmZ7rlYzotLrnu7nwk4et8KGSnuigreaCtfCgjog=, "
         "X-EXTERNAL-ID=32978811134657, X-TIMESTAMP=2026-11-25T11:22:44+07:00, Content-Type=application/json}")
    TAIL = '\n\nRequest Body:\n{"accountNo1": "1023659723"}\n\nResponse:\n{"b":1}'

    @pytest.mark.parametrize("label", ["Header", "Headers ", "Header Request", "Request Header", "HEADER"])
    def test_header_menempel_dikenali(self, label):
        req, resp = m.split_request_response(self.U + label + self.H + self.TAIL)
        assert req.startswith("URL Endpoint:\nhttps://ob-sandbox.banksampoerna.co.id/snap/v1.2/balance-inquiry\n\n"
                              "Header Request:\n[\n  \"Authorization=Bearer 8JGGoPCinYjtmZ7rlYzotLrnu7nwk4et8KGSnuigreaCtfCgjog=\",")
        assert '"X-TIMESTAMP=2026-11-25T11:22:44+07:00"' in req
        assert resp == 'Response Body:\n{"b":1}'

    def test_request_body_menempel(self):
        req, _ = m.split_request_response(self.U + "Header" + self.H + '\nRequest Body{"a":"1"}\nResponse:\n{"b":1}')
        assert 'Request Body:\n{\n  "a": "1"\n}' in req

    def test_notifikasi_url_berisi_teks_lain(self):
        t = self.U + "Teks lain di bawah URL\nHeaders:\nA: b" + self.TAIL
        w = m.detect_anomalies({"nomor_kasus_tes": "1.3", "hasil_aktual": "Berhasil", "remarks": t})
        assert any("URL Endpoint berisi teks lain" in x for x in w)


class TestLabelRequestSaja:
    U = "URL: https://ob-sandbox.banksampoerna.co.id/snap/v1.2/balance-inquiry\n"
    H = "Header{Authorization=Bearer abc==, X-EXTERNAL-ID=1, Content-Type=application/json}\n"

    @pytest.mark.parametrize("label", ["Request ", "Request", "REQUEST  "])
    def test_request_menempel_jadi_request_body(self, label):
        t = self.U + self.H + label + '{"partnerReferenceNo":"1"}\nResponse {"b":1}'
        req, resp = m.split_request_response(t)
        assert '"Content-Type=application/json"\n]' in req
        assert 'Request Body:\n{\n  "partnerReferenceNo": "1"\n}' in req
        assert "Request {" not in req and resp == 'Response Body:\n{"b":1}'

    def test_body_sama_dengan_tidak_direvisi_dan_dinotif(self):
        body = '{\u201cpartnerReferenceNo\u201d=\u201c33580748967420"}'
        t = self.U + self.H + "Request " + body + '\nResponse {"b":1}'
        req, _ = m.split_request_response(t)
        assert '\u201cpartnerReferenceNo\u201d=\u201c33580748967420"' in req     # tidak diubah
        w = m.detect_anomalies({"nomor_kasus_tes": "1.4", "hasil_aktual": "Berhasil", "remarks": t})
        assert any("kutip miring" in x and "'='" in x for x in w)
        assert not any("DIREVISI" in x for x in w)

    def test_notif_label_masuk_header(self):
        assert m._cek_header_tampil('[\n  "A=b",\n  "Request {x=1}"\n]')


class TestLabelRequestBerdiriSendiri:
    @pytest.mark.parametrize("label", ["Request", "REQUEST", "Request Payload", "Body Request"])
    def test_request_satu_baris_lalu_body(self, label):
        t = ("URL: https://x/status\nHeader{Authorization=Bearer a, Content-Type=application/json}\n"
             f"{label}\n{{\"originalPartnerReferenceNo\":\"9\",\"serviceCode\":\"18\"}}\nResponse\n{{\"b\":1}}")
        req, resp = m.split_request_response(t)
        assert '"Content-Type=application/json"\n]' in req and f'"{label}"' not in req
        assert 'Request Body:\n{\n  "originalPartnerReferenceNo": "9",\n  "serviceCode": "18"\n}' in req
        assert resp == 'Response Body:\n{"b":1}'
