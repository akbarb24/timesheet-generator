# Plan: Generator Monthly Timesheet dari Weekly Status Report

> Dokumen ini adalah spesifikasi kerja untuk dieksekusi di Claude Code.
> Baca seluruhnya dulu sebelum menulis kode. Semua keputusan desain sudah difinalkan —
> jangan mengubah keputusan, cukup implementasikan. Kalau ada yang benar-benar ambigu,
> tanya user; jangan berasumsi diam-diam.

---

## 1. Tujuan

Membuat script CLI yang meng-generate file **Monthly Timesheet (.docx)** secara otomatis
dari kumpulan file **Weekly Status Report (.docx)** yang sudah ada.

- Periode timesheet: **tanggal 10 bulan N s/d tanggal 9 bulan N+1**.
- Isi timesheet = salinan task per orang, diambil dari section **"Planned Tasks Accomplished"** di weekly report.
- Tanggal yang tidak ditemukan di weekly report manapun (weekend, atau weekly report belum ada)
  → baris **N/A abu-abu, 0 jam**.

**Stack:** Python 3 + `python-docx` (`pip install python-docx`). Tidak boleh pakai LibreOffice/Word automation.

---

## 2. Keputusan desain (SUDAH FINAL — jangan diubah)

| Aspek | Keputusan |
|---|---|
| Output styling | Pakai **file .docx timesheet asli sebagai template**; clone struktur & style dari situ |
| Pencarian input | **Scan folder otomatis** berdasarkan pola nama file |
| Jam per hari | Diambil dari **baris `Total` per hari** di weekly report (`"8h"` → `8`) |
| `Annual Leave` / `Public Holiday` | Ditulis **apa adanya sebagai task**, jam sesuai weekly (biasanya `0h`) |
| Tanggal tanpa data | Baris **N/A** abu-abu (merge kolom Date+Task), effort `0` |
| Daftar & urutan nama | **Otomatis** dari heading di section "Planned Tasks Accomplished" |
| Blok `Approved By` | **Tanda tangan dan tanggal dikosongkan** (hapus gambar + teks tanggal, kotak tetap ada) |

---

## 3. File yang tersedia / dibutuhkan

**Input yang harus disediakan user (cek keberadaannya dulu, kalau belum ada → minta):**

1. `templates/timesheet_template.docx` — versi Word dari `Monthly_Timesheet_10_Jul_to_09_Aug_26.pdf`.
   **Ini wajib.** Kalau belum ada, hentikan pekerjaan dan minta user upload dulu.
2. Folder weekly report berisi file bernama `DKatalis_PHBank_WeeklyStatusReport_yyyyMMdd.docx`.
   Contoh yang sudah ada: `20260817`, `20260824`, `20260831`, `20260907`.

**Output:** `Monthly_Timesheet_10_<Mon>_to_09_<Mon>_<yy>.docx`
(contoh: `Monthly_Timesheet_10_Aug_to_09_Sep_26.docx`).

---

## 4. Struktur data sumber (hasil investigasi — anggap ini fakta)

### 4.1 Weekly Status Report (.docx)

Body dokumen berisi campuran paragraf dan tabel secara berurutan. Bagian yang relevan:

```
P: "Planned Tasks Accomplished"        <- penanda MULAI
P: "Nowo Adi Suryo (AP)"               <- nama orang (suffix grade harus dibuang)
TABLE (3 kolom)
P: "Enjang Akbar Binaji (AP)"
TABLE (3 kolom)
P: "I Made Budi Dharma Wipraja (AP)"
TABLE (3 kolom)
P: "Unplanned Tasks Accomplished"      <- penanda BERHENTI
```

Bentuk tabelnya (contoh nyata dari file `20260907`, kolom dipisah `||`, newline dalam sel ditulis `~`):

```
Day                          ||                                                    || Efforts
Monday, ~ 31 Aug 2026        || ACE Ad-hoc Refinement ~ ACE Sprint Planning 1 & 2 ~ Task PHB-455 || 8h
Monday, ~ 31 Aug 2026        || Total                                              || 8h
Tuesday, 1 Sep 2026          || PH Direction Update + Sprint Review ~ Task PHB-455  || 8h
Tuesday, 1 Sep 2026          || Total                                              || 8h
...
Friday, ~ 4 Sep 2026         || Annual Leave                                       || 0h
Friday, ~ 4 Sep 2026         || Total                                              || 0h
                             || Grand Total                                        || 40h
```

Catatan penting:

- Kolom 1 (`Day`) adalah **sel yang di-merge vertikal**; `python-docx` mengembalikan teks yang
  **sama persis** untuk setiap `row.cells[0]` yang tercakup merge itu. Ini yang dipakai untuk grouping.
- Format tanggal tidak konsisten: `"Monday, \n10 Aug 2026"`, `"Tuesday, 11 Aug 2026"`,
  `"Thursday, \n3 Sep 2026"` (tanggal bisa 1 atau 2 digit, ada `\n` dan spasi ganda).
- Beberapa task dalam satu hari = **beberapa paragraf dalam satu sel** kolom 2
  → setiap paragraf jadi satu bullet terpisah di timesheet.
- Baris `Total` = jam hari itu. Baris `Grand Total` (kolom 1 kosong) diabaikan.
- Hari libur ditulis sebagai task: `"Public Holiday"` (0h), `"Annual Leave"` (0h).

### 4.2 Monthly Timesheet (target output)

Halaman 1 diawali judul **TIMESHEET** lalu tabel header 2 kolom:

```
Customer Name: | DKatalis
Period:        | 10 July 2026 – 9 August 2026
Squad:         | • PH Bank
Team member:   | • Nowo Adi Suryo
               | • Enjang Akbar Binaji
               | • I Made Budi Dharma Wipraja
```

Lalu untuk tiap orang: heading bernomor (`1. Nowo Adi Suryo`) + tabel 3 kolom
`Date | Task | Effort (Hour)`:

- Baris normal: `10-Jul-26` | bullet list task | `8`
- Baris kosong: kolom Date normal, lalu **sel N/A abu-abu yang men-span kolom Task + Effort**?
  → **BUKAN**. Perhatikan contoh: `11-Jul-26 | N/A (abu-abu, teks center, span kolom Task) | 0 (abu-abu)`.
  Kolom Date tetap putih; sel Task berisi `N/A` rata tengah dengan shading abu-abu, dan sel Effort
  berisi `0` juga abu-abu. Verifikasi persisnya dari template.
- Baris terakhir: `TOTAL` (span kolom Date+Task, abu-abu, teks putih tebal) | jumlah jam.

Halaman terakhir: kotak kecil `Approved By:` berisi tanda tangan + tanggal → **harus dikosongkan**.

Format tanggal di kolom Date: `dd-MMM-yy` (`10-Jul-26`, `01-Aug-26`) — perhatikan **leading zero ada**
(`01-Aug-26`, `05-Aug-26`) dan bulan disingkat 3 huruf.

---

## 5. Langkah kerja

### Step 0 — Inspeksi template (WAJIB, sebelum menulis renderer)

Tulis script sekali-pakai `scripts/inspect_template.py` yang men-dump struktur
`templates/timesheet_template.docx`:

- urutan paragraf & tabel di body (index, style name, teks)
- untuk tiap tabel: jumlah baris/kolom, teks tiap sel, dan XML `w:shd` (warna shading) tiap sel
- daftar style yang dipakai (`Table Grid`? custom?), lebar kolom (`w:tcW`)
- lokasi gambar tanda tangan (relationship / `w:drawing` ada di paragraf mana)

Cetak hasilnya, **baca**, lalu sesuaikan asumsi di Step 4 dengan kenyataan template.
Jangan menebak nama style atau kode warna; ambil dari template.

### Step 1 — Struktur project

```
timesheet-generator/
├── generate_timesheet.py      # CLI entry point
├── timesheet/
│   ├── __init__.py
│   ├── period.py              # resolve periode
│   ├── weekly_parser.py       # baca weekly report .docx
│   ├── model.py               # dataclass Task/DayEntry/PersonData
│   └── renderer.py            # tulis timesheet .docx dari template
├── templates/
│   └── timesheet_template.docx
├── scripts/
│   └── inspect_template.py
├── tests/
│   └── test_weekly_parser.py
├── requirements.txt           # python-docx
└── README.md
```

### Step 2 — `period.py`

```python
def resolve_period(period: str) -> tuple[date, date]:
    """'2026-08' -> (date(2026,8,10), date(2026,9,9))"""
```

- Dukung juga `--start`/`--end` eksplisit untuk kasus non-standar.
- Handle pergantian tahun: `2026-12` → `2026-12-10` s/d `2027-01-09`.
- Judul periode untuk header: `"10 August 2026 – 9 September 2026"`
  (perhatikan en-dash `–`, dan tanggal **tanpa** leading zero di header, beda dengan kolom Date).

### Step 3 — `weekly_parser.py`

```python
@dataclass
class DayEntry:
    date: date
    tasks: list[str]
    hours: int

def parse_weekly(path: Path) -> dict[str, dict[date, DayEntry]]:
    """{nama_orang: {tanggal: DayEntry}}"""
```

Algoritma:

1. Iterasi `document.element.body.iterchildren()` supaya urutan paragraf & tabel terjaga.
   Bungkus `w:p` jadi `Paragraph`, `w:tbl` jadi `Table` (`from docx.text.paragraph import Paragraph`,
   `from docx.table import Table`).
2. State `active = False`. Set `True` setelah paragraf yang teksnya (di-strip) == `"Planned Tasks Accomplished"`;
   set `False` di `"Unplanned Tasks Accomplished"`.
3. Selama `active`: simpan paragraf non-kosong terakhir sebagai `current_name`.
   Bersihkan: buang suffix grade dengan regex `\s*\((AP|SP|PM|[A-Z]{1,3})\)\s*$`, lalu `strip()`
   dan normalisasi spasi ganda.
4. Saat ketemu tabel dan `active` dan `current_name` ada → parse tabel:
   - Lewati baris header (kolom 3 == `"Efforts"` atau kolom 1 == `"Day"`).
   - Lewati baris `Grand Total` (kolom 1 kosong).
   - Group baris berdasarkan teks mentah kolom 1 (berurutan; pakai grouping berbasis perubahan nilai,
     bukan dict, supaya aman kalau ada teks day yang sama).
   - Parse tanggal dari teks kolom 1: regex `r'(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})'`,
     bulan di-map lewat `datetime.strptime(mon[:3], '%b')`. Kalau gagal → raise error dengan
     nama file + teks sel (jangan silent skip).
   - Dalam grup: baris yang kolom-2-nya `Total` (case-insensitive) → ambil jam.
     Baris lain → tasks. Ambil task per **paragraf** di sel: `[p.text.strip() for p in cell.paragraphs if p.text.strip()]`.
   - Jam: regex `r'(\d+(?:\.\d+)?)\s*h'` dari kolom 3, fallback ke angka polos. Simpan sebagai `int`
     kalau bulat, kalau tidak `float`.
   - Kalau baris `Total` tidak ada, fallback: jumlahkan jam baris-baris task.
5. Return dict.

**Robustness:** kalau file .docx corrupt / tidak ada section "Planned Tasks Accomplished",
lempar exception dengan pesan jelas menyebut nama file; caller menangkap, print warning,
dan lanjut ke file berikutnya.

### Step 4 — File discovery & merge

```python
FILENAME_RE = re.compile(r'DKatalis_PHBank_WeeklyStatusReport_(\d{8})\.docx$', re.I)
```

- Scan folder input (non-rekursif; tambahkan `--recursive` opsional).
- Pre-filter kasar berdasarkan tanggal di nama file: ambil file dengan tanggal report
  antara `start - 7 hari` dan `end + 10 hari` (report terbit **setelah** minggu kerjanya —
  contoh `20260817` berisi tanggal 10–14 Aug).
- Parse semua file hasil filter, lalu **buang entry yang tanggalnya di luar periode**.
  Penentuan final selalu dari tanggal riil di dalam dokumen, bukan nama file.
- Merge ke `dict[str, dict[date, DayEntry]]`. Kalau satu tanggal+orang muncul di dua file
  (report revisi), **file dengan tanggal nama file lebih baru menang**, dan print warning.
- Urutan nama orang: urutan kemunculan pertama di file weekly **paling awal** dalam periode.

### Step 5 — `renderer.py`

Pendekatan: buka template, **manipulasi XML** (jangan bikin dokumen baru dari nol).

1. **Header table** — cari tabel pertama; isi ulang sel di sebelah label
   `Customer Name:`, `Period:`, `Squad:`, `Team member:` (cari berdasarkan teks label, jangan hardcode index).
   Untuk `Team member:`: hapus paragraf lama di sel itu, tulis ulang satu paragraf per nama
   dengan style bullet yang sama seperti paragraf pertama (copy `pPr` dari paragraf asli sebelum dihapus).
2. **Blok per orang** — template punya 3 blok (heading + tabel). Strategi:
   - Ambil blok pertama sebagai *prototype*: `copy.deepcopy` elemen `w:p` (heading) dan `w:tbl`.
   - Hapus semua blok orang bawaan template dari body.
   - Untuk tiap orang: sisipkan deepcopy prototype di posisi yang benar
     (`body.insert(idx, el)` atau `el.addnext(...)`), ganti teks heading jadi `f"{i}. {nama}"`,
     lalu isi tabelnya.
   - Untuk isi tabel: pakai baris pertama data di prototype sebagai *row prototype*
     (satu untuk baris normal, satu untuk baris N/A abu-abu, satu untuk baris TOTAL),
     deepcopy sesuai kebutuhan, lalu hapus baris-baris prototype yang tersisa.
     **Ini menjaga shading, border, dan lebar kolom persis seperti template** tanpa
     perlu men-set `w:shd` manual.
   - Menulis teks ke sel: jangan `cell.text = ...` untuk sel bullet (menghapus formatting).
     Gunakan pola: simpan `pPr` paragraf pertama, hapus paragraf lain, lalu tambah paragraf
     baru dengan `deepcopy(pPr)` untuk tiap bullet task.
3. **Baris TOTAL** — jumlah jam semua hari untuk orang itu.
4. **Approved By** — cari tabel terakhir / paragraf yang mengandung `Approved By`;
   hapus elemen `w:drawing` (gambar tanda tangan) dan kosongkan teks tanggal, sisakan kotaknya.
5. Simpan ke `out_dir`.

### Step 6 — CLI (`generate_timesheet.py`)

```
python generate_timesheet.py --period 2026-08 \
    --weekly ./weekly-reports \
    --template ./templates/timesheet_template.docx \
    --out ./output
```

Argumen:

| Flag | Default | Keterangan |
|---|---|---|
| `--period YYYY-MM` | — | wajib (kecuali pakai `--start`/`--end`) |
| `--start` / `--end` | — | override periode manual (`YYYY-MM-DD`) |
| `--weekly` | `./weekly-reports` | folder input |
| `--template` | `./templates/timesheet_template.docx` | file template |
| `--out` | `./output` | folder output |
| `--members` | — | opsional, kunci daftar & urutan nama (dipisah koma) |
| `-v/--verbose` | off | print detail parsing per file |

**Ringkasan yang dicetak di akhir (wajib ada):**

```
Periode : 10 Aug 2026 – 9 Sep 2026 (31 hari)
File weekly terpakai: 4
  ✓ 20260817 (10–14 Aug)
  ✓ 20260824 (17–21 Aug)
  ✓ 20260831 (24–28 Aug)
  ✓ 20260907 (31 Aug–4 Sep)
  ⚠ Minggu 7–9 Sep belum ada weekly report → 3 hari jadi N/A

Nowo Adi Suryo          : 144h  (18 hari kerja, 13 hari N/A)
Enjang Akbar Binaji     : 144h  (18 hari kerja, 13 hari N/A)
I Made Budi Dharma W.   : 136h  (17 hari kerja, 14 hari N/A)

Output: ./output/Monthly_Timesheet_10_Aug_to_09_Sep_26.docx
```

Exit code tetap `0` walau ada minggu yang hilang (itu kondisi normal), tapi warning harus jelas.
Exit code `1` hanya kalau: template tidak ada, folder weekly kosong, atau parsing error fatal.

---

## 6. Edge case yang wajib ditangani

1. Weekly report untuk sebagian periode belum ada → tanggal-tanggal itu jadi N/A, script tetap sukses.
2. Weekend (Sabtu/Minggu) → otomatis N/A karena memang tidak ada di weekly report.
3. Hari dengan jam ≠ 8 (mis. `4h`, `0h`) → ikuti nilai baris `Total`.
4. `Annual Leave` / `Public Holiday` → ditulis sebagai task dengan jam apa adanya.
5. Nama dengan/tanpa suffix grade, dan spasi ganda / `\n` di nama.
6. Tanggal 1 digit (`3 Sep 2026`) dan 2 digit (`03 Sep 2026`).
7. Satu hari punya 1–5 task (multi-paragraf dalam satu sel).
8. Orang yang muncul di sebagian minggu saja → tetap muncul di timesheet, hari lain N/A + warning.
9. Periode melewati pergantian tahun (Des → Jan).
10. File weekly di luar periode ikut ke-scan → entry-nya dibuang saat filter tanggal.

---

## 7. Verifikasi (acceptance test)

**Test utama:** jalankan untuk periode **10 Jul – 9 Aug 2026** dan bandingkan hasilnya
dengan `Monthly_Timesheet_10_Jul_to_09_Aug_26.pdf` (contoh yang sudah ada) baris demi baris.

Nilai yang harus cocok:

| Orang | TOTAL |
|---|---|
| Nowo Adi Suryo | **168** |
| Enjang Akbar Binaji | **152** (dia Annual Leave 23 & 24 Jul, 0h) |
| I Made Budi Dharma Wipraja | **168** |

Cek juga: posisi baris N/A persis di 11–12, 18–19, 25–26 Jul dan 1–2, 8–9 Aug;
task multi-bullet di 04-Aug-26 (3 bullet); dan blok `Approved By` kosong.

> Catatan: weekly report untuk periode Juli itu (file `20260713` s/d `20260810`) **belum diupload**.
> Kalau file-nya tidak ada, minta ke user. Kalau user tidak punya, lakukan verifikasi versi kecil:
> jalankan untuk periode yang tercakup 4 file yang ada (10 Aug – 9 Sep 2026) dan periksa manual
> bahwa setiap task di weekly report muncul di timesheet dengan tanggal yang benar.

**Unit test** (`tests/test_weekly_parser.py`), pakai file weekly asli sebagai fixture:

- `parse_weekly('...20260907.docx')` menghasilkan 3 orang.
- `data['Nowo Adi Suryo'][date(2026,8,31)].tasks` panjangnya 3 dan bullet pertamanya
  mengandung `"ACE Ad-hoc Refinement"`.
- `data['I Made Budi Dharma Wipraja'][date(2026,9,4)]` → tasks `['Annual Leave']`, hours `0`.
- `data['Nowo Adi Suryo'][date(2026,8,24)].hours == 8` (dari file `20260831`).
- Semua tanggal hasil parse jatuh Senin–Jumat.

**Verifikasi visual akhir:** buka file output, pastikan tabel tidak "pecah" (border/shading/lebar kolom
sama dengan template) sebelum menyatakan selesai.

---

## 8. Urutan eksekusi yang disarankan

1. Cek `templates/timesheet_template.docx` ada. Kalau tidak → stop, minta ke user.
2. Jalankan `scripts/inspect_template.py`, baca outputnya, catat: index blok, nama style, kode shading.
3. Implementasi `period.py` + `weekly_parser.py`, jalankan unit test → harus hijau.
4. Implementasi `renderer.py` bertahap: header dulu → generate → buka & cek; lalu tabel per orang → cek;
   lalu TOTAL & Approved By → cek.
5. Jalankan acceptance test di Bagian 7.
6. Tulis `README.md` singkat: cara install, cara pakai, contoh output ringkasan.
