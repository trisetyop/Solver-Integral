<p align="center">
  <img src="showcase/app-icon.png" alt="Icon Solver Integral" width="112" />
</p>

# Solver Integral Langkah demi Langkah

Aplikasi desktop Windows berbasis **VB.NET (WinForms)** untuk menyelesaikan integral tak tentu maupun integral tentu secara **simbolik dan langkah demi langkah**. Seluruh rumus dirender secara mandiri menggunakan **GDI+** (pecahan bertingkat, pangkat, akar, tanda integral besar, dan batas atas/bawah) — **tanpa koneksi internet dan tanpa pustaka eksternal**.

---

## Fitur Utama

- **Perender Matematika Mandiri (GDI+)** — Menampilkan rumus bergaya *typeset* LaTeX menggunakan font `Cambria` (cadangan: `Times New Roman` / `Georgia`) dan `Segoe UI`.
- **Langkah Penyelesaian Lengkap** — Menjelaskan setiap aturan yang dipakai secara bertingkat (rekursif) hingga hasil akhir.
- **Integral Tentu & Tak Tentu** — Mendukung batas bawah dan batas atas berupa ekspresi seperti `0`, `1/2`, `pi`, `pi/2`, atau `e`.
- **Verifikasi Otomatis**:
  - Integral tak tentu diuji dengan **turunan numerik** di 12 titik uji.
  - Integral tentu diverifikasi dengan **aturan Simpson**.
  - Peringatan merah akan muncul jika ditemukan ketidakcocokan.
- **Utilitas Ekspor & Tampilan**:
  - **Salin LaTeX** — Menyalin rumus hasil yang siap ditempel ke Word / Overleaf.
  - **Salin teks** — Menyalin seluruh langkah penyelesaian dalam format teks biasa.
  - **Simpan PNG** — Menyimpan seluruh langkah penyelesaian sebagai gambar PNG.
  - **Zoom (`A-` / `A+`)** — Atau gunakan `Ctrl` + roda mouse untuk memperbesar/perkecil tampilan.

---

## Struktur File

| File | Fungsi |
| :--- | :--- |
| `Engine.vb` | Parser ekspresi, AST (`Node`), penyederhanaan aljabar, aritmetika rasional, dan polinomial |
| `Solver.vb` | Mesin integrasi simbolik, pencatat langkah, dan verifikasi numerik (turunan & Simpson) |
| `Report.vb` | Model data laporan (`Report`, `RLine`, `Seg`, `TokenBag`) dan ekspor teks |
| `MathRender.vb` | Tata letak rumus matematika dan primitif gambar GDI+ |
| `UI.vb` | Antarmuka WinForms (`MainForm`, `MathView`, `GdiMeasure`) |
| `build.bat` | Skrip kompilasi otomatis menggunakan `vbc.exe` bawaan Windows |
| `app.ico` | Ikon aplikasi multi-ukuran (16×16 hingga 256×256) dengan sudut transparan |
| `SolverIntegral.exe` | Hasil kompilasi siap pakai |
| `BACA-SAYA.txt` | Catatan singkat penggunaan |
| `showcase/` | Kumpulan gambar PNG hasil render langsung dari aplikasi |

---

## Cara Kompilasi & Menjalankan

Tidak memerlukan Visual Studio atau SDK tambahan — cukup gunakan `vbc.exe` bawaan .NET Framework 4.x di Windows.

**Otomatis:**
Klik dua kali `build.bat` untuk menghasilkan `SolverIntegral.exe`.

**Manual (Command Prompt):**
```bat
%windir%\Microsoft.NET\Framework64\v4.0.30319\vbc.exe /nologo /target:winexe /optimize+ /utf8output /win32icon:app.ico /out:SolverIntegral.exe /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll Engine.vb Report.vb MathRender.vb Solver.vb UI.vb
```

---

## Aturan Penulisan Input

- **Operator**: `+`, `-`, `*`, `/`, `^`, `(`, `)`
- **Fungsi**: `sin`, `cos`, `tan`, `cot`, `sec`, `csc`, `ln`, `log`, `exp`, `sqrt`, `abs`, `asin`, `acos`, `atan`, `sinh`, `cosh`, `tanh`
- **Konstanta**: `e` dan `pi`
- **Variabel**: `x`
- **Perkalian implisit** diperbolehkan: `2x sin x` dibaca sebagai `2*x*sin(x)`
- **Desimal** menggunakan tanda titik (`.`): misalnya `0.5`
- **Integral tentu**: isi kolom *Batas bawah* dan *Batas atas* (kosongkan keduanya untuk integral tak tentu).

---

## Metode Integrasi & Batasan

**Metode yang Didukung:**
- Linearitas (penjumlahan/pengurangan) dan faktor konstanta
- Rumus dasar & aturan pangkat
- Substitusi (termasuk substitusi linear)
- Integral parsial berbasis **LIATE**, termasuk kasus berulang dan **siklik** (mis. $e^x \sin x$)
- Pangkat trigonometri ($\sin^m x \cos^n x$, $\tan^n x$)
- Pecahan parsial (pembagian polinom, faktorisasi akar rasional, dan faktor kuadrat tak tereduksi $\ln + \arctan$)
- Bentuk $\frac{1}{\sqrt{c - ax^2}}$

**Batasan Saat Ini:**
- Belum mendukung substitusi trigonometri (mis. $\sqrt{1 - x^2}$)
- Belum mendukung penyebut kuadrat berpangkat (mis. $\frac{1}{(x^2+1)^2}$)
- Fungsi non-elementer (mis. $\sin(x^2)$) akan secara eksplisit dilaporkan **`GAGAL`** oleh aplikasi.

---

## Showcase Soal Integral Rumit

Semua hasil dan gambar di bawah ini dihasilkan **langsung oleh mesin `IntegralEngine.SolveToReport` dan perender GDI+ `DocLayout` + `MathView`** dari repositori ini.

### 1. Integral Parsial Siklik (Integral Tentu)

- **Input**: `e^x*sin(x)` dengan batas bawah `0`, batas atas `pi`
- **Metode**: Integral parsial (LIATE) dua kali + penyelesaian aljabar siklik $2I = \dots$
- **Hasil LaTeX**:
  $$\int_{0}^{\pi} e^{x} \sin\left(x\right)\,dx = \frac{e^{\pi}}{2} + \frac{1}{2} \approx 12.0703463164$$
- **Verifikasi**: Turunan hasil = integran (12 titik uji); Aturan Simpson = `12.0703463164` (**cocok**).

![Showcase Integral Parsial Siklik](showcase/integral-parsial-siklik.png)

---

### 2. Pembagian Polinom + Pecahan Parsial

- **Input**: `(x^3+1)/(x^2-1)` (tak tentu)
- **Metode**: Pembagian panjang polinom diikuti faktorisasi penyebut $Q(x) = (x - 1)(x + 1)$ dan dekomposisi pecahan parsial
- **Hasil LaTeX**:
  $$\int \frac{x^{3} + 1}{x^{2} - 1}\,dx = \frac{x^{2}}{2} + \ln\left|x - 1\right| + C$$
- **Verifikasi**: Turunan hasil = integran (cocok di 12 titik uji).

![Showcase Pembagian Polinom dan Pecahan Parsial](showcase/pecahan-parsial-pembagian.png)

---

### 3. Pecahan Parsial dengan Penyebut Kuadrat Tak Tereduksi

- **Input**: `(2*x+3)/(x^2+x+1)` (tak tentu)
- **Metode**: Pemisahan pembilang menjadi kelipatan $Q'(x)$ + konstanta ($\ln|Q|$), melengkapi kuadrat, dan rumus $\arctan$
- **Hasil LaTeX**:
  $$\int \frac{2 x + 3}{x^{2} + x + 1}\,dx = \frac{4\cdot \sqrt{3} \arctan\left(\frac{2\cdot \sqrt{3} \left(x + \frac{1}{2}\right)}{3}\right)}{3} + \ln\left(x^{2} + x + 1\right) + C$$
- **Verifikasi**: Turunan hasil = integran (cocok di 12 titik uji).

![Showcase Pecahan Parsial Kuadrat](showcase/pecahan-parsial-kuadrat.png)

---

### 4. Integral Parsial Berulang (Integral Tentu)

- **Input**: `x^2*sin(x)` dengan batas bawah `0`, batas atas `pi`
- **Metode**: Integral parsial (LIATE) rekursif dua tingkat
- **Hasil LaTeX**:
  $$\int_{0}^{\pi} x^{2} \sin\left(x\right)\,dx = \pi^{2} - 4 \approx 5.8696044011$$
- **Verifikasi**: Turunan hasil = integran (12 titik uji); Aturan Simpson = `5.8696044011` (**cocok**).

![Showcase Integral Parsial Berulang](showcase/parsial-berulang.png)

---

### 5. Trigonometri Pangkat Genap (Integral Tentu)

- **Input**: `sin(x)^2*cos(x)^2` dengan batas bawah `0`, batas atas `pi/2`
- **Metode**: Identitas penurunan pangkat sudut ganda dua kali + substitusi linear
- **Hasil LaTeX**:
  $$\int_{0}^{\frac{\pi}{2}} \cos^{2}\left(x\right) \sin^{2}\left(x\right)\,dx = \frac{\pi}{16} \approx 0.1963495408$$
- **Verifikasi**: Turunan hasil = integran (12 titik uji); Aturan Simpson = `0.1963495408` (**cocok**).

![Showcase Trigonometri Pangkat Genap](showcase/trigonometri-pangkat-genap.png)

---

### 6. Penanganan Integral Non-Elementer (`sin(x^2)`)

Ketika diberikan integral Fresnel `sin(x^2)`, aplikasi dengan jujur melaporkan kegagalan alih-alih memberikan hasil yang salah:

```text
SOAL
   ∫ sin(x^2) dx
   bentuk terbaca: f(x) = sin(x^2)

GAGAL: tidak ditemukan metode yang cocok (bisa jadi integral ini tidak memiliki bentuk elementer).
   Metode yang tersedia: linearitas, rumus dasar, substitusi, parsial (LIATE, termasuk siklik), pangkat sin/cos, pecahan parsial.
   Belum didukung: substitusi trigonometri (mis. sqrt(1-x^2)), penyebut kuadrat berpangkat, dan fungsi khusus.
```

---

## Ringkasan Hasil Uji Showcase

| No | Soal | Batas | Hasil Eksak | Nilai Numerik | Status |
| :---: | :--- | :---: | :--- | :---: | :---: |
| 1 | `e^x*sin(x)` | `[0, pi]` | `e^pi/2 + 1/2` | `12.0703463164` | Cocok |
| 2 | `(x^3+1)/(x^2-1)` | Tak tentu | `x^2/2 + ln\|x - 1\| + C` | — | Cocok (12 titik) |
| 3 | `(2*x+3)/(x^2+x+1)` | Tak tentu | `4√3·arctan(2√3(x+1/2)/3)/3 + ln(x^2+x+1) + C` | — | Cocok (12 titik) |
| 4 | `x^2*sin(x)` | `[0, pi]` | `pi^2 - 4` | `5.8696044011` | Cocok |
| 5 | `sin(x)^2*cos(x)^2` | `[0, pi/2]` | `pi/16` | `0.1963495408` | Cocok |
| 6 | `sin(x^2)` | Tak tentu | — | — | `GAGAL` (non-elementer) |
