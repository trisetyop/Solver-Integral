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
- Pangkat trigonometri ($\sin^m x \cos^n x$, $\tan^n x$), termasuk pangkat **negatif** ($\sec^k$, $\csc^k$ dengan rumus reduksi)
- Pecahan parsial: pembagian polinom, faktorisasi akar rasional, faktor kuadrat tak tereduksi ($\ln + \arctan$), dan **faktor kuadrat berpangkat** (mis. $\frac{1}{(x^2+1)^2}$) lewat dekomposisi bebas-kuadrat (Yun) + rumus reduksi
- **Substitusi trigonometri** untuk bentuk $\sqrt{a^2-u^2}$ ($u=m\sin\theta$), $\sqrt{u^2+m^2}$ ($u=m\tan\theta$), dan $\sqrt{u^2-m^2}$ ($u=m\sec\theta$), setelah melengkapi kuadrat; hasil dikembalikan ke $x$ (termasuk sudut ganda)
- Bentuk $\frac{1}{\sqrt{c - ax^2}}$
- **Fungsi khusus (integral non-elementer)**, dinyatakan dalam:
  - $\operatorname{erf}$ / $\operatorname{erfi}$ untuk $e^{ax^2+bx+c}$
  - Integral Fresnel $S$, $C$ untuk $\sin(ax^2+c)$ dan $\cos(ax^2+c)$
  - $\operatorname{Si}$, $\operatorname{Ci}$, $\operatorname{Ei}$ untuk $\frac{\sin ax}{x}$, $\frac{\cos ax}{x}$, $\frac{e^{ax}}{x^n}$
  - $\operatorname{li}$ untuk $\frac{1}{\ln x}$
- **Deret Maclaurin → fungsi hipergeometrik** untuk $\sin(a x^n)$, $\cos(a x^n)$, $e^{a x^n}$ (mis. $\sin(x^3)$, $e^{-x^3}$) dan juga $x^m \cdot$ bentuk-bentuk itu bila hasilnya tidak elementer. Aplikasi menampilkan deret integran, deret hasil integrasi suku demi suku, lalu bentuk tertutup ${}_1F_2$ / ${}_1F_1$. Nilai numerik integral tentu dihitung dengan deret atau integral numerik Gauss-Legendre (akurasi sekitar 8 angka).

  Nilai numerik fungsi khusus (untuk integral tentu) dihitung dengan deret/asimtotik berakurasi sekitar 8 angka.

- **Cadangan untuk integral tanpa bentuk tertutup** (mis. $\sin(x^3+x)$, $\sqrt{1+x^3}$, $x^x$):
  - **Deret Maclaurin** integran (koefisien rasional eksak) yang diintegralkan suku demi suku, ditampilkan sebagai $F(x)=\dots+C$; untuk $x^x$ dipakai deret $e^{x\ln x}$ dengan integral parsial berulang (serta identitas *sophomore's dream* pada $[0,1]$).
  - **Integral tentu numerik** dengan kuadratur Gauss–Kronrod adaptif (15 titik) berperkiraan galat sekitar $10^{-10}$; integral tak wajar/divergen dideteksi dan diberi peringatan.

**Batasan Saat Ini:**
- Substitusi trigonometri hanya berlaku bila seluruh integran dapat diubah menjadi suku-suku $\sin^p\theta\cos^q\theta$ (mis. tidak untuk akar kuadrat yang masih dikalikan faktor linear lain di penyebut).
- Pada cabang $\sqrt{u^2-m^2}$ hasil berlaku untuk $u > m$ (aplikasi menuliskan catatan ini).
- Kuadrat berpangkat dengan akar irasional ditangani lewat substitusi trigonometri (bukan pecahan parsial).
- Untuk integral tak tentu tanpa bentuk tertutup, hasil berupa **deret** (bukan rumus tertutup) dan hanya akurat di sekitar $x=0$; deret hanya dibuat bila integran analitik di $x=0$ dengan koefisien rasional (mis. tidak untuk $\ln x$ atau $\sqrt{x}$ di $x=0$). Bila tidak ada deret **dan** tidak ada batas integral, aplikasi melaporkan **`GAGAL`**; isi batas bawah/atas agar nilai numeriknya dihitung.
- Deret hipergeometrik mensyaratkan argumen berbentuk $a\,x^n$ ($2 \le n \le 12$, $a$ rasional) dan faktor pengali $x^m$ ($m \ge 0$ bulat).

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

### 6. Integral Non-Elementer dengan Fungsi Khusus (Integral Tentu)

- **Input**: `sin(x^2)` dengan batas bawah `0`, batas atas `1`
- **Metode**: Tidak ada antiturunan elementer → dinyatakan dengan integral Fresnel $S(z)=\int_0^z \sin\left(\tfrac{\pi t^2}{2}\right)dt$
- **Hasil LaTeX**:
  $$\int_{0}^{1} \sin\left(x^{2}\right)\,dx = \sqrt{\frac{\pi}{2}} S\left(\sqrt{\frac{2}{\pi}}\right) \approx 0.3102683017$$
- **Verifikasi**: Turunan hasil = integran (12 titik uji); Aturan Simpson = `0.3102683017` (**cocok**).

---

### 7. Substitusi Trigonometri (Tak Tentu)

- **Input**: `sqrt(x^2+1)`
- **Metode**: $x=\tan\theta$, integral menjadi $\int\sec^3\theta\,d\theta$, diselesaikan dengan rumus reduksi sekan, lalu dikembalikan ke $x$
- **Hasil LaTeX**:
  $$\int \sqrt{x^{2} + 1}\,dx = \frac{x \sqrt{x^{2} + 1}}{2} + \frac{\ln\left|x + \sqrt{x^{2} + 1}\right|}{2} + C$$
- **Verifikasi**: Turunan hasil = integran (cocok di 12 titik uji).

- **Input**: `sqrt(1-x^2)` → $x=\sin\theta$
  $$\int \sqrt{1-x^{2}}\,dx = \frac{x \sqrt{1 - x^{2}}}{2} + \frac{\arcsin\left(x\right)}{2} + C$$

---

### 8. Penyebut Kuadrat Berpangkat (Tak Tentu)

- **Input**: `1/(x^2+1)^2`
- **Metode**: Rumus reduksi $\int\frac{du}{(u^2+d)^k}$
- **Hasil LaTeX**:
  $$\int \frac{1}{\left(x^{2} + 1\right)^{2}}\,dx = \frac{x}{2 \left(x^{2} + 1\right)} + \frac{\arctan\left(x\right)}{2} + C$$

- **Input**: `1/((x-1)*(x^2+1)^2)` → pecahan parsial dengan faktor linear **dan** kuadrat berpangkat
  $$\int \frac{1}{(x^{2}+1)^{2}(x-1)}\,dx = -\frac{x}{4(x^{2}+1)} - \frac{\arctan x}{2} - \frac{\ln(x^{2}+1)}{8} + \frac{1}{4(x^{2}+1)} + \frac{\ln|x-1|}{4} + C$$

---

### 9. Deret Maclaurin dan Fungsi Hipergeometrik

- **Input**: `sin(x^3)`
- **Metode**: $\sin t = t - \tfrac{t^3}{3!} + \tfrac{t^5}{5!} - \cdots$ dengan $t = x^3$, diintegralkan suku demi suku:
  $\tfrac{x^4}{4} - \tfrac{x^{10}}{60} + \tfrac{x^{16}}{1920} - \cdots$
- **Hasil LaTeX**:
  $$\int \sin\left(x^{3}\right)dx = \frac{x^{4}\;{}_{1}F_{2}\left(\frac{2}{3}; \frac{3}{2}, \frac{5}{3}; -\frac{x^{6}}{4}\right)}{4} + C$$
- **Verifikasi**: turunan hasil = integran. Integral tentu `0..3` = `0.456424` (cocok dengan integrasi numerik).

- **Input**: `x*e^(-x^3)`
  $$\int x e^{-x^{3}}\,dx = \frac{x^{2}\;{}_{1}F_{1}\left(\frac{2}{3}; \frac{5}{3}; -x^{3}\right)}{2} + C$$

---

### 10. Tanpa Bentuk Tertutup: Deret dan Nilai Numerik

- **Input**: `sin(x^3+x)` (tak tentu):
  $$\int \sin\left(x^{3}+x\right)dx = \frac{x^{2}}{2} + \frac{5x^{4}}{24} - \frac{59x^{6}}{720} - \cdots + C$$
  Dengan batas `0..1`: $\approx 0.5695284641$ (galat $\sim 10^{-17}$ menurut kuadratur, cocok dengan mpmath).
- **Input**: `x^x` dengan batas `0..1`: deret $e^{x\ln x}$ dan $\int_0^1 x^x\,dx = 1-\frac14+\frac1{27}-\frac1{256}+\cdots \approx 0.7834305107$.
- **Input**: `sqrt(1+x^3)` dengan batas `0..2`: $\approx 3.2413092632$ (deret: $x + \frac{x^4}{8} - \frac{x^7}{56} + \cdots$).

---

### 11. Fungsi Khusus Lain

| Input | Hasil |
| :--- | :--- |
| `e^(-x^2)` | $\frac{\sqrt{\pi}}{2}\operatorname{erf}(x) + C$ |
| `sin(x)/x` | $\operatorname{Si}(x) + C$ |
| `e^x/x^2` | $\operatorname{Ei}(x) - \frac{e^x}{x} + C$ |
| `1/ln(x)` | $\operatorname{li}(x) + C$ |

---

## Ringkasan Hasil Uji Showcase

| No | Soal | Batas | Hasil Eksak | Nilai Numerik | Status |
| :---: | :--- | :---: | :--- | :---: | :---: |
| 1 | `e^x*sin(x)` | `[0, pi]` | `e^pi/2 + 1/2` | `12.0703463164` | Cocok |
| 2 | `(x^3+1)/(x^2-1)` | Tak tentu | `x^2/2 + ln\|x - 1\| + C` | — | Cocok (12 titik) |
| 3 | `(2*x+3)/(x^2+x+1)` | Tak tentu | `4√3·arctan(2√3(x+1/2)/3)/3 + ln(x^2+x+1) + C` | — | Cocok (12 titik) |
| 4 | `x^2*sin(x)` | `[0, pi]` | `pi^2 - 4` | `5.8696044011` | Cocok |
| 5 | `sin(x)^2*cos(x)^2` | `[0, pi/2]` | `pi/16` | `0.1963495408` | Cocok |
| 6 | `sin(x^2)` | `[0, 1]` | `sqrt(pi/2)·S(sqrt(2/pi))` | `0.3102683017` | Cocok |
| 7 | `sqrt(x^2+1)` | Tak tentu | `x·sqrt(x^2+1)/2 + ln\|x+sqrt(x^2+1)\|/2 + C` | — | Cocok (12 titik) |
| 8 | `1/(x^2+1)^2` | Tak tentu | `x/(2(x^2+1)) + arctan(x)/2 + C` | — | Cocok (12 titik) |
| 9 | `e^(-x^2)` | `[0, 1]` | `sqrt(pi)·erf(1)/2` | `0.7468241328` | Cocok |

---

## Solver Aljabar

Klik dua kali `build-aljabar.bat` untuk menghasilkan `SolverAljabar.exe` (`build.bat` tetap untuk Solver Integral).

- Penyederhanaan/penjabaran: `(x+2)^3 - x^3`
- Persamaan polinom dalam x: `x^2 - 5x + 6 = 0` (pangkat di atas 2 perlu akar rasional)
- Sistem linear, satu persamaan per baris: `2x + y = 5` dan `x - y = 1`

File tambahan: `Aljabar.vb` (mesin), `MainAljabar.vb` (jendela). Mesin ekspresi dan perender dipakai bersama.
