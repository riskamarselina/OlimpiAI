# 🏆 OlimpiAI — Sistem Seleksi Tahap Awal Calon Peserta Olimpiade Matematika

<div align="center">

![Python](https://img.shields.io/badge/Python-3.10+-6366f1?style=for-the-badge&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.35-8b5cf6?style=for-the-badge&logo=streamlit&logoColor=white)
![Scikit-learn](https://img.shields.io/badge/Scikit--learn-1.5-10b981?style=for-the-badge&logo=scikit-learn&logoColor=white)
![Accuracy](https://img.shields.io/badge/Akurasi%20Model-99%25-10b981?style=for-the-badge)

**Sistem cerdas berbasis Machine Learning untuk mendukung seleksi calon peserta olimpiade matematika secara objektif dan efisien.**

[🚀 Demo Langsung](#deployment) · [📓 Google Colab](#google-colab) · [📖 Dokumentasi](#cara-penggunaan)

</div>

---

## 📋 Daftar Isi

- [Latar Belakang](#latar-belakang)
- [Fitur Sistem](#fitur-sistem)
- [Metode](#metode)
- [Struktur Proyek](#struktur-proyek)
- [Instalasi & Menjalankan Lokal](#instalasi--menjalankan-lokal)
- [Google Colab](#google-colab)
- [Cara Penggunaan](#cara-penggunaan)
- [Deployment ke Streamlit Cloud](#deployment)
- [Hasil Model](#hasil-model)
- [Tim](#tim)

---

## 📖 Latar Belakang

Seleksi peserta olimpiade matematika seringkali dilakukan secara manual dan subyektif. Sistem ini hadir untuk membantu **guru dan koordinator olimpiade** mengidentifikasi siswa berpotensi secara otomatis berdasarkan 6 dimensi kemampuan matematika yang terukur.

**Masalah yang diselesaikan:**
- ⏱️ Proses seleksi membutuhkan waktu lama jika dilakukan manual
- 📊 Tidak adanya standar objektif dalam menilai kesiapan olimpiade
- 🎯 Guru kesulitan menentukan siswa mana yang perlu pembinaan prioritas

**Solusi:**
Sistem klasifikasi berbasis **Random Forest** yang menganalisis profil kemampuan siswa secara holistik dan menghasilkan rekomendasi tindak lanjut yang personal.

---

## ✨ Fitur Sistem

### 👤 Mode Input Satu Siswa
- Input skor 6 bidang secara manual
- Hasil prediksi real-time dengan confidence score
- **Radar chart** profil kemampuan
- **Review, Rekomendasi, dan Saran** yang dipersonalisasi

### 📁 Mode Upload File Excel (Batch)
- Upload file Excel berisi data ratusan/ribuan siswa sekaligus
- Dashboard visualisasi distribusi hasil seluruh kelas
- **Download laporan Excel** yang terformat dan berwarna profesional

### 📊 Output per Siswa
| Output | Deskripsi |
|--------|-----------|
| **Status Kesiapan** | Tidak Siap / Potensial / Siap Olimpiade |
| **Confidence Score** | Persentase keyakinan model |
| **Review Performa** | Analisis naratif profil kemampuan |
| **Rekomendasi** | Langkah konkret yang disarankan |
| **Saran Tindak Lanjut** | Program pembinaan yang sesuai |

---

## 🧠 Metode

### Dimensi Penilaian (Fitur Input)
| Kode | Nama | Rentang |
|------|------|---------|
| `NUM_ALJ` | Numerasi Aljabar | 0–100 |
| `NUM_GEO` | Numerasi Geometri | 0–100 |
| `NUM_BIL` | Numerasi Bilangan | 0–100 |
| `NUM_DAT` | Data & Ketidakpastian | 0–100 |
| `NUM_L3` | Kemampuan Menalar | 0–100 |
| `LIT` | Literasi Matematika | 0–100 |

### Algoritma: Random Forest Classifier
```
Model: Random Forest (200 estimators)
Max Depth: 15
Class Weight: Balanced
Data Training: 29.559 siswa
Akurasi: 99%
```

### Kriteria Label (Domain Knowledge)
```python
if rata_rata >= 75 AND min_skor >= 60 AND aljabar >= 70:
    → "Siap Olimpiade"  # 15% siswa
elif rata_rata >= 55 AND min_skor >= 40:
    → "Potensial"        # 41% siswa
else:
    → "Tidak Siap"      # 44% siswa
```

---

## 🗂️ Struktur Proyek

```
olimpiai/
├── 📄 app.py                        # Aplikasi Streamlit utama
├── 📄 requirements.txt              # Dependensi Python
├── 🤖 model_olimpiade.pkl           # Model Random Forest terlatih
├── ⚙️  scaler_olimpiade.pkl         # StandardScaler
├── 📓 OlimpiAI_Google_Colab.ipynb  # Notebook pelatihan model
├── 📄 README.md                     # Dokumentasi ini
└── 📊 dataset.xlsx                  # Dataset 30.000 siswa
```

---

## 🛠️ Instalasi & Menjalankan Lokal

### Prasyarat
- Python 3.10 atau lebih baru
- pip

### Langkah-langkah

```bash
# 1. Clone repository ini
git clone https://github.com/USERNAME/olimpiai.git
cd olimpiai

# 2. Install dependensi
pip install -r requirements.txt

# 3. Jalankan aplikasi Streamlit
streamlit run app.py
```

Aplikasi akan terbuka di browser pada `http://localhost:8501`

---

## 📓 Google Colab

> Untuk melatih ulang model atau melakukan eksperimen

### Langkah-langkah:

1. **Buka Google Colab**: [colab.research.google.com](https://colab.research.google.com)

2. **Upload notebook**: `File → Upload Notebook → OlimpiAI_Google_Colab.ipynb`

3. **Upload dataset ke Google Drive**:
   - Buka [drive.google.com](https://drive.google.com)
   - Upload `dataset.xlsx` ke folder `MyDrive/`

4. **Jalankan sel secara berurutan** (Runtime → Run All)

5. **Ubah path dataset** di sel Step 3:
   ```python
   DATASET_PATH = '/content/drive/MyDrive/dataset.xlsx'  # ← sesuaikan
   ```

6. **Ubah path penyimpanan model** di sel Step 9:
   ```python
   SAVE_DIR = '/content/drive/MyDrive/OlimpiAI/'  # ← sesuaikan
   ```

7. **Download model** setelah selesai training:
   - `model_olimpiade.pkl`
   - `scaler_olimpiade.pkl`
   - Letakkan di folder yang sama dengan `app.py`

---

## 📖 Cara Penggunaan

### Mode 1: Input Satu Siswa

1. Pilih tab **"👤 Input Satu Siswa"**
2. Isi nama/ID siswa (opsional)
3. Masukkan skor 6 bidang (0–100) menggunakan input angka
4. Klik tombol **"🔍 Analisis Kesiapan Olimpiade"**
5. Lihat hasil: status, radar chart, confidence, review, rekomendasi, dan saran

### Mode 2: Upload File Excel

#### Format File Excel yang Diperlukan

File Excel harus memiliki kolom berikut (header baris pertama):

| NUM_ALJ | NUM_GEO | NUM_BIL | NUM_DAT | NUM_L3 | LIT |
|---------|---------|---------|---------|--------|-----|
| 85.5 | 78.3 | 92.1 | 76.8 | 88.4 | 91.2 |
| 55.2 | 61.0 | 48.7 | 60.5 | 57.3 | 65.8 |

Kolom opsional yang dikenali: `Nama`, `Nama Siswa`, `Nama/ID Siswa`, `ID`, `ID Siswa`

#### Template Excel Siap Pakai

Download template: [template_input_siswa.xlsx](#) *(akan tersedia setelah clone repo)*

#### Langkah Upload:

1. Pilih tab **"📁 Upload File Excel"**
2. Klik area upload atau drag & drop file `.xlsx`
3. Pastikan kolom sesuai format (ditampilkan preview 5 baris)
4. Klik **"🚀 Analisis Semua Siswa"**
5. Lihat dashboard ringkasan dan tabel hasil
6. Klik **"⬇️ Download Laporan Excel"** untuk mengunduh laporan lengkap

---

## 🚀 Deployment ke Streamlit Cloud

### Langkah-langkah Deploy:

1. **Fork/clone repository** ini ke akun GitHub Anda

2. **Pastikan file berikut ada di root repository:**
   ```
   app.py
   requirements.txt
   model_olimpiade.pkl
   scaler_olimpiade.pkl
   ```

3. **Buka** [share.streamlit.io](https://share.streamlit.io)

4. **Login** dengan akun GitHub

5. Klik **"New app"** → pilih repository → branch `main` → file `app.py`

6. Klik **"Deploy!"** — tunggu beberapa menit

7. ✅ Aplikasi live di URL: `https://[nama-app].streamlit.app`

---

## 📊 Hasil Model

### Performa Klasifikasi

| Kelas | Precision | Recall | F1-Score |
|-------|-----------|--------|----------|
| Tidak Siap | 1.00 | 0.99 | 1.00 |
| Potensial | 0.99 | 0.99 | 0.99 |
| Siap Olimpiade | 0.99 | 0.99 | 0.99 |
| **Weighted Avg** | **0.99** | **0.99** | **0.99** |

**Overall Accuracy: 99%**  
**Cross-Validation (5-fold): 0.9923 ± 0.0008**

### Distribusi Dataset

| Status | Jumlah | Persentase |
|--------|--------|------------|
| Tidak Siap | 12.936 | 43,8% |
| Potensial | 12.199 | 41,3% |
| Siap Olimpiade | 4.424 | 14,9% |

---

## 👥 Tim

| Nama | NIM | Peran |
|------|-----|-------|
| [Nama 1] | [NIM] | Machine Learning Engineer |
| [Nama 2] | [NIM] | Frontend Developer |
| [Nama 3] | [NIM] | Data Analyst |

**Program Studi:** Pendidikan Matematika  
**Mata Kuliah:** Data Mining  
**Tahun:** 2024

---

## 📄 Lisensi

Proyek ini dibuat untuk keperluan akademik. Dataset dan model hanya untuk tujuan pendidikan.

---

<div align="center">
  <strong>OlimpiAI</strong> · Pendidikan Matematika · Data Mining 2024<br>
  Dibuat dengan ❤️ menggunakan Python, Scikit-learn, dan Streamlit
</div>
