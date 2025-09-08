
## Cara Menjalankan

### 1. Aktifkan Virtual Environment

```sh
.\scraper_env\Scripts\activate
```

### 2. Install Dependency (jika belum)

```sh
pip install pandas openpyxl googlesearch-python
```

### 3. Scraping URL Karir

Jalankan:
```sh
python careers_scraper.py
```
Hasil akan tersimpan di `career_urls.xlsx`.

### 4. Analisis & Breakdown Data

Jalankan:
```sh
python breakdown.py
```
