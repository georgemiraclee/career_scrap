import pandas as pd
import re

# === 1. Baca file hasil kumpulan URL (harus ada Career URLs) ===
df = pd.read_excel("career_urls.xlsx")

# === 2. Mapping kategori lengkap berdasarkan semua URL ===
kategori_mapping = {
    # Perbankan & Keuangan
    "bri": "Perbankan & Keuangan",
    "bankmandiri": "Perbankan & Keuangan", 
    "bca": "Perbankan & Keuangan",
    "btn": "Perbankan & Keuangan",
    "cimbniaga": "Perbankan & Keuangan",
    "danamon": "Perbankan & Keuangan",
    "maybank": "Perbankan & Keuangan",
    "hsbc": "Perbankan & Keuangan",
    "uobgroup": "Perbankan & Keuangan",
    "pegadaian": "Perbankan & Keuangan",
    "bi.go.id": "Perbankan & Keuangan",
    "adira": "Perbankan & Keuangan",
    "fifgroup": "Perbankan & Keuangan",

    # Otomotif & Manufaktur
    "astra": "Otomotif & Manufaktur",
    "toyota": "Otomotif & Manufaktur",
    "honda": "Otomotif & Manufaktur",
    "yamaha": "Otomotif & Manufaktur",
    "bmwgroup": "Otomotif & Manufaktur",
    "mercedes": "Otomotif & Manufaktur",
    "volvo": "Otomotif & Manufaktur",
    "trakindo": "Otomotif & Manufaktur",
    "astragraphia": "Otomotif & Manufaktur",
    "continental": "Otomotif & Manufaktur",
    "ford": "Otomotif & Manufaktur",
    "tesla": "Otomotif & Manufaktur",
    "bosch": "Otomotif & Manufaktur",

    # Media & Broadcasting
    "transtv": "Media & Broadcasting",
    "metrotvnews": "Media & Broadcasting",
    "jawapos": "Media & Broadcasting",
    "kompas": "Media & Broadcasting",
    "bisnisindonesia": "Media & Broadcasting",
    "transvision": "Media & Broadcasting",

    # FMCG (Fast Moving Consumer Goods)
    "nestle": "FMCG",
    "danone": "FMCG",
    "garudafood": "FMCG",
    "djarum": "FMCG",
    "indomaret": "FMCG",
    "alfamart": "FMCG",
    "mcdonalds": "FMCG",
    "coca-cola": "FMCG",
    "sariroti": "FMCG",
    "mayora": "FMCG",
    "paragon": "FMCG",
    "wings": "FMCG",
    "richeesefactory": "FMCG",
    "unilever": "FMCG",
    "cargill": "FMCG",
    "pepsico": "FMCG",
    "japfacomfeed": "FMCG",
    "fonterra": "FMCG",
    "kao": "FMCG",
    "ferrero": "FMCG",
    "colgate": "FMCG",
    "sushiro": "FMCG",

    # Energi & Pertambangan
    "pertamina": "Energi & Pertambangan",
    "ptfi": "Energi & Pertambangan",
    "freeport": "Energi & Pertambangan",
    "chevron": "Energi & Pertambangan",
    "bp.com": "Energi & Pertambangan",
    "totalenergies": "Energi & Pertambangan",
    "thiess": "Energi & Pertambangan",
    "pamapersada": "Energi & Pertambangan",
    "petrosea": "Energi & Pertambangan",
    "haritanickel": "Energi & Pertambangan",
    "shell": "Energi & Pertambangan",
    "engie": "Energi & Pertambangan",

    # Telekomunikasi
    "telkom": "Telekomunikasi",
    "ioh": "Telekomunikasi",
    "indosat": "Telekomunikasi",
    "mitratel": "Telekomunikasi",
    "transvision": "Telekomunikasi",
    "xlsmart": "Telekomunikasi",

    # Teknologi & Startup
    "shopee": "Teknologi & Startup",
    "tokopedia": "Teknologi & Startup",
    "gojek": "Teknologi & Startup",
    "gotocompany": "Teknologi & Startup",
    "grab": "Teknologi & Startup",
    "ruangguru": "Teknologi & Startup",
    "mekari": "Teknologi & Startup",
    "blibli": "Teknologi & Startup",
    "dana.id": "Teknologi & Startup",
    "lazada": "Teknologi & Startup",
    "tiktok": "Teknologi & Startup",
    "google": "Teknologi & Startup",
    "apple": "Teknologi & Startup",
    "microsoft": "Teknologi & Startup",
    "oracle": "Teknologi & Startup",
    "cisco": "Teknologi & Startup",
    "accenture": "Teknologi & Startup",
    "ibm": "Teknologi & Startup",
    "amazon": "Teknologi & Startup",
    "linkedin": "Teknologi & Startup",
    "meta": "Teknologi & Startup",
    "infomedia": "Teknologi & Startup",
    "digiserve": "Teknologi & Startup",
    "quipper": "Teknologi & Startup",
    "dibimbing": "Teknologi & Startup",
    "mind.id": "Teknologi & Startup",

    # Retail
    "map.co.id": "Retail",
    "ikea": "Retail",
    "uniqlo": "Retail",
    "fastretailing": "Retail",
    "hm.com": "Retail",
    "mrdiy": "Retail",
    "gramedia": "Retail",
    "charleskeith": "Retail",
    "yogyagroup": "Retail",
    "decathlon": "Retail",

    # Healthcare & Farmasi
    "herminahospitals": "Healthcare & Farmasi",
    "siloamhospitals": "Healthcare & Farmasi",
    "altiushospitals": "Healthcare & Farmasi",
    "admedika": "Healthcare & Farmasi",
    "basf": "Healthcare & Farmasi",
    "bayer": "Healthcare & Farmasi",
    "roche": "Healthcare & Farmasi",
    "novartis": "Healthcare & Farmasi",
    "johnson": "Healthcare & Farmasi",
    "abbvie": "Healthcare & Farmasi",
    "baxter": "Healthcare & Farmasi",
    "medion": "Healthcare & Farmasi",
    "dexa-group": "Healthcare & Farmasi",
    "merck": "Healthcare & Farmasi",

    # Hospitality & Pariwisata
    "ihg": "Hospitality & Pariwisata",
    "hyatt": "Hospitality & Pariwisata",
    "mandarinoriental": "Hospitality & Pariwisata",
    "accor": "Hospitality & Pariwisata",
    "ismaya": "Hospitality & Pariwisata",
    "belmond": "Hospitality & Pariwisata",

    # Properti & Konstruksi
    "ciputragroup": "Properti & Konstruksi",
    "summarecon": "Properti & Konstruksi",
    "prima": "Properti & Konstruksi",

    # Transportasi & Logistik
    "jakartamrt": "Transportasi & Logistik",
    "lrtjakarta": "Transportasi & Logistik",
    "anteraja": "Transportasi & Logistik",
    "dhl": "Transportasi & Logistik",
    "samudera": "Transportasi & Logistik",

    # Asuransi
    "zurich": "Asuransi",
    "haleon": "Asuransi",

    # Konsultan & Jasa Profesional
    "kpmg": "Konsultan & Jasa Profesional",
    "pwc": "Konsultan & Jasa Profesional",
    "ey.com": "Konsultan & Jasa Profesional",
    "deloitte": "Konsultan & Jasa Profesional",
    "mckinsey": "Konsultan & Jasa Profesional",
    "bcg": "Konsultan & Jasa Profesional",
    "bain": "Konsultan & Jasa Profesional",

    # Pendidikan
    "sevima": "Pendidikan",
    "britishcouncil": "Pendidikan",
    "coursera": "Pendidikan",
    "nusaputra": "Pendidikan",
    "unpad": "Pendidikan",
    "its.ac.id": "Pendidikan",

    # Pemerintah & BUMN
    "kemlu": "Pemerintah & BUMN",
    "kemnaker": "Pemerintah & BUMN",
    "bumn": "Pemerintah & BUMN",

    # Industri Kimia & Material
    "spil": "Industri Kimia & Material",
    "aprilasia": "Industri Kimia & Material",
    "clariant": "Industri Kimia & Material",

    # Gaming & Entertainment
    "playstation": "Gaming & Entertainment",
    "king": "Gaming & Entertainment",
    "wbd": "Gaming & Entertainment",

    # Perdagangan & Distribusi
    "dksh": "Perdagangan & Distribusi",
    "ot.id": "Perdagangan & Distribusi",
    "triputra": "Perdagangan & Distribusi",

    # Portal Lowongan Kerja Umum
    "karir.com": "Portal Lowongan Kerja",
    "jobstreet": "Portal Lowongan Kerja",
    "indeed": "Portal Lowongan Kerja",
    "linkedin": "Portal Lowongan Kerja",
    "kalibrr": "Portal Lowongan Kerja",
    "dealls": "Portal Lowongan Kerja",
    "gotjob": "Portal Lowongan Kerja",
    "karirlink": "Portal Lowongan Kerja",
    "gojobs": "Portal Lowongan Kerja",
    "prosple": "Portal Lowongan Kerja",
    "talentics": "Portal Lowongan Kerja",
    "concentrix": "Portal Lowongan Kerja",
    "workable": "Portal Lowongan Kerja",

    # Lainnya
    "huayi": "Lainnya",
    "akari": "Lainnya",
    "surinusantara": "Lainnya",
    "gft": "Lainnya",
    "mitraplumbon": "Lainnya",
    "agrinesia": "Lainnya",
    "ocs": "Lainnya",
    "nielsen": "Lainnya",
    "reska": "Lainnya",
    "alto": "Lainnya",
    "hukumonline": "Lainnya",
    "alamtri": "Lainnya",
    "b-universe": "Lainnya",
    "app.co.id": "Lainnya",
    "karirmis": "Lainnya",
    "aio": "Lainnya",
    "gli": "Lainnya",
    "sos": "Lainnya",
    "kino": "Lainnya",
    "uccareer": "Lainnya",
    "globalcareermarket": "Lainnya",
    "ncrvoyix": "Lainnya",
    "transcom": "Lainnya",
    "mastercard": "Lainnya",
    "lockheed": "Lainnya",
    "factset": "Lainnya",
    "rtx": "Lainnya",
    "expedia": "Lainnya",
    "hitachi": "Lainnya",
    "thomsonreuters": "Lainnya",
    "rea-group": "Lainnya",
    "iqvia": "Lainnya",
    "relx": "Lainnya",
    "jio": "Lainnya",
    "frieslandcampina": "Lainnya",
    "comcast": "Lainnya",
    "foundever": "Lainnya",
    "jaguar": "Lainnya",
    "one.com": "Lainnya",
    "jacobs": "Lainnya",
    "ultrasakti": "Lainnya",
    "tp.com": "Lainnya",
    "greensm": "Lainnya",
    "fortrea": "Lainnya",
    "kbr": "Lainnya",
    "smartrecruiters": "Lainnya",
}

# === 3. Nama perusahaan mapping lengkap ===
nama_perusahaan_mapping = {
    # Perbankan
    "bri": "Bank Rakyat Indonesia",
    "bankmandiri": "Bank Mandiri",
    "bca": "Bank Central Asia",
    "btn": "Bank BTN",
    "cimbniaga": "CIMB Niaga",
    "danamon": "Bank Danamon",
    "maybank": "Maybank Indonesia", 
    "hsbc": "HSBC Indonesia",
    "uobgroup": "UOB Indonesia",
    "pegadaian": "Pegadaian",
    "bi.go.id": "Bank Indonesia",
    "adira": "Adira Finance",

    # Otomotif
    "astra": "Astra International",
    "bmwgroup": "BMW Group Indonesia",
    "toyota": "Toyota Astra Motor",
    "volvo": "Volvo Group",
    "mercedes": "Mercedes-Benz Indonesia",
    "trakindo": "Trakindo Utama",
    "astragraphia": "Astragraphia",
    "continental": "Continental Indonesia",
    "ford": "Ford Motor Indonesia",
    "tesla": "Tesla",
    "bosch": "Robert Bosch Indonesia",

    # Teknologi & Startup
    "shopee": "Shopee Indonesia",
    "tokopedia": "Tokopedia",
    "gojek": "Gojek",
    "gotocompany": "GoTo Group",
    "grab": "Grab Indonesia",
    "ruangguru": "Ruangguru",
    "mekari": "Mekari",
    "blibli": "Blibli",
    "dana.id": "DANA Indonesia",
    "lazada": "Lazada Indonesia",
    "tiktok": "TikTok Indonesia",
    "google": "Google Indonesia",
    "apple": "Apple",
    "microsoft": "Microsoft",
    "oracle": "Oracle",
    "cisco": "Cisco",
    "accenture": "Accenture",
    "meta": "Meta (Facebook)",
    "amazon": "Amazon",
    "linkedin": "LinkedIn",
    "infomedia": "Infomedia Nusantara",
    "quipper": "Quipper",
    "dibimbing": "Dibimbing.id",

    # FMCG
    "nestle": "Nestlé Indonesia",
    "danone": "Danone Indonesia",
    "garudafood": "Garuda Food",
    "djarum": "Djarum",
    "indomaret": "Indomaret Group",
    "mcdonalds": "McDonald's Indonesia",
    "coca-cola": "Coca-Cola Indonesia",
    "sariroti": "Sari Roti",
    "mayora": "Mayora Indah",
    "richeesefactory": "Richeese Factory",
    "unilever": "Unilever Indonesia",
    "cargill": "Cargill Indonesia",
    "pepsico": "PepsiCo Indonesia",
    "japfacomfeed": "Japfa Comfeed",
    "kao": "Kao Indonesia",
    "colgate": "Colgate-Palmolive",

    # Energi & Pertambangan
    "pertamina": "Pertamina",
    "ptfi": "PT Freeport Indonesia",
    "chevron": "Chevron Indonesia",
    "bp.com": "BP Indonesia",
    "totalenergies": "TotalEnergies",
    "thiess": "Thiess Indonesia",
    "petrosea": "Petrosea",
    "haritanickel": "Harita Nickel",
    "shell": "Shell Indonesia",

    # Telekomunikasi
    "telkom": "Telkom Indonesia",
    "mitratel": "Mitratel",
    "xlsmart": "XL Axiata",
    "transvision": "Transvision",

    # Healthcare & Farmasi
    "herminahospitals": "Hermina Hospitals",
    "siloamhospitals": "Siloam Hospitals",
    "admedika": "Admedika",
    "basf": "BASF Indonesia",
    "bayer": "Bayer Indonesia",
    "roche": "Roche Indonesia",
    "novartis": "Novartis Indonesia",
    "johnson": "Johnson & Johnson",
    "medion": "Medion",

    # Retail
    "map.co.id": "MAP Group",
    "uniqlo": "Uniqlo Indonesia",
    "mrdiy": "MR.DIY Indonesia",
    "gramedia": "Gramedia",
    "decathlon": "Decathlon Indonesia",
    "yogyagroup": "Yogya Group",

    # Media
    "transtv": "Trans TV",
    "metrotvnews": "Metro TV",
    "kompas": "Kompas Gramedia",
    "jawapos": "Jawa Pos Group",

    # Properti
    "ciputragroup": "Ciputra Group",
    "summarecon": "Summarecon",

    # Transportasi
    "jakartamrt": "MRT Jakarta",
    "anteraja": "AnterAja",
    "dhl": "DHL Indonesia",
    "samudera": "Samudera Indonesia",

    # Portal Karir
    "jobstreet": "JobStreet Indonesia",
    "karir.com": "Karir.com",
    "indeed": "Indeed Indonesia",
    "kalibrr": "Kalibrr",
    "dealls": "Dealls",
    "karirlink": "KarirLink",

    # Hospitality
    "ihg": "InterContinental Hotels Group",
    "hyatt": "Hyatt Hotels",
    "ismaya": "Ismaya Group",

    # Pemerintah
    "kemlu": "Kementerian Luar Negeri",
    "kemnaker": "Kementerian Ketenagakerjaan",
}

# === 4. Fungsi deteksi kategori & nama perusahaan yang lebih akurat ===
def detect_category(url):
    if pd.isna(url) or not isinstance(url, str):
        return "Lainnya"
    
    url_lower = url.lower()
    
    # Prioritas pengecekan berdasarkan spesifisitas
    for keyword, kategori in sorted(kategori_mapping.items(), key=lambda x: len(x[0]), reverse=True):
        if keyword in url_lower:
            return kategori
    
    return "Lainnya"

def detect_company(url):
    if pd.isna(url) or not isinstance(url, str):
        return "Unknown"
    
    url_lower = url.lower()
    
    # Cek mapping nama perusahaan terlebih dahulu
    for keyword, nama in sorted(nama_perusahaan_mapping.items(), key=lambda x: len(x[0]), reverse=True):
        if keyword in url_lower:
            return nama
    
    # Jika tidak ada di mapping, ekstrak dari domain
    try:
        domain = url.split("//")[-1].split("/")[0]
        # Bersihkan domain dari www. dan subdomain
        domain_parts = domain.split(".")
        if len(domain_parts) >= 2:
            if domain_parts[0] == "www":
                return domain_parts[1].title()
            elif domain_parts[0] in ["careers", "career", "karir", "jobs", "recruit"]:
                return domain_parts[1].title()
            else:
                return domain_parts[0].title()
        return domain
    except:
        return "Unknown"

def extract_industry_insights(df):
    """Ekstrak insights industri dari data"""
    kategori_counts = df['Kategori'].value_counts()
    total_companies = len(df)
    
    insights = {
        'total_companies': total_companies,
        'category_distribution': kategori_counts.to_dict(),
        'top_5_categories': kategori_counts.head().to_dict(),
        'category_percentages': (kategori_counts / total_companies * 100).round(2).to_dict()
    }
    
    return insights

# === 5. Tambahkan hasil ke dataframe ===
print("🔄 Memproses breakdown kategori dan nama perusahaan...")

df["Kategori"] = df["Career URLs"].apply(detect_category)
df["Nama Perusahaan"] = df["Career URLs"].apply(detect_company)

# Tambahkan kolom tambahan untuk analisis
df["Domain"] = df["Career URLs"].apply(lambda x: x.split("//")[-1].split("/")[0] if pd.notna(x) else "")
df["Is_Indonesian_Company"] = df["Career URLs"].apply(
    lambda x: any(tld in x.lower() for tld in ['.co.id', '.go.id', '.id']) if pd.notna(x) else False
)

# === 6. Generate insights ===
insights = extract_industry_insights(df)

print("\n📊 BREAKDOWN HASIL:")
print(f"Total Perusahaan: {insights['total_companies']}")
print(f"\nTop 5 Kategori:")
for kategori, jumlah in insights['top_5_categories'].items():
    percentage = insights['category_percentages'][kategori]
    print(f"  • {kategori}: {jumlah} perusahaan ({percentage}%)")

# === 7. Simpan hasil ===
output_file = "breakdown_urls_complete.xlsx"
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    # Sheet utama dengan semua data
    df.to_excel(writer, sheet_name='Complete Data', index=False)
    
    # Sheet summary per kategori
    summary_df = df.groupby('Kategori').agg({
        'Nama Perusahaan': 'count',
        'Is_Indonesian_Company': 'sum'
    }).rename(columns={'Nama Perusahaan': 'Jumlah Perusahaan', 'Is_Indonesian_Company': 'Perusahaan Indonesia'})
    summary_df['Persentase'] = (summary_df['Jumlah Perusahaan'] / len(df) * 100).round(2)
    summary_df.to_excel(writer, sheet_name='Summary by Category')
    
    # Sheet perusahaan Indonesia vs Multinasional
    indo_vs_multi = df.groupby(['Kategori', 'Is_Indonesian_Company']).size().unstack(fill_value=0)
    indo_vs_multi.columns = ['Multinasional', 'Indonesia']
    indo_vs_multi.to_excel(writer, sheet_name='Indonesia vs Multinational')

print(f"✅ Breakdown lengkap berhasil dibuat -> {output_file}")
print(f"📁 File berisi 3 sheets: Complete Data, Summary by Category, Indonesia vs Multinational")

# === 8. Tampilkan distribusi kategori ===
print(f"\n📈 DISTRIBUSI LENGKAP:")
for kategori, jumlah in df['Kategori'].value_counts().items():
    percentage = (jumlah / len(df) * 100)
    print(f"  {kategori}: {jumlah} perusahaan ({percentage:.1f}%)")