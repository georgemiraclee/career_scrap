from googlesearch import search
import pandas as pd

# Query pencarian dengan beberapa domain
query = "(site:.id OR site:.co.id OR site:.com) careers OR karir OR jobs"

# Scrap URL dari Google
urls = []
for result in search(query, num_results=500, lang="id"):  # bisa atur num_results lebih banyak
    urls.append(result)

# Simpan ke file Excel
df = pd.DataFrame(urls, columns=["Career URLs"])
df.to_excel("career_urls.xlsx", index=False)

print("✅ URL careers berhasil disimpan ke career_urls.xlsx")
