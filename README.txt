PANDUAN STREAMLIT CONVERTER FAKTUR PAJAK v9 - DENGAN LOGIN

Fitur utama:
1. Login/otorisasi sebelum user bisa membuka converter.
2. Support e-Faktur Lama dan Coretax.
3. Bisa upload banyak PDF.
4. Bisa output dipisah per PDF atau digabung menjadi 1 Excel.
5. Multi-page dan multi-item.
6. DPP/PPN/Uang Muka hanya diisi pada item pertama per faktur agar tidak double.

CARA JALAN LOKAL:
1. Install library:
   pip install -r requirements_faktur_v9_auth.txt

2. Jalankan:
   streamlit run streamlit_faktur_pajak_app_v5_login_auth.py

LOGIN DEFAULT UNTUK TESTING LOKAL:
Username: admin
Password: GantiPassword123!

WAJIB DIGANTI SEBELUM DIPUBLISH ONLINE.

REKOMENDASI UNTUK STREAMLIT COMMUNITY CLOUD:
Jangan simpan password asli di script. Gunakan menu Secrets di Streamlit Cloud.

Contoh isi Secrets:

[users]
admin = "sha256$ISI_HASH_PASSWORD_ADMIN"
user1 = "sha256$ISI_HASH_PASSWORD_USER1"
user2 = "sha256$ISI_HASH_PASSWORD_USER2"

Cara membuat hash password:
python -c "import hashlib; print(hashlib.sha256('password_anda'.encode()).hexdigest())"

Contoh:
Jika password adalah GantiPassword123!, hash-nya:
b1dcd9ff7c622d9ab4594e3f96699e9ef6befc03ee267909a0f6b10454a48c6e

Maka ditulis:
admin = "sha256$b1dcd9ff7c622d9ab4594e3f96699e9ef6befc03ee267909a0f6b10454a48c6e"

SARAN KEAMANAN:
1. Jangan commit file .streamlit/secrets.toml ke GitHub public.
2. Untuk aplikasi online, gunakan Streamlit Cloud Secrets.
3. Ganti password default.
4. Setiap orang sebaiknya punya username sendiri agar lebih mudah dicabut aksesnya.
5. Mekanisme login ini cukup untuk pembatasan akses sederhana, tetapi bukan sistem enterprise-grade.
