# 🏭 GudangKu Bot

Sistem manajemen stok gudang via **Telegram Bot + Mini App** dengan export Excel.

## Fitur
| Fitur | Bot | Mini App |
|-------|-----|----------|
| Lihat stok terkini | ✅ | ✅ |
| Input masuk/keluar | ✅ | ✅ |
| Input retur bagus & reject | ✅ | ✅ |
| Tambah produk baru | ✅ | ✅ |
| Laporan per periode | ✅ | ✅ |
| Download Excel (.xlsx) | ✅ | ✅ |
| Peringatan stok rendah | - | ✅ |

---

## 🚀 Setup (15 menit)

### Langkah 1 — Buat bot di Telegram

1. Buka `@BotFather` di Telegram
2. Kirim `/newbot`
3. Ikuti instruksi, catat **BOT_TOKEN**
4. Kirim `/newapp` → pilih bot kamu → **Mini App name**: GudangKu
5. Untuk URL Mini App: isi dulu sementara `https://example.com`, nanti diupdate

### Langkah 2 — Deploy ke Railway (gratis)

1. Buat akun di [railway.app](https://railway.app) (login via GitHub)
2. Klik **New Project → Deploy from GitHub repo**
3. Upload/push folder `gudang-bot` ke GitHub kamu dulu
4. Setelah terhubung, Railway akan auto-detect dan build

**Set Environment Variables di Railway:**
```
BOT_TOKEN    = <token dari BotFather>
WEBHOOK_URL  = https://<nama-app>.up.railway.app
DB_PATH      = /data/warehouse.db
```

5. Setelah deploy selesai, salin URL dari Railway (misal `https://gudangku-production.up.railway.app`)
6. Isi `WEBHOOK_URL` dengan URL tersebut → **Redeploy**

### Langkah 3 — Update Mini App URL di BotFather

1. Buka `@BotFather` → `/myapps` → pilih GudangKu
2. Ubah URL ke: `https://your-app.railway.app/app`

### Langkah 4 — Test

1. Buka bot kamu di Telegram
2. Kirim `/start`
3. Klik tombol **📱 Buka Mini App Gudang**
4. Selesai! 🎉

---

## 🔧 Perintah Bot

| Perintah | Fungsi |
|----------|--------|
| `/start` | Menu utama dengan semua tombol |
| `/stok`  | Lihat saldo stok semua produk |
| `/batal` | Batalkan input yang sedang berjalan |

**Tombol di menu:**
- 📦 Stok Terkini
- 📊 Laporan Bulan Ini
- 📥 Input Masuk / 📤 Input Keluar
- 🔄 Retur Bagus / ⚠️ Retur Reject
- ➕ Tambah Produk
- 📥 Download Excel

---

## 📡 API Endpoints

| Method | Path | Fungsi |
|--------|------|--------|
| GET | `/api/products` | Semua produk + stok |
| POST | `/api/products` | Tambah produk |
| GET | `/api/transactions` | Riwayat transaksi |
| POST | `/api/transactions` | Tambah transaksi |
| GET | `/api/report?start=YYYY-MM-DD&end=YYYY-MM-DD` | Laporan per periode |
| GET | `/api/report/excel?start=...&end=...` | Download Excel |
| GET | `/app` | Mini App HTML |
| GET | `/health` | Health check |

---

## 🗄️ Database

SQLite disimpan di `/data/warehouse.db` (persistent di Railway via Volume).

**Rumus saldo:**
```
Saldo Akhir = Stok Awal + Masuk − Keluar + Retur Bagus
```
> Retur Reject dicatat tapi tidak menambah stok (barang rusak)

---

## 🛠️ Troubleshooting

**Bot tidak merespon:**
- Cek `WEBHOOK_URL` sudah benar dan tanpa trailing slash
- Pastikan app sudah jalan: buka `https://your-app.railway.app/health`

**Data hilang:**
- Pastikan Volume `/data` sudah di-mount di Railway
- Jangan pakai Render free tier (filesystem ephemeral / reset tiap deploy)

**Mini App tidak buka:**
- URL di BotFather harus HTTPS
- URL harus mengarah ke `https://your-app.railway.app/app`

---

## 📁 Struktur File

```
gudang-bot/
├── main.py          ← Server utama (FastAPI + Bot)
├── app.html         ← Mini App Telegram
├── requirements.txt
├── Procfile
├── railway.toml
├── .env.example
└── README.md
```
