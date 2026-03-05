"""
GudangKu Bot — FastAPI + python-telegram-bot (webhook mode)
Deploy ke Railway / Render (free tier)
"""

import io, os, logging
from contextlib import asynccontextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import sqlite3
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import uvicorn

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, StreamingResponse
from pydantic import BaseModel

from telegram import (
    InlineKeyboardButton, InlineKeyboardMarkup,
    Update, WebAppInfo,
)
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler,
    ContextTypes, ConversationHandler, MessageHandler, filters,
)

# ──────────────────────────────────────────────────────────────────────
# Config
# ──────────────────────────────────────────────────────────────────────
logging.basicConfig(format="%(asctime)s %(levelname)s %(message)s", level=logging.INFO)
log = logging.getLogger(__name__)

BOT_TOKEN   = os.environ.get("BOT_TOKEN", "")
WEBHOOK_URL = os.environ.get("WEBHOOK_URL", "")   # https://yourapp.railway.app
DB_PATH     = os.environ.get("DB_PATH", "/data/warehouse.db")

# ──────────────────────────────────────────────────────────────────────
# Database
# ──────────────────────────────────────────────────────────────────────
def _conn():
    Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(DB_PATH)
    c.row_factory = sqlite3.Row
    return c

def init_db():
    c = _conn()
    c.executescript("""
        CREATE TABLE IF NOT EXISTS products (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            nama       TEXT NOT NULL,
            jenis      TEXT DEFAULT '',
            varian     TEXT DEFAULT '',
            stok_awal  INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS transactions (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id   INTEGER NOT NULL,
            tanggal      TEXT NOT NULL,
            masuk        INTEGER DEFAULT 0,
            keluar       INTEGER DEFAULT 0,
            retur_bagus  INTEGER DEFAULT 0,
            retur_reject INTEGER DEFAULT 0,
            keterangan   TEXT DEFAULT '',
            created_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (product_id) REFERENCES products(id)
        );
    """)
    if c.execute("SELECT COUNT(*) FROM products").fetchone()[0] == 0:
        c.executemany(
            "INSERT INTO products (nama,jenis,varian,stok_awal) VALUES (?,?,?,?)",
            [
                ("Beras Premium",  "Sembako",    "5kg",    150),
                ("Minyak Goreng",  "Sembako",    "1 Liter",200),
                ("Gula Pasir",     "Sembako",    "1kg",     80),
                ("Tepung Terigu",  "Bahan Kue",  "1kg",     60),
            ],
        )
    c.commit(); c.close()

# ── CRUD helpers ──────────────────────────────────────────────────────
def db_products():
    c = _conn()
    rows = c.execute("SELECT * FROM products ORDER BY id").fetchall()
    c.close(); return [dict(r) for r in rows]

def db_product(pid):
    c = _conn()
    r = c.execute("SELECT * FROM products WHERE id=?", (pid,)).fetchone()
    c.close(); return dict(r) if r else None

def db_stock(pid):
    c = _conn()
    p = c.execute("SELECT stok_awal FROM products WHERE id=?", (pid,)).fetchone()
    if not p: c.close(); return 0
    t = c.execute(
        "SELECT COALESCE(SUM(masuk),0) m, COALESCE(SUM(keluar),0) k, COALESCE(SUM(retur_bagus),0) rb "
        "FROM transactions WHERE product_id=?", (pid,)
    ).fetchone()
    c.close(); return p["stok_awal"] + t["m"] - t["k"] + t["rb"]

def db_report(start: str, end: str):
    c = _conn()
    result = []
    for p in c.execute("SELECT * FROM products ORDER BY id").fetchall():
        pid = p["id"]
        bef = c.execute(
            "SELECT COALESCE(SUM(masuk),0) m,COALESCE(SUM(keluar),0) k,COALESCE(SUM(retur_bagus),0) rb "
            "FROM transactions WHERE product_id=? AND tanggal<?", (pid, start)
        ).fetchone()
        stok_awal = p["stok_awal"] + bef["m"] - bef["k"] + bef["rb"]
        dur = c.execute(
            "SELECT COALESCE(SUM(masuk),0) masuk, COALESCE(SUM(keluar),0) keluar,"
            " COALESCE(SUM(retur_bagus),0) retur_bagus, COALESCE(SUM(retur_reject),0) retur_reject "
            "FROM transactions WHERE product_id=? AND tanggal>=? AND tanggal<=?",
            (pid, start, end)
        ).fetchone()
        result.append({
            "id": pid, "nama": p["nama"], "jenis": p["jenis"], "varian": p["varian"],
            "stok_awal": stok_awal,
            "masuk": dur["masuk"], "keluar": dur["keluar"],
            "retur_bagus": dur["retur_bagus"], "retur_reject": dur["retur_reject"],
            "saldo_akhir": stok_awal + dur["masuk"] - dur["keluar"] + dur["retur_bagus"],
        })
    c.close(); return result

def db_add_tx(product_id, tanggal, masuk=0, keluar=0, retur_bagus=0, retur_reject=0, keterangan=""):
    c = _conn()
    c.execute(
        "INSERT INTO transactions (product_id,tanggal,masuk,keluar,retur_bagus,retur_reject,keterangan) "
        "VALUES (?,?,?,?,?,?,?)",
        (product_id, tanggal, masuk, keluar, retur_bagus, retur_reject, keterangan)
    )
    c.commit(); c.close()

def db_add_product(nama, jenis, varian, stok_awal):
    c = _conn()
    cur = c.execute("INSERT INTO products (nama,jenis,varian,stok_awal) VALUES (?,?,?,?)",
                    (nama, jenis, varian, stok_awal))
    pid = cur.lastrowid; c.commit(); c.close(); return pid

def db_transactions(limit=50):
    c = _conn()
    rows = c.execute(
        "SELECT t.*,p.nama,p.varian FROM transactions t "
        "JOIN products p ON t.product_id=p.id ORDER BY t.tanggal DESC,t.id DESC LIMIT ?", (limit,)
    ).fetchall()
    c.close(); return [dict(r) for r in rows]

# ── Excel export ──────────────────────────────────────────────────────
def make_excel(start: str, end: str) -> bytes:
    data = db_report(start, end)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Laporan Gudang"

    navy = PatternFill("solid", fgColor="1A3A5C")
    gold = PatternFill("solid", fgColor="F59E0B")
    dark = PatternFill("solid", fgColor="070C14")
    alt  = PatternFill("solid", fgColor="F1F5F9")
    wht  = PatternFill("solid", fgColor="FFFFFF")
    thin = Border(*(Side(style="thin", color="D1D5DB") for _ in range(4)))
    thin = Border(left=Side(style="thin",color="D1D5DB"), right=Side(style="thin",color="D1D5DB"),
                  top=Side(style="thin",color="D1D5DB"), bottom=Side(style="thin",color="D1D5DB"))
    center = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A1:I1"); ws["A1"] = "LAPORAN STOK GUDANG"
    ws["A1"].font = Font(color="F59E0B", bold=True, size=16)
    ws["A1"].alignment = center; ws["A1"].fill = dark

    ws.merge_cells("A2:I2")
    ws["A2"] = f"Periode: {start} s/d {end}   |   Dicetak: {datetime.now().strftime('%d %B %Y %H:%M')}"
    ws["A2"].font = Font(color="94A3B8", size=10)
    ws["A2"].alignment = center
    ws["A2"].fill = PatternFill("solid", fgColor="0D1521")
    ws.append([])

    headers = ["Nama Produk","Jenis","Varian","Stok Awal","Masuk","Keluar","Retur Bagus","Retur Reject","Saldo Akhir"]
    ws.append(headers)
    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=i)
        cell.fill = navy; cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = center; cell.border = thin

    for ri, r in enumerate(data, 5):
        f = alt if ri % 2 == 0 else wht
        vals = [r["nama"],r["jenis"],r["varian"],r["stok_awal"],r["masuk"],r["keluar"],r["retur_bagus"],r["retur_reject"],r["saldo_akhir"]]
        ws.append(vals)
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(row=ri, column=ci); cell.fill = f; cell.border = thin
            if ci >= 4: cell.alignment = center
            if ci == 9:
                cell.font = Font(bold=True, color="10B981" if r["saldo_akhir"] >= 20 else "EF4444")

    # Totals
    tr = 5 + len(data)
    tot = {k: sum(r[k] for r in data) for k in ["stok_awal","masuk","keluar","retur_bagus","retur_reject","saldo_akhir"]}
    ws.append(["TOTAL","","",tot["stok_awal"],tot["masuk"],tot["keluar"],tot["retur_bagus"],tot["retur_reject"],tot["saldo_akhir"]])
    for ci in range(1, 10):
        cell = ws.cell(row=tr, column=ci)
        cell.fill = gold; cell.font = Font(bold=True); cell.alignment = center; cell.border = thin

    for i, w in enumerate([24,14,12,10,8,8,12,12,12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 30; ws.row_dimensions[4].height = 22

    buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf.getvalue()

# ──────────────────────────────────────────────────────────────────────
# Telegram Bot
# ──────────────────────────────────────────────────────────────────────
SELECT_PRODUCT, INPUT_QTY, INPUT_KET = range(3)
PROD_NAMA, PROD_JENIS, PROD_VARIAN, PROD_STOK = range(10, 14)

TX_LABELS = {
    "masuk":       "📥 Masuk",
    "keluar":      "📤 Keluar",
    "retur_bagus": "🔄 Retur Bagus",
    "retur_reject":"⚠️ Retur Reject",
}

def main_menu(app_url: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📱 Buka Mini App Gudang", web_app=WebAppInfo(url=f"{app_url}/app"))],
        [InlineKeyboardButton("📦 Stok Terkini", callback_data="stok"),
         InlineKeyboardButton("📊 Laporan Bulan Ini", callback_data="laporan")],
        [InlineKeyboardButton("📥 Input Masuk", callback_data="tx_masuk"),
         InlineKeyboardButton("📤 Input Keluar", callback_data="tx_keluar")],
        [InlineKeyboardButton("🔄 Retur Bagus", callback_data="tx_retur_bagus"),
         InlineKeyboardButton("⚠️ Retur Reject", callback_data="tx_retur_reject")],
        [InlineKeyboardButton("➕ Tambah Produk", callback_data="tambah_produk"),
         InlineKeyboardButton("📥 Download Excel", callback_data="excel")],
    ])

def prod_keyboard(extra=None):
    prods = db_products()
    rows = [[InlineKeyboardButton(f"{p['nama']} · {p['varian']}", callback_data=f"pid_{p['id']}")] for p in prods]
    rows.append([InlineKeyboardButton("❌ Batal", callback_data="batal")])
    return InlineKeyboardMarkup(rows)

# ── Commands ──────────────────────────────────────────────────────────
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    url = ctx.bot_data.get("app_url", "")
    await update.message.reply_text(
        "🏭 *GudangKu Bot*\n\nSistem laporan stok gudang langsung dari Telegram.\nPilih menu:", 
        parse_mode="Markdown", reply_markup=main_menu(url)
    )

async def cmd_stok(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await _send_stok(update.message.reply_text)

async def _send_stok(reply_fn):
    prods = db_products()
    if not prods:
        await reply_fn("Belum ada produk. Tambah dulu ya!"); return
    txt = "📦 *Stok Terkini*\n\n"
    for p in prods:
        s = db_stock(p["id"])
        alert = " ⚠️ _Rendah!_" if s < 20 else ""
        txt += f"▸ *{p['nama']}* `{p['varian']}`\n  Saldo: `{s}`{alert}\n\n"
    await reply_fn(txt, parse_mode="Markdown")

# ── Callbacks ─────────────────────────────────────────────────────────
async def cb_stok(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    await _send_stok(q.message.reply_text)

async def cb_laporan(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    today = date.today()
    start = f"{today.year}-{today.month:02d}-01"; end = today.isoformat()
    data = db_report(start, end)
    txt = f"📊 *Laporan {today.strftime('%B %Y')}*\n\n"
    for r in data:
        txt += (f"*{r['nama']}* _({r['varian']})_\n"
                f"  Awal:`{r['stok_awal']}` Masuk:`{r['masuk']}` Keluar:`{r['keluar']}`\n"
                f"  Retur✓:`{r['retur_bagus']}` Retur✗:`{r['retur_reject']}`\n"
                f"  *➡ Saldo: `{r['saldo_akhir']}`*\n\n")
    await q.message.reply_text(txt, parse_mode="Markdown")

async def cb_excel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer("Membuat Excel...")
    today = date.today()
    start = f"{today.year}-{today.month:02d}-01"; end = today.isoformat()
    xlsx = make_excel(start, end)
    await q.message.reply_document(
        document=io.BytesIO(xlsx),
        filename=f"Laporan_Gudang_{today.strftime('%Y-%m')}.xlsx",
        caption=f"📊 Laporan gudang {today.strftime('%B %Y')} ✅"
    )

# ── Transaction conversation ──────────────────────────────────────────
async def cb_tx_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    tx_type = q.data.replace("tx_", "")
    ctx.user_data["tx"] = {"type": tx_type}
    prods = db_products()
    if not prods:
        await q.message.reply_text("Belum ada produk! Tambah dulu."); return ConversationHandler.END
    await q.message.reply_text(
        f"{TX_LABELS[tx_type]}\n\nPilih produk:",
        reply_markup=prod_keyboard()
    )
    return SELECT_PRODUCT

async def select_product(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    pid = int(q.data.replace("pid_", ""))
    p = db_product(pid); s = db_stock(pid)
    ctx.user_data["tx"].update({"product_id": pid, "product_name": p["nama"]})
    await q.message.reply_text(
        f"Produk: *{p['nama']}* ({p['varian']})\nStok saat ini: `{s}`\n\nMasukkan jumlah:",
        parse_mode="Markdown"
    )
    return INPUT_QTY

async def input_qty(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        qty = int(update.message.text.strip())
        if qty <= 0: raise ValueError
    except ValueError:
        await update.message.reply_text("❌ Masukkan angka positif!"); return INPUT_QTY
    ctx.user_data["tx"]["qty"] = qty
    await update.message.reply_text("Keterangan? (atau ketik `-` untuk skip)")
    return INPUT_KET

async def input_ket(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ket = update.message.text.strip()
    if ket == "-": ket = ""
    tx = ctx.user_data["tx"]
    type_map = {
        "masuk":       (tx["qty"],0,0,0),
        "keluar":      (0,tx["qty"],0,0),
        "retur_bagus": (0,0,tx["qty"],0),
        "retur_reject":(0,0,0,tx["qty"]),
    }
    m, k, rb, rr = type_map.get(tx["type"], (0,0,0,0))
    db_add_tx(tx["product_id"], date.today().isoformat(), m, k, rb, rr, ket)
    new_s = db_stock(tx["product_id"])
    await update.message.reply_text(
        f"✅ *Transaksi tersimpan!*\n\n"
        f"Produk: *{tx['product_name']}*\n"
        f"Jenis: {TX_LABELS[tx['type']]}\n"
        f"Jumlah: `{tx['qty']}`\n"
        f"Saldo baru: `{new_s}`",
        parse_mode="Markdown"
    )
    ctx.user_data.pop("tx", None); return ConversationHandler.END

# ── Add product conversation ──────────────────────────────────────────
async def cb_tambah_produk(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    ctx.user_data["np"] = {}
    await q.message.reply_text("➕ *Tambah Produk Baru*\n\nNama produk:", parse_mode="Markdown")
    return PROD_NAMA

async def prod_nama(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["np"]["nama"] = update.message.text.strip()
    await update.message.reply_text("Jenis/kategori? (mis: Sembako, Elektronik)")
    return PROD_JENIS

async def prod_jenis(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["np"]["jenis"] = update.message.text.strip()
    await update.message.reply_text("Varian/satuan? (mis: 5kg, 1L, pcs)")
    return PROD_VARIAN

async def prod_varian(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["np"]["varian"] = update.message.text.strip()
    await update.message.reply_text("Stok awal berapa?")
    return PROD_STOK

async def prod_stok(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        stok = int(update.message.text.strip())
    except ValueError:
        await update.message.reply_text("❌ Masukkan angka!"); return PROD_STOK
    np = ctx.user_data["np"]
    pid = db_add_product(np["nama"], np["jenis"], np["varian"], stok)
    await update.message.reply_text(
        f"✅ Produk *{np['nama']}* berhasil ditambahkan!\nID: `{pid}` | Stok awal: `{stok}`",
        parse_mode="Markdown"
    )
    ctx.user_data.pop("np", None); return ConversationHandler.END

async def cancel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if update.callback_query:
        await update.callback_query.answer()
        await update.callback_query.message.reply_text("❌ Dibatalkan.")
    else:
        await update.message.reply_text("❌ Dibatalkan.")
    ctx.user_data.clear(); return ConversationHandler.END

# ──────────────────────────────────────────────────────────────────────
# FastAPI + PTB lifespan
# ──────────────────────────────────────────────────────────────────────
ptb_app: Application | None = None

@asynccontextmanager
async def lifespan(app: FastAPI):
    global ptb_app
    init_db()

    if BOT_TOKEN:
        ptb_app = Application.builder().token(BOT_TOKEN).build()
        ptb_app.bot_data["app_url"] = WEBHOOK_URL

        tx_conv = ConversationHandler(
            entry_points=[CallbackQueryHandler(cb_tx_start, pattern="^tx_(masuk|keluar|retur_bagus|retur_reject)$")],
            states={
                SELECT_PRODUCT: [CallbackQueryHandler(select_product, pattern="^pid_\\d+$")],
                INPUT_QTY:      [MessageHandler(filters.TEXT & ~filters.COMMAND, input_qty)],
                INPUT_KET:      [MessageHandler(filters.TEXT & ~filters.COMMAND, input_ket)],
            },
            fallbacks=[CallbackQueryHandler(cancel, pattern="^batal$"), CommandHandler("batal", cancel)],
        )

        prod_conv = ConversationHandler(
            entry_points=[CallbackQueryHandler(cb_tambah_produk, pattern="^tambah_produk$")],
            states={
                PROD_NAMA:   [MessageHandler(filters.TEXT & ~filters.COMMAND, prod_nama)],
                PROD_JENIS:  [MessageHandler(filters.TEXT & ~filters.COMMAND, prod_jenis)],
                PROD_VARIAN: [MessageHandler(filters.TEXT & ~filters.COMMAND, prod_varian)],
                PROD_STOK:   [MessageHandler(filters.TEXT & ~filters.COMMAND, prod_stok)],
            },
            fallbacks=[CommandHandler("batal", cancel)],
        )

        ptb_app.add_handler(CommandHandler("start", cmd_start))
        ptb_app.add_handler(CommandHandler("stok",  cmd_stok))
        ptb_app.add_handler(tx_conv)
        ptb_app.add_handler(prod_conv)
        ptb_app.add_handler(CallbackQueryHandler(cb_stok,   pattern="^stok$"))
        ptb_app.add_handler(CallbackQueryHandler(cb_laporan,pattern="^laporan$"))
        ptb_app.add_handler(CallbackQueryHandler(cb_excel,  pattern="^excel$"))

        await ptb_app.initialize()
        await ptb_app.start()
        if WEBHOOK_URL:
            await ptb_app.bot.set_webhook(f"{WEBHOOK_URL}/webhook")
            log.info(f"Webhook aktif → {WEBHOOK_URL}/webhook")
    else:
        log.warning("BOT_TOKEN tidak ditemukan — bot tidak aktif")

    yield

    if ptb_app:
        await ptb_app.stop()
        await ptb_app.shutdown()

# ──────────────────────────────────────────────────────────────────────
# FastAPI routes
# ──────────────────────────────────────────────────────────────────────
fapi = FastAPI(lifespan=lifespan, title="GudangKu API")

@fapi.post("/webhook")
async def webhook(request: Request):
    if not ptb_app: raise HTTPException(503, "Bot not initialized")
    update = Update.de_json(await request.json(), ptb_app.bot)
    await ptb_app.process_update(update)
    return {"ok": True}

@fapi.get("/health")
def health():
    return {"status": "ok", "time": datetime.now().isoformat()}

# ── REST API (Mini App) ───────────────────────────────────────────────
class TxBody(BaseModel):
    product_id: int
    tanggal: str
    type: str
    qty: int
    keterangan: Optional[str] = ""

class ProdBody(BaseModel):
    nama: str
    jenis: Optional[str] = ""
    varian: Optional[str] = ""
    stok_awal: Optional[int] = 0

@fapi.get("/api/products")
def api_products():
    prods = db_products()
    for p in prods: p["current_stock"] = db_stock(p["id"])
    return prods

@fapi.post("/api/products")
def api_add_product(b: ProdBody):
    pid = db_add_product(b.nama, b.jenis, b.varian, b.stok_awal)
    return {"id": pid, "ok": True}

@fapi.get("/api/transactions")
def api_transactions(limit: int = 100):
    return db_transactions(limit)

@fapi.post("/api/transactions")
def api_add_transaction(b: TxBody):
    m = {"masuk":(b.qty,0,0,0),"keluar":(0,b.qty,0,0),"retur_bagus":(0,0,b.qty,0),"retur_reject":(0,0,0,b.qty)}
    ma,ke,rb,rr = m.get(b.type,(0,0,0,0))
    db_add_tx(b.product_id, b.tanggal, ma, ke, rb, rr, b.keterangan or "")
    return {"ok": True, "new_stock": db_stock(b.product_id)}

@fapi.get("/api/report")
def api_report(start: str, end: str):
    return db_report(start, end)

@fapi.get("/api/report/excel")
def api_excel(start: str, end: str):
    xlsx = make_excel(start, end)
    fname = f"Laporan_Gudang_{start}_sd_{end}.xlsx"
    return StreamingResponse(
        io.BytesIO(xlsx),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={fname}"},
    )

# ── Mini App HTML ─────────────────────────────────────────────────────
@fapi.get("/app", response_class=HTMLResponse)
def mini_app():
    html_path = Path(__file__).parent / "app.html"
    if html_path.exists():
        return HTMLResponse(html_path.read_text("utf-8"))
    return HTMLResponse("<h1>app.html not found</h1>", status_code=404)

# ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("main:fapi", host="0.0.0.0", port=port, reload=False)
