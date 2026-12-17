from __future__ import annotations

import os
import re
import sqlite3
import urllib.parse
import webbrowser
from datetime import datetime
from pathlib import Path
from threading import Timer

from flask import Flask, request, redirect, url_for, flash, render_template_string, send_file
from openpyxl import load_workbook, Workbook

BASE = Path(__file__).resolve().parent
DB = BASE / "nurul_fikri.db"
app = Flask(__name__)
app.secret_key = os.environ.get("NF_SECRET", "nurul-fikri-local-app-change-this")
app.config["MAX_CONTENT_LENGTH"] = 12 * 1024 * 1024

HTML = r"""
<!doctype html>
<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Bimbingan dan Konsultasi Belajar Nurul Fikri</title>
<style>
:root{--navy:#15395f;--navy2:#204d7a;--blue:#2b5fa5;--bg:#f1f4f9;--ink:#263b54;--muted:#7d8999;--line:#e5eaf1;--green:#168653;--orange:#d27a28}
*{box-sizing:border-box}body{margin:0;background:var(--bg);font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",Arial,sans-serif;color:var(--ink)}
.layout{min-height:100vh;display:grid;grid-template-columns:258px minmax(0,1fr)}
.side{background:linear-gradient(180deg,#123456,#173f69);color:#fff;padding:18px 13px;min-height:100vh}
.brand{display:flex;align-items:center;gap:11px;padding:8px 8px 22px;border-bottom:1px solid #ffffff2b;margin-bottom:18px}
.mark{background:#fff;color:#1760a5;font-weight:900;border-radius:13px;width:55px;height:55px;display:grid;place-items:center;font-size:19px;flex-shrink:0}
.brand small{display:block;color:#c4d6e9;font-size:9px;letter-spacing:.6px;line-height:1.4}
.brand strong{display:block;font-size:21px;letter-spacing:1.1px;margin-top:4px}
.group{font-size:10px;letter-spacing:1.5px;color:#9eb8d4;font-weight:800;padding:14px 11px 7px}
.nav{display:block;text-decoration:none;width:100%;text-align:left;background:transparent;border:0;color:#e7eff8;padding:12px 12px;border-radius:9px;margin:2px 0;cursor:pointer;font-size:13px;font-weight:600}
.nav:hover,.nav.active{background:#ffffff20;color:#fff;box-shadow:inset 3px 0 #e6a04b}
.side-note{background:#ffffff12;border:1px solid #ffffff14;color:#d7e4f2;padding:12px;border-radius:10px;font-size:11px;line-height:1.55;margin-top:18px}
.main{min-width:0}.top{height:60px;background:#fff;border-bottom:1px solid var(--line);padding:0 25px;display:flex;align-items:center;justify-content:space-between;font-size:12px;color:var(--muted)}
.content{padding:24px 26px;max-width:1600px;margin:auto}
.hero{background:linear-gradient(115deg,#244f9b,#718bc5);border-radius:16px;padding:26px 28px;color:white;display:flex;align-items:center;justify-content:space-between;gap:15px;box-shadow:0 8px 22px #244f9b25;margin-bottom:20px}
.hero h1{margin:5px 0;font-size:26px}.hero p{margin:0;color:#e6edfa;font-size:13px}.hero .arabic{font-family:serif;font-size:16px}
.head{display:flex;justify-content:space-between;gap:15px;align-items:center;flex-wrap:wrap;margin-bottom:18px}.eyebrow{font-size:10px;color:var(--blue);font-weight:800;letter-spacing:1.3px}.head h1{margin:5px 0;color:var(--navy);font-size:26px}.muted{color:var(--muted);font-size:12px}
.cards{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin-bottom:18px}.card,.panel{background:#fff;border:1px solid var(--line);border-radius:13px;padding:18px;box-shadow:0 4px 15px #1b3d6208}
.card small{color:var(--muted);font-size:12px}.num{font-size:30px;font-weight:800;color:#214c7b;margin-top:7px}
.panel{margin-bottom:16px}.panel h3{font-size:16px;color:#263e5a;margin:0 0 14px}
.btn{border:0;border-radius:8px;padding:11px 15px;background:var(--blue);color:#fff;font-weight:700;font-size:12px;cursor:pointer;text-decoration:none;display:inline-block}
.btn.green{background:var(--green)}.btn.gray{background:#eaf1fa;color:#285487}.btn.orange{background:var(--orange)}
.btn:disabled{opacity:.45;cursor:not-allowed}input,select,textarea{width:100%;padding:11px;border:1px solid #dbe3ed;border-radius:8px;background:#fff;font:inherit;font-size:12px;color:var(--ink)}
label{font-size:11px;font-weight:700;color:#52657c;display:block;margin-bottom:6px}
.formgrid{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}.actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}
.tablewrap{overflow:auto}table{width:100%;border-collapse:collapse;font-size:12px}th{background:#f4f7fb;color:#6e7c90;text-align:left;font-size:10px;padding:12px;white-space:nowrap}td{padding:12px;border-bottom:1px solid #edf1f5;vertical-align:middle}
.pill{border-radius:20px;padding:4px 8px;font-size:10px;font-weight:700;background:#edf2f8;color:#49627d}.pill.done{background:#e6f6ed;color:#167747}.pill.wait{background:#fff3dc;color:#986313}
.progress{height:9px;border-radius:10px;background:#e8edf4;overflow:hidden}.progress span{display:block;height:100%;background:var(--green)}
.notice{padding:12px;border-radius:9px;background:#f0f5fc;color:#52677f;font-size:11px;line-height:1.55;margin-top:12px}
.queuegrid{display:grid;grid-template-columns:1.2fr .8fr;gap:16px}.qitem{display:flex;align-items:center;gap:10px;padding:12px 0;border-bottom:1px solid #edf1f5}.qitem:last-child{border:0}.qitem .who{flex:1}.qitem b{font-size:12px}.qitem small{display:block;color:var(--muted);font-size:10px;margin-top:4px}
.flash{background:#e9f7ef;color:#176b43;padding:11px;border-radius:8px;margin-bottom:12px;font-size:12px}.inline{display:flex;gap:8px;align-items:center}
@media(max-width:950px){.layout{grid-template-columns:1fr}.side{padding:12px;min-height:auto}.side nav{display:flex;overflow:auto;gap:4px}.group{display:none}.nav{white-space:nowrap;width:auto}.cards{grid-template-columns:repeat(2,1fr)}.queuegrid{grid-template-columns:1fr}.content{padding:15px}.hero{padding:20px}}
@media(max-width:560px){.cards{grid-template-columns:1fr 1fr}.formgrid{grid-template-columns:1fr}.hero h1{font-size:21px}}
</style></head><body><div class="layout">
<aside class="side"><div class="brand"><div class="mark">NF</div><div><small>BIMBINGAN DAN KONSULTASI BELAJAR</small><strong>NURUL FIKRI</strong></div></div>
<div class="group">MENU UTAMA</div><nav>
<a class="nav {{'active' if page=='dashboard' else ''}}" href="/">▦ &nbsp; Dashboard</a>
<a class="nav {{'active' if page=='students' else ''}}" href="/students">♙ &nbsp; Data Siswa</a>
</nav><div class="group">PENGINGAT TES</div><nav>
<a class="nav {{'active' if page=='newqueue' else ''}}" href="/queue/new">◷ &nbsp; Reminder / Buat Pengiriman</a>
</nav><div class="group">KIRIM HASIL</div><nav>
<a class="nav {{'active' if page=='queues' else ''}}" href="/queues">▤ &nbsp; Hasil Tes & Riwayat</a>
</nav><div class="group">PENGATURAN</div><nav>
<a class="nav {{'active' if page=='identity' else ''}}" href="/identity">⚙ &nbsp; Nama Pengguna & Cabang</a>
<a class="nav" href="/template">⇩ &nbsp; Unduh Template Excel</a></nav>
<div class="side-note">WhatsApp WA.me gratis. Pesan dibuka satu per satu; admin memeriksa lalu menekan Kirim di WhatsApp.</div>
</aside>
<main><div class="top"><span>Workspace / {{ title }}</span><strong>{{ identity }}</strong></div><div class="content">
{% with messages=get_flashed_messages() %}{% for m in messages %}<div class="flash">{{m}}</div>{% endfor %}{% endwith %}
{{ body|safe }}
</div></main></div></body></html>
"""

def db():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    return con

def init_db():
    with db() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS students(
            id INTEGER PRIMARY KEY AUTOINCREMENT, nf TEXT, name TEXT NOT NULL,
            student_phone TEXT, parent_phone TEXT, class_name TEXT, school TEXT,
            branch TEXT, active TEXT DEFAULT 'Aktif')""")
        c.execute("""CREATE TABLE IF NOT EXISTS settings(
            key TEXT PRIMARY KEY, value TEXT)""")
        c.execute("""CREATE TABLE IF NOT EXISTS queues(
            id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT, message TEXT,
            created_at TEXT, kind TEXT)""")
        c.execute("""CREATE TABLE IF NOT EXISTS queue_items(
            id INTEGER PRIMARY KEY AUTOINCREMENT, queue_id INTEGER,
            student_id INTEGER, recipient_type TEXT, phone TEXT,
            status TEXT DEFAULT 'Belum dikirim', opened_at TEXT, sent_at TEXT,
            FOREIGN KEY(queue_id) REFERENCES queues(id))""")

def setting(key, default=""):
    with db() as c:
        r = c.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return r["value"] if r else default

def shell(page, title, body):
    identity = " · ".join(x for x in [setting("user_name"), setting("branch")] if x)
    return render_template_string(HTML, page=page, title=title, body=body, identity=identity)

def norm_phone(value):
    digits = re.sub(r"\D", "", str(value or ""))
    if digits.startswith("0"): digits = "62" + digits[1:]
    elif digits.startswith("8"): digits = "62" + digits
    return digits if digits.startswith("62") and len(digits) >= 10 else ""

def make_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Data Siswa"
    ws.append(["No NF","Nama Siswa","No HP Siswa","HP Pembayaran","Kelas","Asal Sekolah","Cabang","Aktif"])
    for _ in range(25): ws.append(["","","","","","","","Aktif"])
    for col, width in zip("ABCDEFGH",[16,28,22,22,18,28,22,14]):
        ws.column_dimensions[col].width = width
    for cell in ws[1]:
        cell.font = cell.font.copy(bold=True, color="FFFFFF")
        cell.fill = cell.fill.copy(fill_type="solid", fgColor="173F70")
    for col in ("A","C","D"):
        for row in range(2,27): ws[f"{col}{row}"].number_format="@"
    ws.freeze_panes="A2"
    out=BytesIO(); wb.save(out); out.seek(0); return out

@app.get("/")
def dashboard():
    with db() as c:
        n=c.execute("SELECT COUNT(*) n FROM students").fetchone()["n"]
        active=c.execute("SELECT COUNT(*) n FROM students WHERE active!='Tidak Aktif'").fetchone()["n"]
        q=c.execute("SELECT COUNT(*) n FROM queues").fetchone()["n"]
        sent=c.execute("SELECT COUNT(*) n FROM queue_items WHERE status='Sudah dikirim'").fetchone()["n"]
    body=f"""
    <div class="hero"><div><div class="arabic">بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ</div><h1>Dashboard Pengiriman</h1><p>Pusat pengelolaan data siswa, reminder tes, dan pengiriman hasil melalui WhatsApp.</p></div><a class="btn gray" href="/queue/new">＋ Buat Pengiriman</a></div>
    <div class="cards">
      <div class="card"><small>Total siswa</small><div class="num">{n}</div><small>Data dari database Excel</small></div>
      <div class="card"><small>Siswa aktif</small><div class="num">{active}</div><small>Status aktif pada database</small></div>
      <div class="card"><small>Antrean dibuat</small><div class="num">{q}</div><small>Aktivitas pengiriman</small></div>
      <div class="card"><small>Chat ditandai terkirim</small><div class="num">{sent}</div><small>Konfirmasi manual admin</small></div>
    </div>
    <div class="queuegrid">
      <div class="panel"><h3>Mulai dari sini</h3><div class="actions">
        <a class="btn" href="/students">♙ Kelola Data Siswa</a>
        <a class="btn gray" href="/queue/new">◷ Buat Reminder</a>
        <a class="btn gray" href="/queue/new">▤ Kirim Hasil Tes</a>
        <a class="btn gray" href="/queue/new">▣ Kirim Rapor SNBT</a>
      </div><div class="notice">Urutan penggunaan: impor Excel → pilih siswa → siapkan pesan → buka WA.me → periksa nomor dan isi pesan → tekan Kirim di WhatsApp → tandai sudah dikirim di aplikasi.</div></div>
      <div class="panel"><h3>Impor database siswa</h3><form method="post" action="/students" enctype="multipart/form-data"><label>File Excel data siswa (.xlsx)</label><input type="file" name="excel" accept=".xlsx,.xlsm" required><div class="muted" style="margin-top:10px">Kolom yang dikenali: No NF, Nama Siswa, No HP, HP Pembayaran, Kelas, Asal Sekolah, Cabang, Aktif.</div><div class="actions"><button class="btn">Pilih & Impor Excel</button><a class="btn gray" href="/template">Unduh Template</a></div></form></div>
    </div>
    <div class="panel"><div class="head"><div><h3>Aktivitas terbaru</h3><div class="muted">Riwayat antrean pengiriman Anda.</div></div><a class="btn gray" href="/queues">Lihat semua</a></div><div class="muted">Total antrean dibuat: {q}. Pesan yang ditandai terkirim: {sent}. Buka Riwayat & Antrean untuk melanjutkan pengiriman.</div></div>
    """
    return shell("dashboard","Dashboard Pengiriman",body)

@app.route("/students", methods=["GET","POST"])
def students():
    if request.method=="POST":
        f=request.files.get("excel")
        if not f: flash("Pilih file Excel terlebih dahulu."); return redirect(url_for("students"))
        try:
            wb=load_workbook(f, data_only=True)
            headers_alias={
                "nf":["no nf","nomor nf","nf"],"name":["nama siswa","nama","nama lengkap"],
                "student":["no hp siswa","no hp","hp siswa","nomor hp","no handphone"],
                "parent":["hp pembayaran","no hp pembayaran","hp orang tua","no hp orang tua"],
                "class":["kelas","nama kelas","rombel"],"school":["asal sekolah","sekolah"],
                "branch":["cabang"],"active":["aktif","status aktif","status"]
            }
            rows=[]
            for ws in wb.worksheets:
                matrix=list(ws.iter_rows(values_only=True))
                header_i=None; hmap={}
                for ri,row in enumerate(matrix[:15]):
                    vals=[str(x or "").strip().lower() for x in row]
                    found={}
                    for key, aliases in headers_alias.items():
                        for alias in aliases:
                            if alias in vals:
                                found[key]=vals.index(alias); break
                    if "name" in found and "student" in found:
                        header_i=ri; hmap=found; break
                if header_i is None: continue
                for row in matrix[header_i+1:]:
                    def val(k):
                        idx=hmap.get(k)
                        return str(row[idx]).strip() if idx is not None and idx<len(row) and row[idx] is not None else ""
                    name=val("name")
                    if not name: continue
                    rows.append((val("nf"),name,val("student"),val("parent"),val("class"),val("school"),val("branch"),val("active") or "Aktif"))
            if not rows: raise ValueError("Kolom Nama Siswa dan No HP tidak ditemukan.")
            with db() as c:
                c.executemany("""INSERT INTO students(nf,name,student_phone,parent_phone,class_name,school,branch,active)
                    VALUES(?,?,?,?,?,?,?,?)""", rows)
            flash(f"Berhasil mengimpor {len(rows)} siswa. Data lama tidak dihapus.")
        except Exception as e: flash(f"Gagal membaca Excel: {e}")
        return redirect(url_for("students"))
    with db() as c:
        data=c.execute("SELECT * FROM students ORDER BY branch,name").fetchall()
    trs="".join(f"<tr><td>{r['nf'] or '-'}</td><td><b>{r['name']}</b></td><td>{r['student_phone'] or '-'}</td><td>{r['parent_phone'] or '-'}</td><td>{r['class_name'] or '-'}</td><td>{r['branch'] or '-'}</td></tr>" for r in data)
    body=f"""<div class="head"><div><div class="eyebrow">DATABASE</div><h1>Data Siswa</h1><div class="muted">{len(data)} data siswa tersimpan di komputer ini.</div></div></div>
    <div class="panel"><h3>Impor Database Excel</h3><form method="post" enctype="multipart/form-data"><div class="inline"><input type="file" name="excel" accept=".xlsx,.xlsm" required><button class="btn">Impor Excel</button></div></form><div class="notice">Mendukung header seperti No NF, Nama Siswa, No HP, HP Pembayaran, Kelas, Asal Sekolah, dan Cabang. Header dapat berada pada beberapa baris awal. Impor menambahkan data, bukan mengganti data lama.</div></div>
    <div class="panel"><h3>Daftar Siswa</h3><div class="tablewrap"><table><thead><tr><th>No NF</th><th>Nama</th><th>HP Siswa</th><th>HP Orang Tua</th><th>Kelas</th><th>Cabang</th></tr></thead><tbody>{trs or '<tr><td colspan="6">Belum ada data. Silakan impor Excel.</td></tr>'}</tbody></table></div></div>"""
    return shell("students","Data Siswa",body)

@app.route("/queue/new", methods=["GET","POST"])
def new_queue():
    if request.method=="POST":
        title=request.form.get("title","Pengiriman WhatsApp").strip()
        kind=request.form.get("kind","Reminder")
        message=request.form.get("message","").strip()
        ids=request.form.getlist("student_ids")
        recipients=request.form.getlist("recipients")
        if not ids or not recipients or not message:
            flash("Pilih siswa, penerima, dan isi pesan."); return redirect(url_for("new_queue"))
        with db() as c:
            cur=c.execute("INSERT INTO queues(title,message,created_at,kind) VALUES(?,?,?,?)",
                          (title,message,datetime.now().isoformat(timespec="seconds"),kind))
            qid=cur.lastrowid
            for sid in ids:
                s=c.execute("SELECT * FROM students WHERE id=?",(sid,)).fetchone()
                if not s: continue
                for rec in recipients:
                    phone=s["student_phone"] if rec=="Siswa" else s["parent_phone"]
                    phone=norm_phone(phone)
                    if phone:
                        c.execute("INSERT INTO queue_items(queue_id,student_id,recipient_type,phone) VALUES(?,?,?,?)",
                                  (qid,sid,rec,phone))
        flash("Antrean berhasil dibuat.")
        return redirect(url_for("queue_detail",qid=qid))
    with db() as c: data=c.execute("SELECT * FROM students WHERE active!='Tidak Aktif' ORDER BY branch,name").fetchall()
    opts="".join(f'<label style="display:flex;gap:8px;align-items:center;margin:9px 0"><input style="width:auto" type="checkbox" name="student_ids" value="{s["id"]}"><span>{s["name"]} <small class="muted">· {s["class_name"] or "Tanpa kelas"} · {s["branch"] or "Tanpa cabang"}</small></span></label>' for s in data)
    body=f"""<div class="head"><div><div class="eyebrow">WHATSAPP</div><h1>Buat Antrean Pengiriman</h1><div class="muted">Pilih siswa dan penerima. Setiap chat akan diproses satu per satu.</div></div></div>
    <form method="post"><div class="panel"><div class="formgrid"><div><label>Nama pengiriman</label><input name="title" placeholder="Contoh: Reminder Tes Formatif 1" required></div><div><label>Jenis pengiriman</label><select name="kind"><option>Reminder Tes Formatif</option><option>Reminder Tes Pemantapan Materi</option><option>Hasil Tes Evaluasi</option><option>Hasil Tes Formatif</option><option>Hasil Tes Pemantapan</option><option>Rapor SNBT</option></select></div></div><div style="margin-top:14px"><label>Isi pesan (bisa diedit)</label><textarea name="message" rows="5" placeholder="Yth. {{nama_siswa}}, ..." required></textarea><div class="notice">Variabel yang dapat ditulis: {{{{nama_siswa}}}}, {{{{kelas}}}}, {{{{cabang}}}}. Nilai variabel diisi saat chat dibuka.</div></div></div>
    <div class="panel"><h3>Penerima</h3><label><input style="width:auto" type="checkbox" name="recipients" value="Siswa" checked> WhatsApp Siswa</label><label><input style="width:auto" type="checkbox" name="recipients" value="Orang Tua"> WhatsApp Orang Tua / Pembayaran</label></div>
    <div class="panel"><div class="inline" style="justify-content:space-between"><h3>Pilih Siswa ({len(data)} tersedia)</h3><button type="button" class="btn gray" onclick="document.querySelectorAll('[name=student_ids]').forEach(x=>x.checked=true)">Pilih Semua</button></div><div style="max-height:330px;overflow:auto">{opts or "Belum ada siswa. Impor Excel terlebih dahulu."}</div></div>
    <button class="btn green">Buat Antrean</button></form>"""
    return shell("newqueue","Buat Antrean",body)

@app.get("/queues")
def queues():
    with db() as c:
        qs=c.execute("""SELECT q.*,COUNT(i.id) total,SUM(CASE WHEN i.status='Sudah dikirim' THEN 1 ELSE 0 END) sent
                        FROM queues q LEFT JOIN queue_items i ON q.id=i.queue_id GROUP BY q.id ORDER BY q.id DESC""").fetchall()
    trs=""
    for q in qs:
        sent=q["sent"] or 0; total=q["total"] or 0
        trs+=f'<tr><td><a href="/queue/{q["id"]}">{q["title"]}</a></td><td>{q["kind"]}</td><td>{sent}/{total}</td><td>{q["created_at"]}</td></tr>'
    body=f"""<div class="head"><div><div class="eyebrow">PENGIRIMAN</div><h1>Riwayat & Antrean</h1></div><a class="btn" href="/queue/new">+ Buat Antrean</a></div><div class="panel tablewrap"><table><thead><tr><th>Nama antrean</th><th>Jenis</th><th>Sudah dikirim</th><th>Dibuat</th></tr></thead><tbody>{trs or '<tr><td colspan="4">Belum ada antrean.</td></tr>'}</tbody></table></div>"""
    return shell("queues","Riwayat & Antrean",body)

@app.get("/queue/<int:qid>")
def queue_detail(qid):
    with db() as c:
        q=c.execute("SELECT * FROM queues WHERE id=?",(qid,)).fetchone()
        if not q: return "Antrean tidak ditemukan",404
        items=c.execute("""SELECT i.*,s.name,s.class_name,s.branch FROM queue_items i
                           JOIN students s ON s.id=i.student_id WHERE i.queue_id=? ORDER BY i.id""",(qid,)).fetchall()
    total=len(items); sent=sum(1 for x in items if x["status"]=="Sudah dikirim")
    pct=int(sent/total*100) if total else 0
    rows=""
    for i in items:
        msg=q["message"].replace("{{nama_siswa}}",i["name"]).replace("{{kelas}}",i["class_name"] or "").replace("{{cabang}}",i["branch"] or "")
        wa="https://wa.me/"+i["phone"]+"?text="+urllib.parse.quote(msg)
        status='<span class="pill done">Sudah dikirim</span>' if i["status"]=="Sudah dikirim" else '<span class="pill wait">Belum dikirim</span>'
        action=(f'<a class="btn gray" target="_blank" rel="noopener" href="{wa}">Buka WhatsApp</a> <form style="display:inline" method="post" action="/item/{i["id"]}/sent"><button class="btn green">Tandai sudah dikirim</button></form>'
                if i["status"]!="Sudah dikirim" else f'<form style="display:inline" method="post" action="/item/{i["id"]}/undo"><button class="btn gray">Batalkan tanda</button></form>')
        rows+=f'<tr><td><b>{i["name"]}</b><br><small class="muted">{i["class_name"] or ""} · {i["branch"] or ""}</small></td><td>{i["recipient_type"]}</td><td>{i["phone"]}</td><td>{status}</td><td>{action}</td></tr>'
    body=f"""<div class="head"><div><div class="eyebrow">ANTREAN PENGIRIMAN</div><h1>{q["title"]}</h1><div class="muted">{q["kind"]} · {q["created_at"]}</div></div><a class="btn gray" href="/queues">Kembali ke Riwayat</a></div>
    <div class="panel"><div class="inline" style="justify-content:space-between"><b>Progres pengiriman</b><b>{sent} dari {total} ({pct}%)</b></div><div class="progress" style="margin-top:10px"><span style="width:{pct}%"></span></div><div class="notice">Klik Buka WhatsApp untuk membuka chat. Periksa isi pesan, lalu tekan Kirim di WhatsApp. Setelah benar-benar dikirim, kembali ke halaman ini dan klik Tandai sudah dikirim.</div></div>
    <div class="panel"><label for="searchQueueStudent">Cari nama siswa</label><input id="searchQueueStudent" type="search" placeholder="Ketik nama siswa untuk mencari..." autocomplete="off"><div class="muted" id="queueSearchCount" style="margin-top:8px">Menampilkan {total} penerima</div></div>
    <div class="panel tablewrap"><table id="queueStudentsTable"><thead><tr><th>Nama siswa</th><th>Penerima</th><th>Nomor WhatsApp</th><th>Status</th><th>Tindakan</th></tr></thead><tbody>{rows}</tbody></table><div id="queueNoMatch" class="muted" style="display:none;padding:16px">Nama siswa tidak ditemukan dalam antrean ini.</div></div>
    <script>
    (function(){{
      const input=document.getElementById('searchQueueStudent');
      const table=document.getElementById('queueStudentsTable');
      const count=document.getElementById('queueSearchCount');
      const noMatch=document.getElementById('queueNoMatch');
      if(!input||!table)return;
      const trs=Array.from(table.querySelectorAll('tbody tr'));
      input.addEventListener('input',function(){{
        const q=this.value.trim().toLocaleLowerCase('id'); let shown=0;
        trs.forEach(tr=>{{const match=tr.innerText.toLocaleLowerCase('id').includes(q);tr.style.display=match?'':'none';if(match)shown++;}});
        count.textContent='Menampilkan '+shown+' dari '+trs.length+' penerima';
        noMatch.style.display=shown===0?'block':'none';
      }});
    }})();
    </script>"""
    return shell("queues","Detail Antrean",body)

@app.post("/item/<int:item_id>/sent")
def mark_sent(item_id):
    with db() as c:
        c.execute("UPDATE queue_items SET status='Sudah dikirim',sent_at=? WHERE id=?",
                  (datetime.now().isoformat(timespec="seconds"),item_id))
    flash("Status dicatat sebagai sudah dikirim.")
    return redirect(request.referrer or url_for("queues"))

@app.post("/item/<int:item_id>/undo")
def undo_sent(item_id):
    with db() as c:
        c.execute("UPDATE queue_items SET status='Belum dikirim',sent_at=NULL WHERE id=?",(item_id,))
    flash("Tanda pengiriman dibatalkan.")
    return redirect(request.referrer or url_for("queues"))

@app.route("/identity", methods=["GET","POST"])
def identity():
    if request.method=="POST":
        with db() as c:
            c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('user_name',?)",(request.form.get("user_name","").strip(),))
            c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('branch',?)",(request.form.get("branch","").strip(),))
        flash("Identitas tersimpan.")
        return redirect(url_for("identity"))
    body=f"""<div class="head"><div class="eyebrow">PENGATURAN</div><h1>Nama Pengguna & Cabang</h1></div><div class="panel"><form method="post"><div class="formgrid"><div><label>Nama Pengguna</label><input name="user_name" value="{setting('user_name')}" placeholder="Nama Anda"></div><div><label>Nama Cabang</label><input name="branch" value="{setting('branch')}" placeholder="Nama cabang"></div></div><div class="actions"><button class="btn">Simpan Identitas</button></div></form><div class="notice">Tanpa login. Identitas hanya label tampilan. Database tersimpan lokal pada komputer ini.</div></div>"""
    return shell("identity","Identitas",body)

@app.get("/template")
def template_download():
    return send_file(make_template(),as_attachment=True,download_name="Template_Data_Siswa_Nurul_Fikri.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    init_db()
    host="127.0.0.1"; port=int(os.environ.get("PORT","5000"))
    url=f"http://{host}:{port}"
    print("\\nBIMBINGAN DAN KONSULTASI BELAJAR NURUL FIKRI")
    print(f"Dashboard: {url}")
    print("Database lokal: nurul_fikri.db")
    print("WA.me: buka chat satu per satu; tandai setelah pesan dikirim.")
    Timer(1,lambda:webbrowser.open(url)).start()
    app.run(host=host,port=port,debug=False)
