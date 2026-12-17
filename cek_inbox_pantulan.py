import imaplib
import email
from email.header import decode_header
import re
import pandas as pd

# ================= DAFTAR 10 AKUN GMAIL & SANDI =================
AKUN_LIST = [
    {"email": "pkljos33@gmail.com",        "password": "ojlh wgym viqw vsum"},
    {"email": "sija122107@gmail.com",      "password": "lxke xdub exac zdfx"},
    {"email": "khususgptaja01@gmail.com",  "password": "ywtm cjom eblh sebo"},
    {"email": "kirimemail038@gmail.com",   "password": "feki leyc fbkt egmq"},
    {"email": "kirimemail599@gmail.com",   "password": "uyku ootv sxdk xmgu"},
    {"email": "yoiii122107@gmail.com",     "password": "hcod olnu gnyo owxt"},
    {"email": "stundent462@gmail.com",     "password": "pjzm intr oobz lbtb"},
    {"email": "ealahqi@gmail.com",         "password": "mrgw rrda vbmg vkqt"},
    {"email": "fucck122107@gmail.com",     "password": "bgar bejb ysfk pysv"},
    {"email": "wheny839@gmail.com",        "password": "mpev bbzm wvkj thmq"},
]

IMAP_SERVER = "imap.gmail.com"
FILE_EXCEL = "Hasil_Verifikasi_Email_tahap_2.xlsx"

REGEX_EMAIL = r"^[\w\.-]+@[\w\.-]+\.[a-zA-Z]{2,}$"
REGEX_CARI_EMAIL = r"[\w\.+-]+@[\w-]+(?:\.[\w-]+)+"

# Kata kunci mailbox penuh (dibuat spesifik supaya tidak salah deteksi)
KATA_KUNCI_FULL = [
    "mailbox is full", "mailbox full", "quota exceeded", "over quota",
    "inbox is full", "out of storage", "storage space", "mailbox is over"
]
REGEX_KODE_FULL = r"(?<![\d.])5\.2\.2(?![\d.])"

# Kata di judul surat yang menandakan laporan "Delay" (bukan gagal permanen)
KATA_KUNCI_DELAY = ["(delay)", "delayed", "warning: could not send", "past 4 hours", "tertunda"]
total_delay_diabaikan = 0

print(f"Membaca file data: {FILE_EXCEL}...")
df = pd.read_excel(FILE_EXCEL)

kolom_email = [col for col in df.columns if "email" in str(col).lower()]
nama_kolom = kolom_email[0]

# Normalisasi data email
df[nama_kolom] = df[nama_kolom].astype(str)
daftar_email_excel = [str(e).strip().lower() for e in df[nama_kolom]]

# ================= RESET STATUS DASAR (sebelum cek pantulan) =================
# Format email valid   -> dianggap terkirim, nanti diubah jika ada pantulan
# Format email tidak valid -> tidak valid / email doenst exist
peta_email = {}   # email -> daftar index baris (hanya yang formatnya valid)
for idx, email_asli in enumerate(daftar_email_excel):
    if email_asli and re.match(REGEX_EMAIL, email_asli):
        df.at[idx, "status"] = "bisa dikirim email"
        df.at[idx, "pesan error"] = "tidak ada"
        peta_email.setdefault(email_asli, []).append(idx)
    else:
        df.at[idx, "status"] = "tidak valid"
        df.at[idx, "pesan error"] = "email doenst exist"

hasil_pantulan = {}   # email -> "full" / "tidak ada"  (mailbox full menang)

print("="*60)
print("MEMULAI PEMERIKSAAN INBOX PANTULAN DARI 10 AKUN GMAIL")
print("="*60)

for akun in AKUN_LIST:
    user_email = akun["email"]
    user_pwd = akun["password"].replace(" ", "")

    print(f"\n[+] Memeriksa Inbox akun: {user_email}...")
    try:
        mail = imaplib.IMAP4_SSL(IMAP_SERVER)
        mail.login(user_email, user_pwd)
        mail.select("INBOX")

        # Cari email dari Mail Delivery Subsystem / Mailer-Daemon
        status, messages = mail.search(None, '(OR FROM "mailer-daemon" SUBJECT "Delivery Status")')
        mail_ids = messages[0].split()

        print(f"    Ditemukan {len(mail_ids)} laporan pantulan/gagal di Inbox.")

        for m_id in mail_ids:
            res, msg_data = mail.fetch(m_id, "(RFC822)")
            for response_part in msg_data:
                if isinstance(response_part, tuple):
                    msg_bounce = email.message_from_bytes(response_part[1])

                    # Abaikan surat "Delay" (belum terkirim tapi masih dicoba ulang)
                    try:
                        subjek = "".join(
                            (t.decode(enc or "utf-8", errors="ignore") if isinstance(t, bytes) else t)
                            for t, enc in decode_header(msg_bounce.get("Subject", ""))
                        )
                    except Exception:
                        subjek = str(msg_bounce.get("Subject", ""))
                    subjek_lower = subjek.lower()
                    if any(k in subjek_lower for k in KATA_KUNCI_DELAY):
                        total_delay_diabaikan += 1
                        continue

                    body_content = ""

                    if msg_bounce.is_multipart():
                        for part in msg_bounce.walk():
                            try:
                                body_content += part.get_payload(decode=True).decode(errors="ignore") + " "
                            except Exception:
                                pass
                    else:
                        try:
                            body_content = msg_bounce.get_payload(decode=True).decode(errors="ignore")
                        except Exception:
                            body_content = str(msg_bounce.get_payload())

                    body_lower = body_content.lower()

                    # Ambil semua alamat email utuh di laporan, cocokkan dengan data excel
                    ditemukan = set(re.findall(REGEX_CARI_EMAIL, body_lower))
                    for email_asli in ditemukan:
                        if email_asli not in peta_email:
                            continue

                        # Deteksi mailbox penuh
                        penuh = any(kw in body_lower for kw in KATA_KUNCI_FULL) or \
                                re.search(REGEX_KODE_FULL, body_lower) is not None

                        if penuh:
                            if hasil_pantulan.get(email_asli) != "full":
                                print(f"    -> [MAILBOX FULL] : {email_asli}")
                            hasil_pantulan[email_asli] = "full"
                        else:
                            if email_asli not in hasil_pantulan:
                                print(f"    -> [DOESN'T EXIST]: {email_asli}")
                                hasil_pantulan[email_asli] = "tidak ada"

        mail.logout()
    except Exception as e:
        print(f"    [!] Gagal memeriksa akun {user_email}: {e}")

# ================= TERAPKAN HASIL KE DATA =================
total_full = 0
total_not_exist = 0
for email_asli, jenis in hasil_pantulan.items():
    for idx in peta_email[email_asli]:
        df.at[idx, "status"] = "tidak valid"
        if jenis == "full":
            df.at[idx, "pesan error"] = "mailbox is full"
            total_full += 1
        else:
            df.at[idx, "pesan error"] = "email doenst exist"
            total_not_exist += 1

total_format_salah = sum(1 for e in daftar_email_excel if not (e and re.match(REGEX_EMAIL, e)))
total_ok = (df["status"] == "bisa dikirim email").sum()

# ================= SIMPAN HASIL FINAL =================
df.to_excel(FILE_EXCEL, index=False)

print("\n" + "="*60)
print("HASIL PEMERIKSAAN FINAL:")
print(f"- Total status 'tidak valid' (mailbox is full)   : {total_full}")
print(f"- Total status 'tidak valid' (pantulan, doenst exist): {total_not_exist}")
print(f"- Total status 'tidak valid' (format salah)      : {total_format_salah}")
print(f"- Total status 'bisa dikirim email' (tidak ada)  : {total_ok}")
print(f"- Jumlah semua data                              : {len(df)}")
print(f"- Surat 'Delay' yang diabaikan                   : {total_delay_diabaikan}")
print(f"\nData berhasil diperbarui sempurna di: {FILE_EXCEL}")
print("="*60)