import smtplib
import time
import re
import os
import pandas as pd
from email.mime.text import MIMEText

# ================= 1. PENGATURAN 10 AKUN EMAIL =================
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465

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

# Batas aman kirim per akun per hari (limit Gmail sekitar 500)
BATAS_PER_AKUN = 450

SUBJEK = "Pemberitahuan / Uji Coba Pengiriman"
PESAN = """Halo,

Ini adalah pesan notifikasi otomatis untuk verifikasi alamat email.
Mohon abaikan email ini jika Anda menerimanya.

Terima kasih."""

REGEX_EMAIL = r"^[\w\.-]+@[\w\.-]+\.[a-zA-Z]{2,}$"

# ================= 2. BACA FILE DATA TAHAP 2 =================
FILE_INPUT = "Verifikasi Email tahap 2.xlsx"
FILE_HASIL = "Hasil_Verifikasi_Email_tahap_2.xlsx"

# Jika file hasil sudah ada (script pernah dijalankan), lanjutkan dari situ
nama_file_excel = FILE_HASIL if os.path.exists(FILE_HASIL) else FILE_INPUT
print(f"Membaca file data: {nama_file_excel}...")
df = pd.read_excel(nama_file_excel)

kolom_email = [col for col in df.columns if "email" in str(col).lower()]
nama_kolom = kolom_email[0]

df[nama_kolom] = df[nama_kolom].astype(str)
df["status"] = df["status"].astype(str).replace("nan", "")
df["pesan error"] = df["pesan error"].astype(str).replace("nan", "")

# ================= 3. FUNGSI KONEKSI KE GMAIL =================
server = None
akun_aktif = -1          # index akun yang sedang dipakai
terkirim_akun = 0        # jumlah terkirim oleh akun yang sedang dipakai


def pindah_akun():
    """Pindah ke akun berikutnya yang bisa login. Return True jika berhasil."""
    global server, akun_aktif, terkirim_akun
    try:
        if server:
            server.quit()
    except Exception:
        pass
    server = None

    while akun_aktif + 1 < len(AKUN_LIST):
        akun_aktif += 1
        akun = AKUN_LIST[akun_aktif]
        try:
            print(f"\nMenghubungkan ke Gmail ({akun['email']}) [akun {akun_aktif+1}/{len(AKUN_LIST)}]...")
            server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
            server.login(akun["email"], akun["password"].replace(" ", ""))
            terkirim_akun = 0
            print("Berhasil login!\n")
            return True
        except Exception as e:
            print(f"[ERROR] Gagal login ke {akun['email']}: {e}")
            server = None
    return False


def sambung_ulang_akun_sama():
    """Login ulang ke akun yang sama (jika koneksi terputus)."""
    global server
    akun = AKUN_LIST[akun_aktif]
    try:
        if server:
            server.quit()
    except Exception:
        pass
    server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
    server.login(akun["email"], akun["password"].replace(" ", ""))


if not pindah_akun():
    print("\n[ERROR] Tidak ada akun yang bisa login.")
    exit()

# ================= 4. MULAI PENGIRIMAN =================
total = len(df)
print(f"Memproses {total} data...\n" + "-"*50)

semua_akun_habis = False

for index, row in df.iterrows():
    # LEWATI DATA YANG SUDAH DIPROSES SEBELUMNYA
    if str(df.at[index, "status"]).strip() != "":
        continue

    email_tujuan = str(row[nama_kolom]).strip()

    # Cek jika format tidak valid (seperti typo, alamat jalan, dll)
    if not email_tujuan or email_tujuan.lower() == "nan" or not re.match(REGEX_EMAIL, email_tujuan):
        df.at[index, "status"] = "tidak valid"
        df.at[index, "pesan error"] = "email doenst exist"
        print(f"[{index+1}/{total}] {email_tujuan:<35} | FORMAT TIDAK VALID -> tidak valid")
        continue

    # Pindah akun jika batas aman per akun sudah tercapai
    if terkirim_akun >= BATAS_PER_AKUN:
        print(f"\n[INFO] Akun {AKUN_LIST[akun_aktif]['email']} sudah mengirim {terkirim_akun} email, pindah akun.")
        if not pindah_akun():
            semua_akun_habis = True
            print(f"\n[INFO] Semua akun sudah habis kuota di nomor {index+1}!")
            break

    # Kirim email (dengan coba ulang jika akun ganti / koneksi putus)
    selesai = False
    percobaan = 0
    while not selesai and percobaan < 3:
        percobaan += 1
        try:
            msg = MIMEText(PESAN, "plain", "utf-8")
            msg["Subject"] = SUBJEK
            msg["From"] = AKUN_LIST[akun_aktif]["email"]
            msg["To"] = email_tujuan

            server.sendmail(AKUN_LIST[akun_aktif]["email"], email_tujuan, msg.as_string())
            df.at[index, "status"] = "bisa dikirim email"
            df.at[index, "pesan error"] = "tidak ada"
            terkirim_akun += 1
            print(f"[{index+1}/{total}] {email_tujuan:<35} | BERHASIL DIKIRIM (akun {akun_aktif+1}: {terkirim_akun})")
            selesai = True

            time.sleep(1) # jeda 1 detik

            # Auto-save berkala
            if (index + 1) % 10 == 0:
                df.to_excel(FILE_HASIL, index=False)

        except smtplib.SMTPServerDisconnected:
            # Koneksi putus -> login ulang akun yang sama, lalu coba lagi
            print(f"[INFO] Koneksi terputus, menyambung ulang akun {AKUN_LIST[akun_aktif]['email']}...")
            try:
                sambung_ulang_akun_sama()
            except Exception as e_re:
                print(f"[INFO] Gagal menyambung ulang: {e_re}")
                if not pindah_akun():
                    semua_akun_habis = True
                    break

        except Exception as err:
            error_msg = str(err)
            if "sending limit exceeded" in error_msg.lower() or "5.4.5" in error_msg:
                print(f"\n[INFO] Kuota harian akun {AKUN_LIST[akun_aktif]['email']} habis di nomor {index+1}!")
                if not pindah_akun():
                    semua_akun_habis = True
                    break
                # setelah pindah akun, ulangi pengiriman email yang sama
            else:
                df.at[index, "status"] = "tidak valid"
                df.at[index, "pesan error"] = "email doenst exist"
                print(f"[{index+1}/{total}] {email_tujuan:<35} | GAGAL: {err}")
                selesai = True

    if semua_akun_habis:
        print("\n[INFO] Semua akun habis / tidak bisa dipakai. Hentikan pengiriman.")
        break

try:
    server.quit()
except:
    pass

# Simpan hasil akhir
df.to_excel(FILE_HASIL, index=False)
print("\n" + "="*50)
sisa = (df["status"].astype(str).str.strip() == "").sum()
if sisa > 0:
    print(f"BERHENTI: masih ada {sisa} data belum diproses. Jalankan ulang script ini (besok / setelah menambah akun), otomatis lanjut dari sisa.")
else:
    print(f"SELESAI LENGKAP! {total} DATA SUDAH BERHASIL DIPROSES SEMUA!")
print(f"File hasil tersimpan di: {FILE_HASIL}")