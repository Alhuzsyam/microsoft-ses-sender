# Tutorial: Kirim Email dari Backend Node.js dengan Nodemailer + Office 365 (SMTP)

Panduan ini menjelaskan cara setup dan memakai **Nodemailer** untuk mengirim email
transaksional (OTP, notifikasi, tagihan, pengingat) dari backend **Node.js** lewat
**SMTP Microsoft 365 / Office 365**, memakai domain sendiri.

## Daftar Isi

1. [Prasyarat](#prasyarat)
2. [Bagian 1: Aktifkan SMTP di Office 365](#bagian-1-aktifkan-smtp-di-office-365)
3. [Bagian 2: Pilih metode autentikasi](#bagian-2-pilih-metode-autentikasi)
4. [Bagian 3: Install dan konfigurasi](#bagian-3-install-dan-konfigurasi)
5. [Bagian 4: Kode dasar kirim email](#bagian-4-kode-dasar-kirim-email)
6. [Bagian 5: Contoh kirim OTP](#bagian-5-contoh-kirim-otp)
7. [Bagian 6: Contoh notifikasi dengan template HTML](#bagian-6-contoh-notifikasi-dengan-template-html)
8. [Bagian 7: Deliverability (biar tidak masuk junk)](#bagian-7-deliverability-biar-tidak-masuk-junk)
9. [Bagian 8: Troubleshooting](#bagian-8-troubleshooting)

---

## Prasyarat

- Akun **Microsoft 365 Business** (Office 365) dengan domain sendiri, mis.
  `namakamu@domainmu.com`.
- **Node.js 18+** terpasang.
- Akses ke pengaturan **DNS domain** (buat SPF/DKIM/DMARC).
- Akses **admin Microsoft 365** (buat mengaktifkan SMTP dan DKIM).

---

## Bagian 1: Aktifkan SMTP di Office 365

Secara default, tenant Microsoft 365 baru sering **menonaktifkan Authenticated SMTP**.
Aktifkan dulu:

1. Buka **Microsoft 365 Admin Center** (<https://admin.microsoft.com>).
2. Masuk ke **Users -> Active users**, pilih mailbox pengirim (mis. `info@domainmu.com`).
3. Buka tab **Mail -> Manage email apps**.
4. Centang **Authenticated SMTP** -> **Save**.

Kalau tenant memakai **Security Defaults** yang memblokir SMTP, admin mungkin perlu
menyesuaikannya. Untuk cara paling aman jangka panjang, lihat opsi OAuth2 di Bagian 2.

Detail server SMTP Office 365:

| Setting | Nilai |
|---------|-------|
| Host | `smtp.office365.com` |
| Port | `587` |
| Enkripsi | STARTTLS (`secure: false` di Nodemailer) |

---

## Bagian 2: Pilih metode autentikasi

Ada dua cara. Pilih sesuai kebutuhan.

### Opsi A: Basic Auth (username + password) - cepat, tapi akan usang

Paling gampang: pakai email + password (atau app password). **Peringatan penting:**
Microsoft sedang **menghentikan (deprecate) Basic Auth SMTP** secara bertahap. Cocok buat
mulai cepat, tapi siapkan rencana pindah ke OAuth2.

### Opsi B: OAuth2 / XOAUTH2 - aman jangka panjang (disarankan)

Pakai token OAuth2, bukan password. Butuh **App registration** di Microsoft Entra:

1. Buka <https://entra.microsoft.com> -> **App registrations -> New registration**.
2. Catat **Application (client) ID** dan **Directory (tenant) ID**.
3. Buat **Client secret** di **Certificates & secrets** (catat nilainya).
4. Di **API permissions**, tambahkan izin **`SMTP.Send`** (Microsoft Graph / Office 365
   Exchange Online), lalu grant admin consent.

Token akses diambil dari endpoint OAuth Microsoft dan dipakai Nodemailer lewat `type:
"OAuth2"`.

---

## Bagian 3: Install dan konfigurasi

Install dependency:

```bash
npm init -y
npm install nodemailer dotenv
```

Buat file `.env` (jangan pernah commit ke git):

```bash
# Umum
SMTP_HOST=smtp.office365.com
SMTP_PORT=587
MAIL_FROM_NAME=OnSolve SDA
MAIL_FROM_ADDRESS=info@domainmu.com

# Opsi A: Basic Auth
SMTP_USER=info@domainmu.com
SMTP_PASS=passwordkamu

# Opsi B: OAuth2 (kalau pakai XOAUTH2)
MS_TENANT_ID=xxxx
MS_CLIENT_ID=xxxx
MS_CLIENT_SECRET=xxxx
```

Tambahkan ke `.gitignore`:

```
.env
```

> Catatan: di produksi, config di-inject dari **GitHub Secrets** atau secrets manager saat
> deploy, bukan dari file `.env`.

---

## Bagian 4: Kode dasar kirim email

### Versi Basic Auth (Opsi A)

`mailer.js`:

```js
require("dotenv").config();
const nodemailer = require("nodemailer");

const transporter = nodemailer.createTransport({
  host: process.env.SMTP_HOST,
  port: Number(process.env.SMTP_PORT),
  secure: false, // STARTTLS di port 587
  auth: {
    user: process.env.SMTP_USER,
    pass: process.env.SMTP_PASS,
  },
});

// Kirim satu email
async function sendMail({ to, subject, html }) {
  const info = await transporter.sendMail({
    from: `"${process.env.MAIL_FROM_NAME}" <${process.env.MAIL_FROM_ADDRESS}>`,
    to,
    subject,
    html,
  });
  return info.messageId;
}

module.exports = { transporter, sendMail };
```

### Versi OAuth2 / XOAUTH2 (Opsi B)

```js
require("dotenv").config();
const nodemailer = require("nodemailer");

// Ambil access token dari Microsoft (client credentials flow)
async function getAccessToken() {
  const res = await fetch(
    `https://login.microsoftonline.com/${process.env.MS_TENANT_ID}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        client_id: process.env.MS_CLIENT_ID,
        client_secret: process.env.MS_CLIENT_SECRET,
        scope: "https://outlook.office365.com/.default",
        grant_type: "client_credentials",
      }),
    }
  );
  const data = await res.json();
  if (!data.access_token) throw new Error("Gagal ambil token: " + JSON.stringify(data));
  return data.access_token;
}

async function makeTransporter() {
  const accessToken = await getAccessToken();
  return nodemailer.createTransport({
    host: process.env.SMTP_HOST,
    port: Number(process.env.SMTP_PORT),
    secure: false,
    auth: {
      type: "OAuth2",
      user: process.env.MAIL_FROM_ADDRESS,
      accessToken,
    },
  });
}

async function sendMail({ to, subject, html }) {
  const transporter = await makeTransporter();
  const info = await transporter.sendMail({
    from: `"${process.env.MAIL_FROM_NAME}" <${process.env.MAIL_FROM_ADDRESS}>`,
    to,
    subject,
    html,
  });
  return info.messageId;
}

module.exports = { sendMail };
```

### Cek koneksi (opsional tapi berguna)

```js
transporter.verify()
  .then(() => console.log("SMTP siap"))
  .catch((err) => console.error("SMTP gagal:", err));
```

---

## Bagian 5: Contoh kirim OTP

```js
const { sendMail } = require("./mailer");

function generateOtp() {
  return String(Math.floor(100000 + Math.random() * 900000)); // 6 digit
}

async function sendOtp(userEmail) {
  const otp = generateOtp();

  // Simpan otp ke DB/Redis dengan TTL (mis. 5 menit) untuk verifikasi nanti.
  // await redis.set(`otp:${userEmail}`, otp, "EX", 300);

  await sendMail({
    to: userEmail,
    subject: "Kode Verifikasi Anda",
    html: `
      <p>Halo,</p>
      <p>Kode verifikasi Anda adalah:</p>
      <p style="font-size:24px;font-weight:bold;letter-spacing:4px">${otp}</p>
      <p>Kode berlaku selama 5 menit. Jangan bagikan ke siapa pun.</p>
    `,
  });

  return otp;
}
```

Contoh endpoint Express:

```js
const express = require("express");
const app = express();
app.use(express.json());

app.post("/otp/send", async (req, res) => {
  try {
    await sendOtp(req.body.email);
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ ok: false, error: String(err) });
  }
});

app.listen(3000, () => console.log("Mailer API di http://localhost:3000"));
```

---

## Bagian 6: Contoh notifikasi dengan template HTML

Pisahkan template biar rapi. `templates/renewal.js`:

```js
module.exports = ({ name, dueDate, amount }) => `
  <div style="font-family:Arial,sans-serif;line-height:1.5">
    <p>Halo ${name},</p>
    <p>Kontrak Anda akan berakhir pada <b>${dueDate}</b>.</p>
    <p>Total tagihan perpanjangan: <b>${amount}</b>.</p>
    <p>Silakan lakukan pembayaran sebelum tanggal jatuh tempo.</p>
    <p>Terima kasih.</p>
  </div>
`;
```

Pakai:

```js
const renewalTemplate = require("./templates/renewal");

await sendMail({
  to: "user@example.com",
  subject: "Pengingat Perpanjangan Kontrak",
  html: renewalTemplate({ name: "Budi", dueDate: "20 Juli 2026", amount: "Rp1.500.000" }),
});
```

> Untuk volume banyak, jangan kirim langsung dari request. Masukkan job ke **queue**
> (RabbitMQ) dan proses lewat worker dengan retry. Lihat `PRODUCTION_READINESS.md`.

---

## Bagian 7: Deliverability (biar tidak masuk junk)

Ini bagian paling menentukan. Kode SMTP yang benar tidak menjamin masuk inbox. Yang
menentukan adalah **autentikasi domain**. Set tiga record ini di DNS domain kamu:

### SPF

```
Type: TXT
Name: @
Value: v=spf1 include:spf.protection.outlook.com -all
```

### DKIM

1. Buka **Microsoft 365 Defender** (<https://security.microsoft.com>).
2. **Email & collaboration -> Policies & rules -> Threat policies -> DKIM**.
3. Pilih domain kamu, aktifkan DKIM.
4. Microsoft memberi **2 record CNAME**. Tambahkan ke DNS domain.

### DMARC

```
Type: TXT
Name: _dmarc
Value: v=DMARC1; p=none; rua=mailto:dmarc@domainmu.com
```

Mulai dari `p=none` (mantau saja), lalu naikkan ke `p=quarantine` dan akhirnya `p=reject`
setelah yakin semua email sah.

### Verifikasi

- Kirim tes ke Gmail, buka **Show original**, pastikan **SPF: PASS** dan **DKIM: PASS**.
- Cek skor di <https://www.mail-tester.com>.

---

## Bagian 8: Troubleshooting

| Masalah | Kemungkinan penyebab dan solusi |
|---------|--------------------------------|
| `535 5.7.139 Authentication unsuccessful` | Authenticated SMTP belum diaktifkan (Bagian 1), atau Basic Auth sudah diblokir. Pindah ke OAuth2. |
| `535 ... basic authentication is disabled` | Tenant sudah mematikan Basic Auth. Gunakan OAuth2 (Opsi B). |
| Email masuk Junk | SPF/DKIM/DMARC belum benar (Bagian 7), atau reputasi domain masih baru. |
| `Client does not have permissions to send as this sender` | Alamat `from` harus sama dengan mailbox yang login, atau butuh izin Send As. |
| Timeout ke port 587 | Firewall/hosting memblokir port 587. Cek jaringan server. |
| Kena throttle saat volume naik | Exchange Online bukan untuk bulk. Pertimbangkan Amazon SES / Postmark untuk skala besar. |

---

## Ringkasan

- Aktifkan **Authenticated SMTP** di Office 365.
- Untuk produksi, pakai **OAuth2 (XOAUTH2)**, bukan password, karena Basic Auth sedang
  dihentikan Microsoft.
- Kirim lewat Nodemailer ke `smtp.office365.com:587` (STARTTLS).
- Set **SPF, DKIM, DMARC** supaya email masuk inbox, bukan junk.
- Untuk volume banyak, gunakan **queue + worker** dengan retry.
