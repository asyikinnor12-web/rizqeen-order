# Setup sistem order Rizqeen (percuma)

Order page: https://asyikinnor12-web.github.io/rizqeen-order/

## 1. Pasang backend Google (sekali sahaja, lebih kurang 10 minit)

1. Buka https://sheets.new dengan akaun Google yang patut terima e-mel order.
2. Namakan Sheet: **Order Rizqeen**.
3. Menu **Extensions > Apps Script**.
4. Padam semua kod dalam `Code.gs`. Tampal kandungan fail [`apps-script/Code.gs`](apps-script/Code.gs).
5. Klik **Save** (ikon disket).
6. Pilih fungsi **setup** di bar atas, klik **Run**.
   - Google minta kebenaran: **Review permissions** > pilih akaun > **Advanced** > **Go to project (unsafe)** > **Allow**.
   - Amaran "unsafe" itu biasa untuk script sendiri yang belum disemak Google.
7. Klik **Deploy > New deployment**.
   - Ikon gear > **Web app**.
   - Execute as: **Me**.
   - Who has access: **Anyone**.
   - Klik **Deploy**, salin **Web app URL** (bermula `https://script.google.com/macros/s/...`).
8. Hantar Web app URL itu kepada Claude. Claude sambungkan ke order page.

## 2. Semasa live

- Tab **Combo** dalam Sheet: tambah atau ubah combo. Kolum **Aktif** = `YA` untuk tunjuk, `TIDAK` untuk sorok.
  Gambar: nama fail dalam folder `img/` repo, dipisah koma. Contoh `9pm_rebel_100ml_baru.jpg, 9pm_night_out_100ml.webp`.
- Customer ada 10 minit dari buka link untuk ambil harga combo. Selepas itu combo tak boleh dipilih.

## 3. Bila order masuk

1. E-mel **[Rizqeen] Order RZyyMMdd-001** masuk. Ada butiran dan link resit.
2. Semak bank OCBC. Kalau duit masuk, tukar **Status Bayaran** kepada `Sah`.

## 4. Hantar ke J&T

1. Dalam Sheet, menu **Rizqeen > Eksport order SAH ke fail J&T**.
2. Buka fail yang dibuat > **File > Download > Microsoft Excel (.xlsx)**.
3. Log masuk J&T VIP > Bulk Import > upload fail itu > print airwaybill.
   - Kolum fail eksport ini perlu disesuaikan dengan template J&T VIP. Hantar template J&T kepada Claude sekali.

## 5. Hantar tracking ke customer

1. Isi **No Tracking** dalam Sheet.
2. Kolum **WhatsApp Tracking** jadi link "Hantar tracking". Klik, WhatsApp terbuka dengan mesej siap. Tekan Send.

## Had versi percuma

- Bayaran tak disahkan automatik. Sentiasa semak bank sebelum pos.
- Hantar ke J&T guna fail import, bukan API. API J&T perlu customer code dan API key dari J&T.
- Tracking dihantar dengan satu klik setiap customer, bukan automatik sepenuhnya.
