# Dashboard untung

Skill Claude yang kira untung kedai kau dan bina dashboard dalam Google Sheet kau sendiri.

Jualan, tolak kos barang, tolak iklan, tolak pos dan fi. Yang tinggal, untung.

## Apa yang kau dapat

- Untung setiap bulan, dan berapa ringgit tinggal daripada setiap RM100 jualan
- Untung ikut tempat jual (Shopee, TikTok Shop, WhatsApp, website)
- 5 produk paling untung
- Amaran kuning kalau ada kos yang kau lupa isi. Ia tak akan teka.

## Cara guna

1. Di halaman GitHub ni, tekan butang hijau **Code**, lepas tu **Download ZIP**. Buka zip tu, dan pilih folder tu dalam Claude (tab Code).
2. Letak fail jualan (CSV atau Excel) dalam folder `data`. Tak ada fail pun boleh, bagitahu nombor dalam chat.
3. Taip: **buat dashboard untung**
4. Claude tanya kos kau, lepas tu bagi satu skrip untuk ditampal dalam Google Sheet. Tampal sekali je.

Bulan depan, letak fail baru dan taip: **tambah bulan baru**

## Nak cuba dulu?

Tampal `Kod.gs` (dalam `.claude/skills/dashboard-untung`) terus dalam Google Sheet kosong: **Extensions > Apps Script**, tampal, **Save**, **Run**. Google akan minta kebenaran sekali, untuk sheet tu sahaja. Ia keluar dengan nombor contoh. Nak buang nanti: menu **Untung > Padam data contoh**.

## Pasal data kau

- Fail kau kekal dalam laptop. Yang masuk Google Sheet cuma tarikh, tempat jual, produk, unit, order, jualan dan kos.
- Nama, nombor telefon dan alamat pelanggan tak dibawa masuk.
- Skrip tu hanya boleh sentuh satu Google Sheet yang kau tampal. Ia tak hantar apa-apa keluar.

Ni alat untuk urus kedai, bukan penyata akaun rasmi atau untuk cukai.

Dibuat untuk kelas SeniDigital, seni.digital
