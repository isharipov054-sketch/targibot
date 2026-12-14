# Targibot — screenshot sanash dasturi

Telegram guruhlariga tashlangan IMKON reklama screenshotlarini kunma-kun sanab,
`Targibot.xlsx` jadvalidagi har bir filial qatoriga yozib beradigan dastur.

- Telegramda faqat o'qiydi: hech narsa yubormaydi, hech narsani o'chirmaydi.
- Qo'lda yozilgan sonlarga tegmaydi, faqat bo'sh kataklarni to'ldiradi.
- Har ishga tushganda jadvalning eski nusxasini `zaxira` papkasiga saqlaydi.
- Sanalar Toshkent vaqti bo'yicha.

## Fayllar

| Fayl | Vazifasi |
|---|---|
| `sanash.py` | Asosiy dastur |
| `sozlamalar.ini` | Sozlamalar (api_id, api_hash, sanalar, rejim) |
| `0_ornatish.bat` | Kerakli kutubxonalarni o'rnatadi (bir marta) |
| `1_guruhlarni_moslash.bat` | Filiallarni Telegram guruhlariga moslaydi (`guruhlar.xlsx`) |
| `2_sanash.bat` | Screenshotlarni sanab, jadvalga yozadi |
| `3_tekshirish.bat` | Qo'lda yozilgan sonlarni qayta sanab solishtiradi (`tekshiruv.xlsx`) |
| `QOLLANMA.txt` | To'liq qo'llanma |
| `requirements.txt` | Python kutubxonalari ro'yxati |

## Qisqacha ishga tushirish

1. Windows uchun Python 3.12 o'rnating ("Add python.exe to PATH" belgisi bilan).
2. my.telegram.org saytidan `api_id` va `api_hash` oling va `sozlamalar.ini` ga yozing.
3. `Targibot.xlsx` faylini shu papkaga qo'ying.
4. `0_ornatish.bat`, keyin `1_guruhlarni_moslash.bat`, keyin `2_sanash.bat` ni ishga tushiring.

Batafsil: `QOLLANMA.txt`.

## Muhim

`api_id`, `api_hash`, `*.session` fayllari va `Targibot.xlsx` jadvalini bu repoga
yuklamang. Ular `.gitignore` da ko'rsatilgan.
