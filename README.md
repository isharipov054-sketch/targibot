# Targibot — screenshot sanash dasturi

Telegramdagi **"Targ'ibot"** papkasidagi guruhlarga tashlangan IMKON reklama screenshotlarini
kunma-kun sanab, `Targibot.xlsx` jadvalidagi har bir filial qatoriga yozib beradigan dastur.
Windows noutbukda, o'z Telegram akkauntingiz bilan ishlaydi (server kerak emas).

- Guruhlar faqat Telegramdagi papkadan olinadi (papka nomi `sozlamalar.ini` da).
- Sanaladigan rasm: ichida `IMKON`, `yangi yil simfoniyasi` yoki `73 240 04 40` yozuvi bor rasm
  (yozuv OCR bilan o'qiladi) va tepasida telefon soati ko'rinadigan screenshot. Flayerning kamerada
  olingan rasmi va boshqa rasmlar sanalmaydi.
- Telegramda faqat o'qiydi: o'zgartiradigan so'rovlar (yuborish, o'chirish, "o'qildi" qilish...)
  dastur ichida bloklangan.
- Qo'lda yozilgan sonlarga tegmaydi, faqat bo'sh kataklarni to'ldiradi (sozlamada o'zgartirsa bo'ladi).
- Har ishga tushganda jadval nusxasini `zaxira` papkasiga saqlaydi.
- Sanalar Toshkent vaqti (UTC+5) bo'yicha; har kuni kechagi kungacha sanaydi.
- Telegramga kirish: QR kod (tavsiya) yoki telefon kodi.

## Fayllar

| Fayl | Vazifasi |
|---|---|
| `0_ornatish.bat` | Kerakli kutubxonalarni o'rnatadi, `sozlamalar.ini` ni yaratadi |
| `_python.bat` | Mos Python versiyasini (3.11–3.14) topadi, boshqa .bat fayllar ishlatadi |
| `1_kirish.bat` | Telegramga kirish (bir marta) va papkani tekshirish |
| `2_guruhlarni_moslash.bat` | Papkadagi guruhlarni filiallarga moslaydi (`guruhlar.xlsx`) |
| `3_sanash.bat` | Har kuni: screenshotlarni sanab, jadvalga yozadi |
| `4_tekshirish.bat` | Qo'lda sanalgan kunlar bilan solishtiradi (`tekshiruv.xlsx`) |
| `sozlamalar_namuna.ini` | Sozlamalar namunasi (`sozlamalar.ini` shundan yaratiladi) |
| `sanash.py` | Asosiy dastur |
| `QOLLANMA.txt` | To'liq qo'llanma (o'zbekcha) |
| `tests/` | Telegramsiz avtomatik testlar (`python -m pytest tests`) |

## Qisqacha ishga tushirish

1. Windows uchun Python 3.12 o'rnating ("Add python.exe to PATH" belgisi bilan). Python 3.15 hozircha mos emas.
2. `0_ornatish.bat` ni ishga tushiring.
3. my.telegram.org dan `api_id` va `api_hash` oling va `sozlamalar.ini` ga yozing.
4. Telegramda "Targ'ibot" papkasini oching va guruhlarni unga qo'shing.
5. `Targibot.xlsx` ni shu papkaga qo'ying.
6. `1_kirish.bat` → `2_guruhlarni_moslash.bat` → (`4_tekshirish.bat`) → har kuni `3_sanash.bat`.

Batafsil: [`QOLLANMA.txt`](QOLLANMA.txt).

## Muhim

`sozlamalar.ini` (api_id, api_hash), `*.session` fayllari, `Targibot.xlsx` va boshqa jadvallar
bu repoga yuklanmaydi — ular `.gitignore` da ko'rsatilgan. Repo ochiq.
