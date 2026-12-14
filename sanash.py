# -*- coding: utf-8 -*-
"""
Telegram guruhlaridagi screenshotlarni sanab, Targibot.xlsx jadvaliga yozadigan dastur.

Ishlatish (odatda .bat fayllar orqali):
    python sanash.py guruhlar     -> Telegramdagi guruhlaringizni topib, guruhlar.xlsx yaratadi
    python sanash.py sanash       -> bo'sh kataklarni sanab, Excelga yozadi
    python sanash.py tekshirish   -> o'zingiz yozgan kataklarni qayta sanab, tekshiruv.xlsx ga solishtiradi

Dastur faqat O'QIYDI: Telegramga hech narsa yubormaydi, hech narsani o'chirmaydi.
"""

import asyncio
import configparser
import datetime as dt
import difflib
import getpass
import io
import json
import logging
import os
import re
import shutil
import sys
from copy import copy

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:  # pragma: no cover
    print("openpyxl o'rnatilmagan. Avval 0_ornatish.bat ni ishga tushiring.")
    sys.exit(1)

PAPKA = os.path.dirname(os.path.abspath(__file__))
SOZLAMALAR = os.path.join(PAPKA, "sozlamalar.ini")
GURUHLAR_FAYL = os.path.join(PAPKA, "guruhlar.xlsx")
KESH_FAYL = os.path.join(PAPKA, "kesh.json")
TEKSHIRUV_FAYL = os.path.join(PAPKA, "tekshiruv.xlsx")
SESSIYA = os.path.join(PAPKA, "sessiya")

TOSHKENT = dt.timezone(dt.timedelta(hours=5))
EXCEL_0 = dt.datetime(1899, 12, 30)


class Xato(Exception):
    """Foydalanuvchiga tushunarli xabar bilan to'xtash."""


# ----------------------------------------------------------------- sozlamalar

def sozlamalarni_oqish(yol=SOZLAMALAR):
    if not os.path.exists(yol):
        raise Xato("sozlamalar.ini topilmadi. U sanash.py bilan bitta papkada bo'lishi kerak.")
    cp = configparser.ConfigParser(inline_comment_prefixes=(";", "#"))
    cp.read(yol, encoding="utf-8-sig")
    s = {}
    s["api_id"] = cp.get("telegram", "api_id", fallback="").strip()
    s["api_hash"] = cp.get("telegram", "api_hash", fallback="").strip()
    s["excel"] = cp.get("excel", "fayl", fallback="Targibot.xlsx").strip()
    if not os.path.isabs(s["excel"]):
        s["excel"] = os.path.join(PAPKA, s["excel"])
    s["varaq"] = cp.get("excel", "varaq", fallback="").strip()
    s["boshlanish"] = sana_oqish(cp.get("sanash", "boshlanish", fallback="01.12.2026"))
    s["tugash"] = sana_oqish(cp.get("sanash", "tugash", fallback="31.12.2026"))
    s["rejim"] = cp.get("sanash", "rejim", fallback="imkon").strip().lower()
    if s["rejim"] not in ("imkon", "hammasi"):
        raise Xato("sozlamalar.ini da rejim faqat 'imkon' yoki 'hammasi' bo'lishi mumkin.")
    belgilar = cp.get("sanash", "belgilar", fallback="IMKON, SIMFONIYA, 73 240 04 40")
    s["belgilar"] = [b.strip() for b in belgilar.split(",") if b.strip()]
    s["ustiga_yozish"] = ha_yoq(cp.get("sanash", "qolda_yozilganni_ozgartirish", fallback="yoq"))
    s["bugun_ham"] = ha_yoq(cp.get("sanash", "bugunni_ham_sanash", fallback="yoq"))
    return s


def ha_yoq(matn):
    m = matn.strip().lower().replace("'", "").replace("‘", "").replace("’", "")
    return m in ("ha", "xa", "yes", "1", "true")


def sana_oqish(matn):
    matn = matn.strip()
    for f in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(matn, f).date()
        except ValueError:
            pass
    raise Xato(f"Sana noto'g'ri yozilgan: '{matn}'. Masalan: 01.12.2026")


# ------------------------------------------------------------ matn/moslashtirish

_KIRILL = {
    "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "yo", "ж": "j",
    "з": "z", "и": "i", "й": "y", "к": "k", "л": "l", "м": "m", "н": "n", "о": "o",
    "п": "p", "р": "r", "с": "s", "т": "t", "у": "u", "ф": "f", "х": "x", "ц": "ts",
    "ч": "ch", "ш": "sh", "щ": "sh", "ъ": "", "ы": "i", "ь": "", "э": "e", "ю": "yu",
    "я": "ya", "ў": "o", "қ": "q", "ғ": "g", "ҳ": "h",
}


def normal_nom(matn):
    """Guruh/filial nomini solishtirish uchun bir xil ko'rinishga keltiradi."""
    m = str(matn or "").lower()
    m = "".join(_KIRILL.get(h, h) for h in m)
    m = re.sub(r"[^a-z]", "", m)
    # Lotin yozuvidagi turli imlolarni yaqinlashtirish
    m = m.replace("x", "h").replace("q", "k").replace("sh", "s").replace("ch", "c")
    return m


def oxshashlik(filial_n, guruh_n):
    """0..1 oralig'ida: filial nomi guruh nomining ichida qanchalik bor."""
    if not filial_n or not guruh_n:
        return 0.0
    if filial_n in guruh_n:
        return 1.0
    L = len(filial_n)
    if len(guruh_n) <= L:
        return difflib.SequenceMatcher(None, filial_n, guruh_n).ratio()
    eng = 0.0
    for i in range(len(guruh_n) - L + 1):
        r = difflib.SequenceMatcher(None, filial_n, guruh_n[i:i + L]).ratio()
        if r > eng:
            eng = r
    return eng


def moslik_taklif(filiallar, guruhlar, chegara=0.8):
    """
    filiallar: barcha filial nomlari (guruhi bor-yo'qligidan qat'i nazar, raqobat uchun)
    guruhlar: [(nom, id), ...]
    Qaytaradi: {filial: [(ball, guruh_nomi, id), ...] eng yaxshisi birinchi}
    Har bir guruh faqat bitta filialga (eng mos, teng bo'lsa nomi uzunrog'iga) beriladi.
    """
    natija = {f: [] for f in filiallar}
    fn = {f: normal_nom(f) for f in filiallar}
    for gnom, gid in guruhlar:
        gn = normal_nom(gnom)
        bonus = 0.05 if re.search(r"targ|reklam|imkon", gn) else 0.0
        eng, engf = 0.0, None
        for f in filiallar:
            b = oxshashlik(fn[f], gn)
            if b > eng + 1e-9 or (abs(b - eng) < 1e-9 and engf is not None and len(fn[f]) > len(fn[engf])):
                eng, engf = b, f
        if engf is not None and eng >= chegara:
            natija[engf].append((eng + bonus, gnom, gid))
    for f in natija:
        natija[f].sort(key=lambda x: -x[0])
    return natija


def belgi_bormi(ocr_matn, belgilar):
    """OCR o'qigan matnda belgilardan biri bormi (IMKON, telefon raqami va h.k.)."""
    if not ocr_matn:
        return False
    katta = ocr_matn.upper()
    faqat_raqam = re.sub(r"\D", "", katta)
    harflar = re.sub(r"[^A-Z0-9]", "", katta).replace("0", "O").replace("1", "I")
    for b in belgilar:
        bu = b.upper()
        if re.fullmatch(r"[\d\s\-()+]+", bu):
            r = re.sub(r"\D", "", bu)
            if r and r in faqat_raqam:
                return True
        else:
            h = re.sub(r"[^A-Z0-9]", "", bu).replace("0", "O").replace("1", "I")
            if h and h in harflar:
                return True
    return False


# --------------------------------------------------------------------- sanalar

def kun_oraligi(kun):
    """Toshkent vaqti bo'yicha kunning boshi va oxiri (UTC da)."""
    bosh = dt.datetime(kun.year, kun.month, kun.day, tzinfo=TOSHKENT)
    return bosh.astimezone(dt.timezone.utc), (bosh + dt.timedelta(days=1)).astimezone(dt.timezone.utc)


def toshkent_kuni(vaqt):
    if vaqt.tzinfo is None:
        vaqt = vaqt.replace(tzinfo=dt.timezone.utc)
    return vaqt.astimezone(TOSHKENT).date()


def bugun_toshkent():
    return dt.datetime.now(TOSHKENT).date()


def oxirgi_kun(s, bugun=None):
    bugun = bugun or bugun_toshkent()
    chek = bugun if s["bugun_ham"] else bugun - dt.timedelta(days=1)
    return min(s["tugash"], chek)


# ---------------------------------------------------------------------- Excel

def katak_sana(qiymat):
    if isinstance(qiymat, dt.datetime):
        return qiymat.date()
    if isinstance(qiymat, dt.date):
        return qiymat
    if isinstance(qiymat, (int, float)) and 40000 <= qiymat <= 60000:
        return (EXCEL_0 + dt.timedelta(days=int(qiymat))).date()
    if isinstance(qiymat, str):
        m = re.fullmatch(r"\s*(\d{1,2})[./](\d{1,2})[./](\d{4})\s*", qiymat)
        if m:
            try:
                return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                return None
    return None


def bosh_katakmi(qiymat):
    return qiymat is None or (isinstance(qiymat, str) and qiymat.strip() == "")


class Jadval:
    """Targibot jadvalini o'qish va yozish."""

    def __init__(self, yol, varaq_nomi=""):
        self.yol = yol
        if not os.path.exists(yol):
            raise Xato(f"Excel fayl topilmadi: {yol}\nFaylni dastur papkasiga qo'ying yoki sozlamalar.ini da yo'lini yozing.")
        self.wb = openpyxl.load_workbook(yol)
        varaqlar = [self.wb[varaq_nomi]] if varaq_nomi else self.wb.worksheets
        for ws in varaqlar:
            if self._sarlavha_top(ws):
                self.ws = ws
                break
        else:
            raise Xato("Jadvalda 'Filial nomi' va 'Targ'ibot guruhlari' ustunlari topilmadi.")
        self._qatorlar()

    def _sarlavha_top(self, ws):
        for r in range(1, min(ws.max_row, 20) + 1):
            f_col = g_col = None
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str):
                    n = normal_nom(v)
                    if "filial" in n and f_col is None:
                        f_col = c
                    elif "targ" in n and g_col is None:
                        g_col = c
            if f_col and g_col:
                self.sarlavha, self.f_col, self.g_col = r, f_col, g_col
                return True
        return False

    def _qatorlar(self):
        ws = self.ws
        self.sana_col = {}
        for c in range(self.g_col + 1, ws.max_column + 1):
            s = katak_sana(ws.cell(self.sarlavha, c).value)
            if s:
                self.sana_col[s] = c
        self.qatorlar = []  # (qator, filial, guruhi_bormi)
        for r in range(self.sarlavha + 1, ws.max_row + 1):
            f = ws.cell(r, self.f_col).value
            if bosh_katakmi(f):
                continue
            g = ws.cell(r, self.g_col).value
            self.qatorlar.append((r, str(f).strip(), isinstance(g, str) and g.strip() == "+"))

    def sanalarni_qosh(self, kunlar):
        """Yetishmayotgan sana ustunlarini oxirgi sana ustuni uslubida qo'shadi."""
        ws = self.ws
        qoshildi = []
        for kun in sorted(kunlar):
            if kun in self.sana_col:
                continue
            if self.sana_col:
                namuna = max(self.sana_col.values())
            else:
                namuna = None
            yangi = ws.max_column + 1
            # Oxirgi sana ustunidan keyingi bo'sh ustunga yozamiz
            if namuna is not None:
                yangi = namuna + 1
                while not bosh_katakmi(ws.cell(self.sarlavha, yangi).value):
                    yangi += 1
            sk = ws.cell(self.sarlavha, yangi)
            if namuna is not None:
                nk = ws.cell(self.sarlavha, namuna)
                if isinstance(nk.value, (int, float)) and not isinstance(nk.value, bool):
                    sk.value = (dt.datetime(kun.year, kun.month, kun.day) - EXCEL_0).days
                else:
                    sk.value = dt.datetime(kun.year, kun.month, kun.day)
                self._uslub(nk, sk)
                for r in range(self.sarlavha + 1, ws.max_row + 1):
                    self._uslub(ws.cell(r, namuna), ws.cell(r, yangi))
                kenglik = ws.column_dimensions[get_column_letter(namuna)].width
                if kenglik:
                    ws.column_dimensions[get_column_letter(yangi)].width = kenglik
            else:
                sk.value = dt.datetime(kun.year, kun.month, kun.day)
                sk.number_format = "dd.mm.yyyy"
            self.sana_col[kun] = yangi
            qoshildi.append(kun)
        return qoshildi

    @staticmethod
    def _uslub(dan, ga):
        if dan.has_style:
            ga.font = copy(dan.font)
            ga.border = copy(dan.border)
            ga.fill = copy(dan.fill)
            ga.number_format = dan.number_format
            ga.protection = copy(dan.protection)
            ga.alignment = copy(dan.alignment)

    def qiymat(self, qator, kun):
        return self.ws.cell(qator, self.sana_col[kun]).value

    def yoz(self, qator, kun, son):
        self.ws.cell(qator, self.sana_col[kun]).value = son

    def saqlash(self):
        """Birinchi saqlashdan oldin asl faylning nusxasini zaxira/ papkasiga qo'yadi."""
        try:
            if not getattr(self, "_zaxiralandi", False):
                zaxira_papka = os.path.join(os.path.dirname(self.yol), "zaxira")
                os.makedirs(zaxira_papka, exist_ok=True)
                nom, kengaytma = os.path.splitext(os.path.basename(self.yol))
                vaqt = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                shutil.copy2(self.yol, os.path.join(zaxira_papka, f"{nom}_{vaqt}{kengaytma}"))
                self._zaxiralandi = True
            self.wb.save(self.yol)
        except PermissionError:
            raise Xato("Excel fayl ochiq turibdi. Uni Excelda yoping va dasturni qayta ishga tushiring.")


def kerakli_kataklar(jadval, s, moslik, rejim_tekshirish=False, bugun=None):
    """
    Qaysi (qator, filial, kun) kataklarni sanash kerakligini aniqlaydi.
    rejim_tekshirish=False: bo'sh kataklar (yoki ustiga_yozish=ha bo'lsa hammasi)
    rejim_tekshirish=True: faqat qo'lda yozilgan kataklar
    """
    tugash = oxirgi_kun(s, bugun)
    kunlar = []
    k = s["boshlanish"]
    while k <= tugash:
        kunlar.append(k)
        k += dt.timedelta(days=1)
    natija, guruhsiz = [], []
    for qator, filial, bor in jadval.qatorlar:
        if not bor:
            continue
        if not moslik.get(filial):
            guruhsiz.append(filial)
            continue
        for kun in kunlar:
            v = jadval.qiymat(qator, kun) if kun in jadval.sana_col else None
            bosh = bosh_katakmi(v)
            if rejim_tekshirish:
                if not bosh:
                    natija.append((qator, filial, kun))
            elif bosh or s["ustiga_yozish"]:
                natija.append((qator, filial, kun))
    return natija, guruhsiz


# ------------------------------------------------------------- guruhlar.xlsx

def guruhlar_fayl_yoz(yol, filiallar_plus, taklif, barcha, eski=None):
    """
    filiallar_plus: '+' belgili filiallar (tartib bilan)
    taklif: moslik_taklif natijasi
    barcha: [(nom, id, turi), ...]
    eski: {filial: [guruh_nomi, ...]} oldingi tanlovlar (saqlab qolinadi)
    """
    eski = eski or {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Moslik"
    ws.append(["Filial nomi", "Telegram guruh (ro'yxatdan tanlang)", "Izoh"])
    for f in filiallar_plus:
        if f in eski and any(eski[f]):
            for g in eski[f]:
                ws.append([f, g, "oldin tanlangan"])
            continue
        t = taklif.get(f) or []
        if t:
            izoh = "avtomatik topildi — tekshiring"
            if len(t) > 1:
                izoh += "; boshqa o'xshashlar: " + ", ".join(x[1] for x in t[1:4])
            ws.append([f, t[0][1], izoh])
        else:
            ws.append([f, None, "TOPILMADI — ro'yxatdan tanlang"])
    ws2 = wb.create_sheet("Barcha guruhlarim")
    ws2.append(["Guruh nomi", "ID", "Turi"])
    for nom, gid, turi in barcha:
        ws2.append([nom, gid, turi])
    n = max(2, len(barcha) + 1)
    dv = DataValidation(type="list", formula1=f"'Barcha guruhlarim'!$A$2:$A${n}", allow_blank=True)
    dv.error = "Ro'yxatdagi guruhlardan birini tanlang"
    dv.showErrorMessage = False
    ws.add_data_validation(dv)
    dv.add(f"B2:B{max(2, ws.max_row + 20)}")
    from openpyxl.styles import Font, PatternFill
    for w in (ws, ws2):
        for c in w[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDEBF7")
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 60
    ws2.column_dimensions["A"].width = 45
    ws2.column_dimensions["B"].width = 18
    ws.freeze_panes = "A2"
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 3).value or "").startswith("TOPILMADI"):
            ws.cell(r, 3).font = Font(color="C00000", bold=True)
    wb.save(yol)


def guruhlar_fayl_oqish(yol):
    """Qaytaradi: ({filial: [guruh_nomi,...]}, {guruh_nomi: id})"""
    if not os.path.exists(yol):
        raise Xato("guruhlar.xlsx topilmadi. Avval 1_guruhlarni_moslash.bat ni ishga tushiring.")
    wb = openpyxl.load_workbook(yol, data_only=True)
    ws = wb["Moslik"]
    moslik = {}
    for r in range(2, ws.max_row + 1):
        f, g = ws.cell(r, 1).value, ws.cell(r, 2).value
        if bosh_katakmi(f):
            continue
        f = str(f).strip()
        moslik.setdefault(f, [])
        if not bosh_katakmi(g):
            moslik[f].append(str(g).strip())
    idlar = {}
    if "Barcha guruhlarim" in wb.sheetnames:
        ws2 = wb["Barcha guruhlarim"]
        for r in range(2, ws2.max_row + 1):
            nom, gid = ws2.cell(r, 1).value, ws2.cell(r, 2).value
            if not bosh_katakmi(nom) and gid is not None:
                idlar.setdefault(str(nom).strip(), int(gid))
    return moslik, idlar


# ------------------------------------------------------------------- sanash

def rasmmi(xabar):
    """Xabarda rasm bormi (oddiy rasm yoki fayl ko'rinishidagi rasm; stiker/gif emas)."""
    if getattr(xabar, "photo", None) is not None:
        return True
    hujjat = getattr(xabar, "document", None)
    if hujjat is None:
        return False
    if getattr(xabar, "sticker", None) is not None or getattr(xabar, "gif", None) is not None:
        return False
    mime = getattr(hujjat, "mime_type", "") or ""
    return mime.startswith("image/") and mime != "image/webp"


class Tanigich:
    """Rasmdagi matnni o'qib, IMKON belgilarini qidiradi."""

    def __init__(self, belgilar):
        self.belgilar = belgilar
        try:
            from rapidocr import RapidOCR
        except ImportError:
            raise Xato("Matn o'qish kutubxonasi (rapidocr) o'rnatilmagan. 0_ornatish.bat ni qayta ishga tushiring\n"
                       "yoki sozlamalar.ini da rejim = hammasi qiling (barcha rasmlar sanaladi).")
        logging.getLogger("RapidOCR").setLevel(logging.ERROR)
        try:
            self.ocr = RapidOCR(params={"Global.log_level": "error"})
        except Exception:
            self.ocr = RapidOCR()

    def matn(self, rasm_baytlari):
        from PIL import Image
        import numpy as np
        rasm = Image.open(io.BytesIO(rasm_baytlari)).convert("RGB")
        r = self.ocr(np.array(rasm)[:, :, ::-1])
        if r is None or not getattr(r, "txts", None):
            return ""
        return " ".join(r.txts)

    def mosmi(self, rasm_baytlari):
        try:
            return belgi_bormi(self.matn(rasm_baytlari), self.belgilar)
        except Exception as e:  # buzilgan rasm va h.k.
            print(f"    (rasmni o'qib bo'lmadi: {e})")
            return False


class Kesh:
    def __init__(self, yol=KESH_FAYL):
        self.yol = yol
        self.d = {}
        if os.path.exists(yol):
            try:
                with open(yol, encoding="utf-8") as f:
                    self.d = json.load(f)
            except Exception:
                self.d = {}
        self.ozgardi = 0

    def ol(self, k):
        return self.d.get(k)

    def qoy(self, k, v):
        self.d[k] = v
        self.ozgardi += 1
        if self.ozgardi >= 50:
            self.saqla()

    def saqla(self):
        if self.ozgardi:
            tmp = self.yol + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.d, f)
            os.replace(tmp, self.yol)
            self.ozgardi = 0


async def guruhni_sanash(xabarlar_oqimi, kunlar, rejim, tanigich, kesh, guruh_id, yuklab_ol):
    """
    xabarlar_oqimi: yangi xabardan eskisiga qarab keladigan async iterator
    kunlar: sanash kerak bo'lgan kunlar to'plami (Toshkent sanasi)
    yuklab_ol: async funksiya(xabar) -> rasm baytlari
    Qaytaradi: {kun: son}
    """
    natija = {k: 0 for k in kunlar}
    if not kunlar:
        return natija
    eng_erta, _ = kun_oraligi(min(kunlar))
    tekshirildi = 0
    async for x in xabarlar_oqimi:
        vaqt = x.date if x.date.tzinfo else x.date.replace(tzinfo=dt.timezone.utc)
        if vaqt < eng_erta:
            break
        kun = toshkent_kuni(vaqt)
        if kun not in natija or not rasmmi(x):
            continue
        if rejim == "hammasi":
            natija[kun] += 1
            continue
        kalit = f"{guruh_id}:{x.id}"
        mos = kesh.ol(kalit)
        if mos is None:
            baytlar = await yuklab_ol(x)
            mos = bool(baytlar) and tanigich.mosmi(baytlar)
            kesh.qoy(kalit, 1 if mos else 0)
            tekshirildi += 1
            if tekshirildi % 25 == 0:
                print(f"    ... {tekshirildi} ta rasm o'qildi")
        if mos:
            natija[kun] += 1
    return natija


# ---------------------------------------------------------------- Telegram

def _kod_qayerga(sent):
    """Telegram kodni qayerga yuborganini oddiy so'z bilan aytadi."""
    turi = type(getattr(sent, "type", None)).__name__
    if turi == "SentCodeTypeApp":
        return "Kod Telegram ilovangizga yuborildi ('Telegram' nomli rasmiy chatga)."
    if turi in ("SentCodeTypeSms", "SentCodeTypeFirebaseSms", "SentCodeTypeSmsWord", "SentCodeTypeSmsPhrase"):
        return "Kod SMS orqali telefoningizga yuborildi."
    if turi in ("SentCodeTypeCall", "SentCodeTypeFlashCall", "SentCodeTypeMissedCall"):
        return "Telegram telefoningizga qo'ng'iroq qiladi, kod o'sha orqali beriladi."
    if turi == "SentCodeTypeEmailCode":
        naqsh = getattr(sent.type, "email_pattern", "") or ""
        return f"Kod elektron pochtangizga yuborildi {naqsh}".strip()
    if turi == "SentCodeTypeFragmentSms":
        return "Kod Fragment orqali yuborildi (raqamingiz Fragment'da olingan)."
    if turi == "SentCodeTypeSetUpEmailRequired":
        return "Telegram avval pochta ulashni talab qilyapti. Bu holda QR kod bilan kiring."
    return f"Kod yuborildi ({turi})."


async def _parol_bilan(client):
    from telethon import errors
    for _ in range(3):
        parol = getpass.getpass("Ikki bosqichli parolingiz (yozganda ko'rinmaydi): ")
        try:
            await client.sign_in(password=parol)
            return
        except errors.PasswordHashInvalidError:
            print("Parol noto'g'ri, qayta yozing.")
    raise Xato("Parol 3 marta noto'g'ri yozildi.")


async def _qr_bilan_kirish(client):
    from telethon import errors
    try:
        import qrcode
    except ImportError:
        raise Xato("QR kod uchun 'qrcode' kutubxonasi yo'q. 0_ornatish.bat ni qayta ishga tushiring.")
    rasm_yol = os.path.join(PAPKA, "qr_kod.png")
    qr = await client.qr_login()
    try:
        for urinish in range(6):
            q = qrcode.QRCode(border=2)
            q.add_data(qr.url)
            q.make(fit=True)
            try:
                q.make_image().save(rasm_yol)
                if hasattr(os, "startfile"):
                    os.startfile(rasm_yol)
            except Exception:
                pass
            print()
            try:
                q.print_ascii(invert=True)
            except Exception:
                pass
            print("QR kodni telefoningizdagi Telegram bilan skanerlang:")
            print("  Telegram > Sozlamalar (Настройки) > Qurilmalar (Устройства) >")
            print("  'Kompyuterni ulash' (Подключить устройство) tugmasini bosing va QR kodga tuting.")
            print(f"QR kod rasm bo'lib ham ochildi: {rasm_yol}")
            print("Kutilyapti...")
            try:
                await qr.wait(timeout=55)
                break
            except asyncio.TimeoutError:
                print("QR kod eskirdi, yangisi chiqarilmoqda...")
                await qr.recreate()
            except errors.SessionPasswordNeededError:
                await _parol_bilan(client)
                break
        else:
            raise Xato("QR kod skanerlanmadi. Dasturni qayta ishga tushiring.")
    finally:
        try:
            os.remove(rasm_yol)
        except OSError:
            pass


async def _kod_bilan_kirish(client):
    from telethon import errors
    telefon = input("Telegram telefon raqamingiz (+998...): ").strip().replace(" ", "")
    try:
        sent = await client.send_code_request(telefon)
    except errors.FloodWaitError as e:
        daqiqa = max(1, round(e.seconds / 60))
        raise Xato(f"Telegram ko'p urinish bo'lgani uchun kod yuborishni {daqiqa} daqiqaga to'xtatdi.\n"
                   "Hozir QR kod bilan kiring (dasturni qayta ishga tushirib, 1 ni tanlang).")
    except errors.PhoneNumberInvalidError:
        raise Xato("Telefon raqami noto'g'ri. +998901234567 ko'rinishida yozing.")
    except errors.PhoneNumberBannedError:
        raise Xato("Telegram bu raqamni bloklagan.")
    except errors.ApiIdInvalidError:
        raise Xato("sozlamalar.ini dagi api_id yoki api_hash noto'g'ri. my.telegram.org dan qayta ko'chiring.")
    except errors.RPCError as e:
        raise Xato(f"Telegram kod yubormadi: {e.__class__.__name__}. QR kod bilan kirib ko'ring.")
    print(_kod_qayerga(sent))
    for _ in range(3):
        kod = input("Kodni kiriting (kelmasa, shunchaki Enter bosing — QR kodga o'tamiz): ").strip().replace(" ", "")
        if not kod:
            await _qr_bilan_kirish(client)
            return
        try:
            await client.sign_in(telefon, kod, phone_code_hash=sent.phone_code_hash)
            return
        except errors.PhoneCodeInvalidError:
            print("Kod noto'g'ri, qayta yozing.")
        except errors.PhoneCodeExpiredError:
            raise Xato("Kod eskirdi. Dasturni qayta ishga tushiring yoki QR kod bilan kiring.")
        except errors.SessionPasswordNeededError:
            await _parol_bilan(client)
            return
        except errors.FloodWaitError as e:
            raise Xato(f"Telegram ko'p urinish uchun {max(1, round(e.seconds / 60))} daqiqaga to'xtatdi. Keyinroq urinib ko'ring.")
    raise Xato("Kod 3 marta noto'g'ri yozildi.")


async def telegram_ulanish(s):
    try:
        from telethon import TelegramClient, errors
    except ImportError:
        raise Xato("telethon o'rnatilmagan. Avval 0_ornatish.bat ni ishga tushiring.")
    if not s["api_id"] or not s["api_hash"] or not s["api_id"].isdigit():
        raise Xato("sozlamalar.ini da api_id va api_hash yozilmagan (qo'llanmadagi 2-qadamga qarang).")
    client = TelegramClient(SESSIYA, int(s["api_id"]), s["api_hash"])
    client.flood_sleep_threshold = 0  # kirishda kutish bo'lsa, jim turmasdan darhol aytamiz
    print("Telegramga ulanilmoqda...")
    try:
        await client.connect()
    except Exception as e:
        raise Xato(f"Telegramga ulanib bo'lmadi ({e.__class__.__name__}). Internetni tekshiring.")
    try:
        if not await client.is_user_authorized():
            print()
            print("Telegramga kirish kerak (faqat birinchi marta).")
            print("  1 - QR kod bilan (telefondagi Telegram bilan skanerlaysiz) — tavsiya etiladi")
            print("  2 - telefon raqam va kod bilan")
            tanlov = input("1 yoki 2 ni yozib, Enter bosing: ").strip()
            if tanlov == "2":
                await _kod_bilan_kirish(client)
            else:
                await _qr_bilan_kirish(client)
            men = await client.get_me()
            print(f"Kirildi: {getattr(men, 'first_name', '') or ''} ({getattr(men, 'phone', '') or ''})")
    except BaseException:
        await client.disconnect()
        raise
    client.flood_sleep_threshold = 120
    return client


async def barcha_guruhlar(client):
    natija = []
    async for d in client.iter_dialogs():
        if d.is_group or d.is_channel:
            turi = "guruh" if d.is_group else "kanal"
            natija.append((d.name or "(nomsiz)", d.id, turi, d.entity))
    # Bir xil nomli guruhlarni ajratish
    soni = {}
    for n, *_ in natija:
        soni[n] = soni.get(n, 0) + 1
    return [((f"{n} #{gid}" if soni[n] > 1 else n), gid, t, e) for n, gid, t, e in natija]


async def buyruq_guruhlar(s):
    jadval = Jadval(s["excel"], s["varaq"])
    filiallar = [f for _, f, _ in jadval.qatorlar]
    plus = [f for _, f, b in jadval.qatorlar if b]
    client = await telegram_ulanish(s)
    try:
        print("Guruhlaringiz ro'yxati olinmoqda...")
        gr = await barcha_guruhlar(client)
    finally:
        await client.disconnect()
    print(f"{len(gr)} ta guruh/kanal topildi.")
    taklif = moslik_taklif(filiallar, [(n, gid) for n, gid, _, _ in gr])
    eski = None
    if os.path.exists(GURUHLAR_FAYL):
        try:
            eski, _ = guruhlar_fayl_oqish(GURUHLAR_FAYL)
        except Exception:
            eski = None
    try:
        guruhlar_fayl_yoz(GURUHLAR_FAYL, plus, taklif, sorted([(n, gid, t) for n, gid, t, _ in gr], key=lambda x: x[0].lower()), eski)
    except PermissionError:
        raise Xato("guruhlar.xlsx ochiq turibdi. Uni yoping va qayta ishga tushiring.")
    topilmadi = [f for f in plus if not (eski and eski.get(f)) and not taklif.get(f)]
    print()
    print("Tayyor: guruhlar.xlsx yaratildi.")
    print("Uni oching va har bir filial yonidagi guruh to'g'riligini tekshiring.")
    if topilmadi:
        print(f"{len(topilmadi)} ta filialga guruh topilmadi: " + ", ".join(topilmadi))
        print("Ularni B ustunida ro'yxatdan tanlang (katakni bosing, o'ng tomonda strelka chiqadi).")


async def sanab_chiqish(s, kataklar, moslik, idlar, filial_tayyor=None):
    """kataklar: [(qator, filial, kun)] -> {(qator, kun): son}, ogohlantirishlar
    filial_tayyor: har bir filial sanalgach chaqiriladi ({(qator, kun): son}) — natija darhol saqlanadi."""
    client = await telegram_ulanish(s)
    tanigich = Tanigich(s["belgilar"]) if s["rejim"] == "imkon" else None
    kesh = Kesh()
    ogoh = []
    natija = {}
    try:
        print("Guruhlaringiz ro'yxati olinmoqda...")
        gr = await barcha_guruhlar(client)
        id_entity = {gid: e for _, gid, _, e in gr}
        nom_id = {n: gid for n, gid, _, _ in gr}
        filial_kunlar = {}
        for qator, filial, kun in kataklar:
            filial_kunlar.setdefault((qator, filial), set()).add(kun)
        jami = len(filial_kunlar)
        for i, ((qator, filial), kunlar) in enumerate(filial_kunlar.items(), 1):
            print(f"[{i}/{jami}] {filial}: {len(kunlar)} kun")
            yigindi = {k: 0 for k in kunlar}
            ok = True
            for gnom in moslik[filial]:
                gid = idlar.get(gnom) or nom_id.get(gnom)
                ent = id_entity.get(gid)
                if ent is None:
                    ogoh.append(f"{filial}: '{gnom}' guruhi Telegramda topilmadi — bu filial yozilmadi.")
                    ok = False
                    break
                oxiri = kun_oraligi(max(kunlar))[1]

                async def yuklab_ol(x):
                    try:
                        return await client.download_media(x, file=bytes)
                    except Exception as e:
                        print(f"    (rasm yuklanmadi: {e})")
                        return None

                son = await guruhni_sanash(client.iter_messages(ent, offset_date=oxiri), kunlar,
                                           s["rejim"], tanigich, kesh, gid, yuklab_ol)
                for k, v in son.items():
                    yigindi[k] += v
                kesh.saqla()
            if ok:
                qism = {(qator, k): v for k, v in yigindi.items()}
                natija.update(qism)
                if filial_tayyor:
                    filial_tayyor(qism)
                print("    " + ", ".join(f"{k.day}-dek: {v}" for k, v in sorted(yigindi.items())))
    finally:
        kesh.saqla()
        await client.disconnect()
    return natija, ogoh


async def buyruq_sanash(s, bugun=None):
    jadval = Jadval(s["excel"], s["varaq"])
    moslik, idlar = guruhlar_fayl_oqish(GURUHLAR_FAYL)
    tugash = oxirgi_kun(s, bugun)
    kunlar = [s["boshlanish"] + dt.timedelta(days=i) for i in range((s["tugash"] - s["boshlanish"]).days + 1)]
    qoshildi = jadval.sanalarni_qosh(kunlar)
    kataklar, guruhsiz = kerakli_kataklar(jadval, s, moslik, bugun=bugun)
    if not kataklar:
        if qoshildi:
            jadval.saqlash()
        print(f"Sanash kerak bo'lgan bo'sh katak yo'q ({tugash.strftime('%d.%m.%Y')} gacha hammasi to'ldirilgan).")
        return
    print(f"{tugash.strftime('%d.%m.%Y')} gacha {len(kataklar)} ta katak sanaladi. Rejim: {s['rejim']}.")
    jadval.saqlash()  # sana ustunlari qo'shilgan bo'lsa ham, Excel yopiqligini ham tekshiradi

    def filial_tayyor(qism):
        for (qator, kun), son in qism.items():
            jadval.yoz(qator, kun, son)
        jadval.saqlash()

    natija, ogoh = await sanab_chiqish(s, kataklar, moslik, idlar, filial_tayyor)
    print()
    print(f"Tayyor: {len(natija)} ta katak Excelga yozildi.")
    if qoshildi:
        print(f"Jadvalga {len(qoshildi)} ta yangi sana ustuni qo'shildi.")
    for g in guruhsiz:
        ogoh.append(f"{g}: guruhlar.xlsx da guruh tanlanmagan — yozilmadi.")
    if ogoh:
        print("\nDiqqat:")
        for o in ogoh:
            print(" - " + o)


async def buyruq_tekshirish(s, bugun=None):
    jadval = Jadval(s["excel"], s["varaq"])
    moslik, idlar = guruhlar_fayl_oqish(GURUHLAR_FAYL)
    kataklar, _ = kerakli_kataklar(jadval, s, moslik, rejim_tekshirish=True, bugun=bugun)
    if not kataklar:
        print("Qo'lda yozilgan katak topilmadi, tekshiradigan narsa yo'q.")
        return
    print(f"Siz yozgan {len(kataklar)} ta katak qayta sanaladi (jadval o'zgarmaydi).")
    natija, ogoh = await sanab_chiqish(s, kataklar, moslik, idlar)
    tekshiruv_yoz(jadval, kataklar, natija)
    print("\nTayyor: tekshiruv.xlsx ni oching.")
    for o in ogoh:
        print(" - " + o)


def tekshiruv_yoz(jadval, kataklar, natija, yol=TEKSHIRUV_FAYL):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tekshiruv"
    ws.append(["Filial", "Sana", "Siz yozgan", "Dastur sanagan", "Farq"])
    teng = jami = 0
    for qator, filial, kun in kataklar:
        if (qator, kun) not in natija:
            continue
        siz = jadval.qiymat(qator, kun)
        d = natija[(qator, kun)]
        try:
            farq = d - float(siz)
            farq = int(farq) if farq == int(farq) else farq
        except (TypeError, ValueError):
            farq = None
        jami += 1
        if farq == 0:
            teng += 1
        ws.append([filial, kun.strftime("%d.%m.%Y"), siz, d, farq])
    ws.append([])
    ws.append([f"Bir xil chiqqanlar: {teng} / {jami}"])
    for col, w in zip("ABCDE", (22, 12, 12, 16, 8)):
        ws.column_dimensions[col].width = w
    wb.save(yol)


# --------------------------------------------------------------------- asosiy

def main(argv):
    if len(argv) < 2 or argv[1] not in ("guruhlar", "sanash", "tekshirish"):
        print(__doc__)
        return 1
    try:
        s = sozlamalarni_oqish()
        buyruq = {"guruhlar": buyruq_guruhlar, "sanash": buyruq_sanash, "tekshirish": buyruq_tekshirish}[argv[1]]
        asyncio.run(buyruq(s))
        return 0
    except Xato as e:
        print("\nXATO: " + str(e))
        return 2
    except KeyboardInterrupt:
        print("\nTo'xtatildi.")
        return 3


if __name__ == "__main__":
    sys.exit(main(sys.argv))
