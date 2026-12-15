# -*- coding: utf-8 -*-
"""
Telegram "Targ'ibot" papkasidagi guruhlarga tashlangan IMKON screenshotlarini kunma-kun
sanab, Targibot.xlsx jadvaliga yozadigan dastur.

Ishlatish (odatda .bat fayllar orqali):
    python sanash.py kirish       -> Telegramga kirish (QR kod yoki telefon kodi) va papkani tekshirish
    python sanash.py guruhlar     -> papkadagi guruhlarni filiallarga moslab, guruhlar.xlsx yaratadi
    python sanash.py sanash       -> bo'sh kataklarni sanab, Excelga yozadi
    python sanash.py tekshirish [kun ...]
                                  -> siz qo'lda yozgan kataklarni qayta sanab, tekshiruv.xlsx ga
                                     solishtiradi (masalan: tekshirish 05.12.2026)

Dastur Telegramda faqat O'QIYDI: hech narsa yubormaydi, hech narsani o'chirmaydi.
"""

import asyncio
import base64
import concurrent.futures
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
import traceback
from collections import namedtuple
from copy import copy

try:
    import openpyxl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:  # pragma: no cover
    print("openpyxl o'rnatilmagan. Avval 0_ornatish.bat ni ishga tushiring.")
    sys.exit(1)

PAPKA = os.path.dirname(os.path.abspath(__file__))
SOZLAMALAR = os.path.join(PAPKA, "sozlamalar.ini")
SOZLAMALAR_NAMUNA = os.path.join(PAPKA, "sozlamalar_namuna.ini")
GURUHLAR_FAYL = os.path.join(PAPKA, "guruhlar.xlsx")
KESH_FAYL = os.path.join(PAPKA, "kesh.json")
YOZILGANLAR_FAYL = os.path.join(PAPKA, "yozilganlar.json")
TEKSHIRUV_FAYL = os.path.join(PAPKA, "tekshiruv.xlsx")
QR_HTML = os.path.join(PAPKA, "qr_kod.html")
XATO_LOG = os.path.join(PAPKA, "xato.log")
SESSIYA = os.path.join(PAPKA, "sessiya")

TOSHKENT = dt.timezone(dt.timedelta(hours=5))
EXCEL_0 = dt.datetime(1899, 12, 30)
ZAXIRA_SONI = 100
TEPA_ULUSH = 0.05  # rasm bo'yining tepadagi 5% i — telefon holat qatori (soat, batareya) shu yerda  # zaxira papkasida eng ko'pi bilan shuncha nusxa saqlanadi

MOSLIK_VARAQ = "Moslik"
PAPKA_VARAQ = "Papkadagi guruhlar"

Guruh = namedtuple("Guruh", "id nom turi entity")


class Xato(Exception):
    """Foydalanuvchiga tushunarli xabar bilan to'xtash."""


# ----------------------------------------------------------------- sozlamalar

def sozlamalarni_oqish(yol=SOZLAMALAR):
    if not os.path.exists(yol):
        if yol == SOZLAMALAR and os.path.exists(SOZLAMALAR_NAMUNA):
            shutil.copyfile(SOZLAMALAR_NAMUNA, yol)
            print("sozlamalar.ini yaratildi (sozlamalar_namuna.ini dan nusxa).")
        else:
            raise Xato("sozlamalar.ini topilmadi. U sanash.py bilan bitta papkada bo'lishi kerak.")
    cp = configparser.ConfigParser(inline_comment_prefixes=(";", "#"), interpolation=None)
    try:
        try:
            cp.read(yol, encoding="utf-8-sig")
        except UnicodeDecodeError:  # Notepad "ANSI" qilib saqlagan bo'lsa
            cp.read(yol, encoding="cp1251")
    except configparser.Error as e:
        raise Xato(f"sozlamalar.ini da yozuv xatosi bor: {e}")
    s = {}
    s["api_id"] = cp.get("telegram", "api_id", fallback="").strip()
    s["api_hash"] = cp.get("telegram", "api_hash", fallback="").strip()
    s["papka"] = cp.get("telegram", "papka", fallback="Targ'ibot").strip()
    if not s["papka"]:
        raise Xato("sozlamalar.ini da papka nomi yozilmagan ([telegram] bo'limida: papka = Targ'ibot).")
    s["excel"] = cp.get("excel", "fayl", fallback="Targibot.xlsx").strip()
    if not os.path.isabs(s["excel"]):
        s["excel"] = os.path.join(PAPKA, s["excel"])
    s["varaq"] = cp.get("excel", "varaq", fallback="").strip()
    s["boshlanish"] = sana_oqish(cp.get("sanash", "boshlanish", fallback="01.12.2026"))
    s["tugash"] = sana_oqish(cp.get("sanash", "tugash", fallback="31.12.2026"))
    if s["tugash"] < s["boshlanish"]:
        raise Xato("sozlamalar.ini da 'tugash' sanasi 'boshlanish' dan oldin bo'lib qolgan.")
    s["rejim"] = cp.get("sanash", "rejim", fallback="imkon").strip().lower()
    if s["rejim"] not in ("imkon", "hammasi"):
        raise Xato("sozlamalar.ini da rejim faqat 'imkon' yoki 'hammasi' bo'lishi mumkin.")
    belgilar = cp.get("sanash", "belgilar", fallback="IMKON, yangi yil simfoniyasi, 73 240 04 40")
    s["belgilar"] = [b.strip() for b in belgilar.split(",") if b.strip()]
    if s["rejim"] == "imkon" and not s["belgilar"]:
        raise Xato("sozlamalar.ini da 'belgilar' bo'sh. Masalan: belgilar = IMKON, yangi yil simfoniyasi, 73 240 04 40")
    try:
        s["min_nisbat"] = float(cp.get("sanash", "min_nisbat", fallback="0").replace(",", ".") or 0)
    except ValueError:
        raise Xato("sozlamalar.ini da min_nisbat son bo'lishi kerak (masalan 0 yoki 1.5).")
    s["faqat_screenshot"] = ha_yoq(cp.get("sanash", "faqat_screenshot", fallback="ha"))
    s["ustiga_yozish"] = ha_yoq(cp.get("sanash", "qolda_yozilganni_ozgartirish", fallback="yoq"))
    s["dastur_qayta"] = ha_yoq(cp.get("sanash", "dastur_yozganini_qayta_sanash", fallback="yoq"))
    s["bugun_ham"] = ha_yoq(cp.get("sanash", "bugunni_ham_sanash", fallback="yoq"))
    return s


def ha_yoq(matn):
    m = matn.strip().lower().replace("'", "").replace("‘", "").replace("’", "").replace("ʻ", "")
    return m in ("ha", "xa", "yes", "1", "true")


def sana_oqish(matn):
    matn = matn.strip()
    for f in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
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
    """Guruh/filial/papka nomini solishtirish uchun bir xil ko'rinishga keltiradi (kirill -> lotin)."""
    m = str(matn or "").lower()
    m = "".join(_KIRILL.get(h, h) for h in m)
    m = re.sub(r"[^a-z0-9]", "", m)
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


def eng_mos_filial(filiallar, guruh_nomi, chegara=0.8):
    """Guruh nomiga eng mos filial va ball (teng bo'lsa nomi uzunrog'i). Topilmasa (None, ball)."""
    gn = normal_nom(guruh_nomi)
    eng, engf = 0.0, None
    for f in filiallar:
        fn = normal_nom(f)
        b = oxshashlik(fn, gn)
        if b > eng + 1e-9 or (abs(b - eng) < 1e-9 and engf is not None and len(fn) > len(normal_nom(engf))):
            eng, engf = b, f
    return (engf if eng >= chegara else None), eng


def moslik_taklif(filiallar, guruhlar, chegara=0.8):
    """
    filiallar: barcha filial nomlari (guruhi bor-yo'qligidan qat'i nazar, raqobat uchun)
    guruhlar: [(nom, id), ...]
    Qaytaradi: {filial: [(ball, guruh_nomi, id), ...] eng yaxshisi birinchi}
    Har bir guruh faqat bitta filialga (eng mos) beriladi.
    """
    natija = {f: [] for f in filiallar}
    for gnom, gid in guruhlar:
        f, ball = eng_mos_filial(filiallar, gnom, chegara)
        if f is not None:
            bonus = 0.05 if re.search(r"targ|reklam|imkon", normal_nom(gnom)) else 0.0
            natija[f].append((ball + bonus, gnom, gid))
    for f in natija:
        natija[f].sort(key=lambda x: -x[0])
    return natija


def _belgi_naqsh(belgi):
    """Belgi so'zi/iborasi uchun regex: butun so'z sifatida, OCR adashishlariga chidamli (0/O, 1/I)."""
    soz_naqsh = []
    for soz in re.findall(r"[A-Z0-9]+", belgi.upper()):
        harf = []
        for h in soz:
            if h in "O0":
                harf.append("[O0]")
            elif h in "I1":
                harf.append("[I1L|]")
            else:
                harf.append(re.escape(h))
        soz_naqsh.append("".join(harf))
    if not soz_naqsh:
        return None
    return re.compile(r"(?<![A-Z0-9])" + r"[^A-Z0-9]{0,3}".join(soz_naqsh) + r"(?![A-Z0-9])")


def belgi_topish(ocr_matn, belgilar):
    """OCR o'qigan matnda qaysi belgi bor (IMKON, telefon raqami...). Topilmasa None."""
    if not ocr_matn:
        return None
    katta = ocr_matn.upper()
    faqat_raqam = re.sub(r"\D", "", katta)
    for b in belgilar:
        if re.fullmatch(r"[\d\s\-()+]+", b):
            r = re.sub(r"\D", "", b)
            if r and r in faqat_raqam:
                return b
        else:
            n = _belgi_naqsh(b)
            if n is not None and n.search(katta):
                return b
    return None


def belgi_bormi(ocr_matn, belgilar):
    return belgi_topish(ocr_matn, belgilar) is not None


_SOAT = re.compile(r"(?<!\d)([01]?\d|2[0-3])\s?[:.]\s?([0-5]\d)(?!\d)")


def soat_bormi(matn):
    """Telefon holat qatoridagi soat (15:30, 9:05) bormi."""
    m = _SOAT.search(matn or "")
    return m.group(0).replace(" ", "") if m else None


def tepa_kerakmi(info, s):
    """Keshdagi eski yozuvda tepadagi matn yo'q bo'lsa, rasmni tepasini o'qish kerak."""
    return bool(s.get("faqat_screenshot")) and info is not None and not info.get("x") and "y" not in info


def rasm_baho(info, s):
    """Kesh/OCR ma'lumotidan qaror: (sanaladimi, sabab)."""
    if not info:
        return False, "o'qilmadi"
    if info.get("x"):
        return False, "rasm buzilgan"
    w, h = info.get("w") or 0, info.get("h") or 0
    if s.get("min_nisbat") and w and h / w < s["min_nisbat"]:
        return False, f"tik screenshot emas ({w}x{h})"
    b = belgi_topish(info.get("t", ""), s["belgilar"])
    if not b:
        return False, "belgi yo'q"
    if s.get("faqat_screenshot"):
        soat = soat_bormi(info.get("y", ""))
        if not soat:
            return False, f"{b} bor, lekin screenshot emas (tepada telefon soati yo'q) — flayer/kamera rasmi"
        return True, f"topildi: {b}; tepada soat {soat}"
    return True, f"topildi: {b}"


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


def kunlar_oraligi(bosh, oxir):
    return [bosh + dt.timedelta(days=i) for i in range((oxir - bosh).days + 1)]


def sana_matn(kun):
    return kun.strftime("%d.%m.%Y")


# ---------------------------------------------------------------------- Excel

def katak_sana(qiymat):
    if isinstance(qiymat, dt.datetime):
        return qiymat.date()
    if isinstance(qiymat, dt.date):
        return qiymat
    if isinstance(qiymat, (int, float)) and not isinstance(qiymat, bool) and 40000 <= qiymat <= 60000:
        return (EXCEL_0 + dt.timedelta(days=int(qiymat))).date()
    if isinstance(qiymat, str):
        m = re.fullmatch(r"\s*(\d{1,2})[./-](\d{1,2})[./-](\d{4})\s*", qiymat)
        if m:
            try:
                return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError:
                return None
    return None


def bosh_katakmi(qiymat):
    return qiymat is None or (isinstance(qiymat, str) and qiymat.strip() == "")


def excel_ochiqmi(yol):
    """Windows da Excel ochiq faylni qulflaydi: yozish uchun ochib ko'ramiz."""
    try:
        with open(yol, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def atomik_saqlash(wb, yol):
    tmp = yol + ".tmp"
    try:
        wb.save(tmp)
        os.replace(tmp, yol)
    except PermissionError:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise Xato(f"{os.path.basename(yol)} ochiq turibdi. Uni Excelda yoping va dasturni qayta ishga tushiring.")


class Jadval:
    """Targibot jadvalini o'qish va yozish."""

    def __init__(self, yol, varaq_nomi=""):
        self.yol = yol
        if not os.path.exists(yol):
            raise Xato(f"Excel fayl topilmadi: {yol}\n"
                       "Targibot.xlsx ni dastur papkasiga qo'ying yoki sozlamalar.ini da yo'lini yozing.")
        try:
            self.wb = openpyxl.load_workbook(yol)
            self._qiymatlar = openpyxl.load_workbook(yol, data_only=True)  # formulali sarlavhalar uchun
        except PermissionError:
            raise Xato("Excel fayl ochiq turibdi. Uni Excelda yoping va dasturni qayta ishga tushiring.")
        except Exception as e:
            raise Xato(f"Excel faylni ochib bo'lmadi ({e.__class__.__name__}: {e}). Fayl .xlsx formatida bo'lishi kerak.")
        varaqlar = list(self.wb.worksheets)
        if varaq_nomi and varaq_nomi in self.wb.sheetnames:
            varaqlar = [self.wb[varaq_nomi]] + [w for w in varaqlar if w.title != varaq_nomi]
        for ws in varaqlar:
            if self._sarlavha_top(ws):
                self.ws = ws
                self.ws_q = self._qiymatlar[ws.title]
                break
        else:
            raise Xato("Jadvalda 'Filial nomi' va 'Targ'ibot guruhlari' ustunlari topilmadi.\n"
                       "Sarlavha qatorida shu ikki ustun nomi yozilgan bo'lishi kerak.")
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

    def _sarlavha_sana(self, c):
        v = self.ws.cell(self.sarlavha, c).value
        s = katak_sana(v)
        if s is None and isinstance(v, str) and v.startswith("="):
            s = katak_sana(self.ws_q.cell(self.sarlavha, c).value)
        return s

    def _qatorlar(self):
        ws = self.ws
        self.sana_col = {}
        for c in range(self.g_col + 1, ws.max_column + 1):
            s = self._sarlavha_sana(c)
            if s and s not in self.sana_col:
                self.sana_col[s] = c
        self.qatorlar = []  # (qator, filial, guruhi_bormi)
        for r in range(self.sarlavha + 1, ws.max_row + 1):
            f = ws.cell(r, self.f_col).value
            if bosh_katakmi(f):
                continue
            g = ws.cell(r, self.g_col).value
            plus = isinstance(g, str) and g.strip() in ("+", "＋")
            self.qatorlar.append((r, str(f).strip(), plus))

    def sanalarni_qosh(self, kunlar):
        """Yetishmayotgan sana ustunlarini oxirgi sana ustuni uslubida (xuddi shu formatda) qo'shadi."""
        ws = self.ws
        qoshildi = []
        for kun in sorted(kunlar):
            if kun in self.sana_col:
                continue
            namuna = max(self.sana_col.values()) if self.sana_col else None
            if namuna is not None:
                yangi = namuna + 1
                while not bosh_katakmi(ws.cell(self.sarlavha, yangi).value):
                    yangi += 1
            else:
                yangi = max(ws.max_column, self.g_col) + 1
            sk = ws.cell(self.sarlavha, yangi)
            if namuna is not None:
                nk = ws.cell(self.sarlavha, namuna)
                if isinstance(nk.value, dt.datetime):
                    sk.value = dt.datetime(kun.year, kun.month, kun.day)
                else:
                    sk.value = (dt.datetime(kun.year, kun.month, kun.day) - EXCEL_0).days
                self._uslub(nk, sk)
                for r in range(self.sarlavha + 1, ws.max_row + 1):
                    self._uslub(ws.cell(r, namuna), ws.cell(r, yangi))
                kenglik = ws.column_dimensions[get_column_letter(namuna)].width
                if kenglik:
                    ws.column_dimensions[get_column_letter(yangi)].width = kenglik
            else:
                sk.value = (dt.datetime(kun.year, kun.month, kun.day) - EXCEL_0).days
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
        if kun not in self.sana_col:
            return None
        return self.ws.cell(qator, self.sana_col[kun]).value

    def yoz(self, qator, kun, son):
        self.ws.cell(qator, self.sana_col[kun]).value = son

    def zaxira(self):
        """Jadvalning hozirgi holatini zaxira/ papkasiga nusxalaydi (eskilarini tozalaydi)."""
        zaxira_papka = os.path.join(os.path.dirname(self.yol), "zaxira")
        os.makedirs(zaxira_papka, exist_ok=True)
        nom, kengaytma = os.path.splitext(os.path.basename(self.yol))
        vaqt = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        manzil = os.path.join(zaxira_papka, f"{nom}_{vaqt}{kengaytma}")
        shutil.copy2(self.yol, manzil)
        eski = sorted(f for f in os.listdir(zaxira_papka) if f.startswith(nom + "_") and f.endswith(kengaytma))
        for f in eski[:-ZAXIRA_SONI]:
            try:
                os.remove(os.path.join(zaxira_papka, f))
            except OSError:
                pass
        return manzil

    def saqlash(self):
        atomik_saqlash(self.wb, self.yol)


class Yozilganlar:
    """Dastur o'zi yozgan kataklar ro'yxati: qo'lda yozilganlarni dastur yozganlaridan ajratish uchun."""

    def __init__(self, yol=None):
        self.yol = yol = yol or YOZILGANLAR_FAYL
        self.d = {}
        if os.path.exists(yol):
            try:
                with open(yol, encoding="utf-8") as f:
                    self.d = json.load(f)
            except Exception:
                self.d = {}

    @staticmethod
    def _k(filial, kun):
        return f"{filial}|{kun.isoformat()}"

    def belgila(self, filial, kun, son):
        self.d[self._k(filial, kun)] = son

    def dastur_yozganmi(self, filial, kun, qiymat):
        k = self._k(filial, kun)
        if k not in self.d:
            return False
        try:
            return float(self.d[k]) == float(qiymat)
        except (TypeError, ValueError):
            return False

    def saqla(self):
        tmp = self.yol + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.d, f, ensure_ascii=False, indent=0)
        os.replace(tmp, self.yol)


def kerakli_kataklar(jadval, s, moslik, yozilganlar, rejim="sanash", bugun=None, faqat_kunlar=None):
    """
    Qaysi (qator, filial, kun) kataklarni sanash kerakligini aniqlaydi.
    rejim="sanash": bo'sh kataklar (+ sozlamaga qarab qo'lda/dastur yozganlari)
    rejim="tekshirish": faqat qo'lda yozilgan kataklar
    moslik: {filial: [guruh_id, ...]}
    Qaytaradi: (kataklar, guruhsiz_filiallar)
    """
    tugash = oxirgi_kun(s, bugun)
    kunlar = kunlar_oraligi(s["boshlanish"], tugash) if tugash >= s["boshlanish"] else []
    if faqat_kunlar:
        kunlar = [k for k in kunlar if k in faqat_kunlar]
    natija, guruhsiz = [], []
    for qator, filial, bor in jadval.qatorlar:
        if not bor:
            continue
        if not moslik.get(filial):
            guruhsiz.append(filial)
            continue
        for kun in kunlar:
            v = jadval.qiymat(qator, kun)
            if bosh_katakmi(v):
                if rejim == "sanash":
                    natija.append((qator, filial, kun))
                continue
            dasturniki = yozilganlar.dastur_yozganmi(filial, kun, v)
            if rejim == "tekshirish":
                if not dasturniki:
                    natija.append((qator, filial, kun))
            elif (dasturniki and s["dastur_qayta"]) or (not dasturniki and s["ustiga_yozish"]):
                natija.append((qator, filial, kun))
    return natija, guruhsiz


# ------------------------------------------------------------- guruhlar.xlsx

def korinadigan_nomlar(guruhlar):
    """Bir xil nomli guruhlarni ajratish uchun: {id: ko'rinadigan nom}."""
    soni = {}
    for g in guruhlar:
        soni[g.nom] = soni.get(g.nom, 0) + 1
    return {g.id: (f"{g.nom} (#{g.id})" if soni[g.nom] > 1 else g.nom) for g in guruhlar}


def guruhlar_fayl_yoz(yol, barcha_filiallar, plus_filiallar, guruhlar, eski=None):
    """
    barcha_filiallar: jadvaldagi barcha filiallar (taklif uchun raqobat)
    plus_filiallar: '+' belgili filiallar (tartib bilan)
    guruhlar: [Guruh] — papkadagi guruhlar
    eski: {filial: [guruh_id, ...]} oldingi tanlovlar (saqlab qolinadi)
    Qaytaradi: (moslik {filial: [id]}, moslanmagan [Guruh])
    """
    eski = eski or {}
    nomlar = korinadigan_nomlar(guruhlar)
    papkada = {g.id for g in guruhlar}
    taklif = moslik_taklif(barcha_filiallar, [(nomlar[g.id], g.id) for g in guruhlar])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = MOSLIK_VARAQ
    ws.append(["Filial nomi", "Telegram guruh (ro'yxatdan tanlang)", "Izoh"])
    moslik = {}
    # oldin tanlangan guruhlar boshqa filialga taklif qilinmasin
    band = {gid for f in plus_filiallar for gid in eski.get(f, []) if gid in papkada}
    for f in plus_filiallar:
        oldingi = [gid for gid in eski.get(f, []) if gid in papkada]
        if oldingi:
            for gid in oldingi:
                ws.append([f, nomlar[gid], "oldin tanlangan"])
                moslik.setdefault(f, []).append(gid)
                band.add(gid)
            continue
        izoh_old = "oldin tanlangan guruh endi papkada yo'q; " if eski.get(f) else ""
        t = [x for x in (taklif.get(f) or []) if x[2] not in band]
        if t:
            izoh = izoh_old + "dastur taklif qildi — tekshiring"
            if len(t) > 1:
                izoh += "; boshqa o'xshashlar: " + ", ".join(x[1] for x in t[1:4])
            ws.append([f, t[0][1], izoh])
            moslik[f] = [t[0][2]]
            band.add(t[0][2])
        else:
            ws.append([f, None, izoh_old + "TOPILMADI — ro'yxatdan tanlang yoki bo'sh qoldiring"])

    moslanmagan = [g for g in guruhlar if g.id not in band]

    ws2 = wb.create_sheet(PAPKA_VARAQ)
    ws2.append(["Guruh nomi", "ID", "Turi", "Holati", "Eng o'xshash filial"])
    for g in sorted(guruhlar, key=lambda x: nomlar[x.id].lower()):
        r = ws2.max_row + 1
        f, _ = eng_mos_filial(barcha_filiallar, nomlar[g.id])
        izoh = f or "-"
        if f and f not in plus_filiallar:
            izoh += " (jadvalda '+' yo'q)"
        ws2.append([nomlar[g.id], g.id, g.turi,
                    f'=IF(COUNTIF({MOSLIK_VARAQ}!$B:$B,A{r})>0,"moslangan","MOSLANMAGAN")', izoh])

    n = max(2, len(guruhlar) + 1)
    dv = DataValidation(type="list", formula1=f"'{PAPKA_VARAQ}'!$A$2:$A${n}", allow_blank=True)
    dv.error = "Ro'yxatdagi guruhlardan birini tanlang"
    dv.errorTitle = "Guruh"
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(f"B2:B{max(2, ws.max_row + 30)}")

    qizil = PatternFill("solid", fgColor="FFC7CE")
    ws2.conditional_formatting.add(f"D2:D{n}", CellIsRule(operator="equal", formula=['"MOSLANMAGAN"'],
                                                          fill=qizil, font=Font(color="9C0006", bold=True)))
    for w in (ws, ws2):
        for c in w[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDEBF7")
        w.freeze_panes = "A2"
    for col, kenglik in zip("ABC", (24, 45, 70)):
        ws.column_dimensions[col].width = kenglik
    for col, kenglik in zip("ABCDE", (45, 18, 8, 15, 30)):
        ws2.column_dimensions[col].width = kenglik
    for r in range(2, ws.max_row + 1):
        if "TOPILMADI" in str(ws.cell(r, 3).value or ""):
            ws.cell(r, 3).font = Font(color="C00000", bold=True)
    atomik_saqlash(wb, yol)
    return moslik, moslanmagan


def guruhlar_fayl_oqish(yol):
    """
    Qaytaradi: (moslik {filial: [guruh_id, ...]}, nomlar {guruh_id: nom}, xatolar [matn])
    """
    if not os.path.exists(yol):
        raise Xato("guruhlar.xlsx topilmadi. Avval 2_guruhlarni_moslash.bat ni ishga tushiring.")
    try:
        wb = openpyxl.load_workbook(yol, data_only=True)
    except PermissionError:
        raise Xato("guruhlar.xlsx ochiq turibdi. Uni yoping va qayta ishga tushiring.")
    if MOSLIK_VARAQ not in wb.sheetnames:
        raise Xato(f"guruhlar.xlsx da '{MOSLIK_VARAQ}' varag'i yo'q. 2_guruhlarni_moslash.bat ni qayta ishga tushiring.")
    nom_id, nomlar = {}, {}
    if PAPKA_VARAQ in wb.sheetnames:
        ws2 = wb[PAPKA_VARAQ]
        for r in range(2, ws2.max_row + 1):
            nom, gid = ws2.cell(r, 1).value, ws2.cell(r, 2).value
            if bosh_katakmi(nom) or gid is None:
                continue
            try:
                gid = int(gid)
            except (TypeError, ValueError):
                continue
            nom_id.setdefault(str(nom).strip(), gid)
            nomlar[gid] = str(nom).strip()
    ws = wb[MOSLIK_VARAQ]
    moslik, xatolar = {}, []
    for r in range(2, ws.max_row + 1):
        f, g = ws.cell(r, 1).value, ws.cell(r, 2).value
        if bosh_katakmi(f):
            continue
        f = str(f).strip()
        moslik.setdefault(f, [])
        if bosh_katakmi(g):
            continue
        g = str(g).strip()
        gid = nom_id.get(g)
        if gid is None and re.fullmatch(r"-?\d+", g):
            gid = int(g)
        if gid is None:
            xatolar.append(f"guruhlar.xlsx: '{f}' uchun yozilgan '{g}' guruhi ro'yxatda yo'q — ro'yxatdan tanlang.")
            continue
        if gid not in moslik[f]:
            moslik[f].append(gid)
    egasi = {}
    for f, ids in moslik.items():
        for gid in ids:
            egasi.setdefault(gid, []).append(f)
    for gid, fl in egasi.items():
        if len(fl) > 1:
            xatolar.append(f"'{nomlar.get(gid, gid)}' guruhi bir nechta filialga tanlangan: {', '.join(fl)}. "
                           "Har biriga o'sha guruh soni yoziladi — tekshiring.")
    return moslik, nomlar, xatolar


# ------------------------------------------------------------------- rasmlar

def rasmmi(xabar):
    """Xabarda rasm bormi (oddiy rasm yoki fayl ko'rinishidagi rasm; stiker/gif/video emas)."""
    if getattr(xabar, "photo", None) is not None:
        return True
    hujjat = getattr(xabar, "document", None)
    if hujjat is None:
        return False
    if getattr(xabar, "sticker", None) is not None or getattr(xabar, "gif", None) is not None:
        return False
    mime = getattr(hujjat, "mime_type", "") or ""
    return mime.startswith("image/") and mime not in ("image/gif",)


class Tanigich:
    """Rasmdagi matnni o'qiydi (RapidOCR)."""

    def __init__(self):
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

    def _oqi(self, rasm):
        import numpy as np
        r = self.ocr(np.array(rasm)[:, :, ::-1])
        txts = list(getattr(r, "txts", None) or ())
        boxes = getattr(r, "boxes", None)
        if boxes is None or len(boxes) != len(txts):
            boxes = [None] * len(txts)
        return txts, boxes

    def _tepa_kesma(self, rasm):
        """Rasmning eng tepasidagi tasmani (telefon holat qatori) kattalashtirib o'qiydi."""
        w, h = rasm.size
        kesma = rasm.crop((0, 0, w, max(1, int(h * TEPA_ULUSH))))
        kesma = kesma.resize((kesma.width * 2, kesma.height * 2))
        txts, _ = self._oqi(kesma)
        return " ".join(txts)

    def tahlil(self, rasm_baytlari, faqat_tepa=False):
        """
        Qaytaradi: {"t": butun matn, "y": tepadagi (holat qatoridagi) matn, "w": eni, "h": bo'yi}
        yoki buzilgan rasm uchun {"x": 1}. faqat_tepa=True: faqat "y", "w", "h" (eski kesh uchun).
        """
        from PIL import Image
        try:
            rasm = Image.open(io.BytesIO(rasm_baytlari))
            rasm.load()
            rasm = rasm.convert("RGB")
        except Exception:
            return {"x": 1, "t": "", "y": "", "w": 0, "h": 0}
        w, h = rasm.size
        if faqat_tepa:
            return {"y": self._tepa_kesma(rasm)[:300], "w": w, "h": h}
        txts, boxes = self._oqi(rasm)
        tepa = [t for b, t in zip(boxes, txts) if b is not None and float(min(p[1] for p in b)) < h * TEPA_ULUSH]
        y = " ".join(tepa)
        if not soat_bormi(y):  # mayda yozuv o'qilmay qolgan bo'lsa, tepani kattalashtirib qayta o'qiymiz
            y = (y + " " + self._tepa_kesma(rasm)).strip()
        return {"t": " ".join(txts)[:3000], "y": y[:300], "w": w, "h": h}


class Kesh:
    """O'qilgan rasmlar natijasi: qayta ishga tushganda rasmlar qayta yuklanmaydi."""

    def __init__(self, yol=None):
        self.yol = yol = yol or KESH_FAYL
        self.d = {}
        if os.path.exists(yol):
            try:
                with open(yol, encoding="utf-8") as f:
                    self.d = json.load(f)
            except Exception:
                self.d = {}
        self.ozgardi = 0

    def ol(self, k):
        v = self.d.get(k)
        return v if isinstance(v, dict) else None

    def qoy(self, k, v):
        self.d[k] = v
        self.ozgardi += 1
        if self.ozgardi >= 50:
            self.saqla()

    def saqla(self):
        if self.ozgardi:
            tmp = self.yol + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.d, f, ensure_ascii=False)
            os.replace(tmp, self.yol)
            self.ozgardi = 0


def xabar_havola(guruh_entity, xabar_id):
    username = getattr(guruh_entity, "username", None)
    if username:
        return f"https://t.me/{username}/{xabar_id}"
    if type(guruh_entity).__name__ == "Channel":
        return f"https://t.me/c/{guruh_entity.id}/{xabar_id}"
    return ""


async def guruhni_sanash(xabarlar_oqimi, kunlar, s, tahlil, kesh, guruh_id, yuklab_ol,
                         yozuvlar=None, parallel=3):
    """
    xabarlar_oqimi: yangi xabardan eskisiga qarab keladigan async iterator
    kunlar: sanash kerak bo'lgan kunlar to'plami (Toshkent sanasi)
    tahlil: async funksiya(baytlar) -> info (OCR natijasi) yoki None (rejim=hammasi bo'lsa ishlatilmaydi)
    yuklab_ol: async funksiya(xabar) -> rasm baytlari yoki None (yuklanmadi)
    yozuvlar: ro'yxat berilsa, har bir rasm haqida ma'lumot qo'shiladi (tekshirish uchun)
    Qaytaradi: (sanalgan {kun: son}, barcha_rasmlar {kun: son}, chala_kunlar set)
    """
    natija = {k: 0 for k in kunlar}
    hamma = {k: 0 for k in kunlar}
    chala = set()
    if not kunlar:
        return natija, hamma, chala
    eng_erta, _ = kun_oraligi(min(kunlar))
    semafor = asyncio.Semaphore(parallel)
    vazifalar = []
    holat = {"oqildi": 0}

    def qayd(x, kun, info, mos, sabab):
        if mos:
            natija[kun] += 1
        if yozuvlar is not None:
            yozuvlar.append({"xabar": x, "kun": kun, "mos": mos, "sabab": sabab, "info": info or {}})

    async def ishlov(x, kun, kalit, eski=None):
        async with semafor:
            baytlar = await yuklab_ol(x)
            if not baytlar:
                chala.add(kun)
                qayd(x, kun, None, False, "yuklanmadi")
                return
            try:
                if eski is not None:  # eski keshda faqat tepadagi matn yetishmaydi
                    info = dict(eski, **await tahlil(baytlar, faqat_tepa=True))
                else:
                    info = await tahlil(baytlar)
            except Exception as e:
                print(f"    (rasmni o'qib bo'lmadi: {e.__class__.__name__})")
                chala.add(kun)
                qayd(x, kun, None, False, "o'qilmadi")
                return
        kesh.qoy(kalit, info)
        mos, sabab = rasm_baho(info, s)
        qayd(x, kun, info, mos, sabab)
        holat["oqildi"] += 1
        if holat["oqildi"] % 25 == 0:
            print(f"    ... {holat['oqildi']} ta yangi rasm o'qildi")

    try:
        async for x in xabarlar_oqimi:
            vaqt = x.date if x.date.tzinfo else x.date.replace(tzinfo=dt.timezone.utc)
            if vaqt < eng_erta:
                break
            kun = toshkent_kuni(vaqt)
            if kun not in natija or not rasmmi(x):
                continue
            hamma[kun] += 1
            if s["rejim"] == "hammasi":
                qayd(x, kun, None, True, "rejim=hammasi")
                continue
            kalit = f"{guruh_id}:{x.id}"
            info = kesh.ol(kalit)
            if tepa_kerakmi(info, s):
                vazifalar.append(asyncio.ensure_future(ishlov(x, kun, kalit, eski=info)))
            elif info is not None:
                mos, sabab = rasm_baho(info, s)
                qayd(x, kun, info, mos, sabab)
            else:
                vazifalar.append(asyncio.ensure_future(ishlov(x, kun, kalit)))
        if vazifalar:
            await asyncio.gather(*vazifalar)
    except BaseException:
        for v in vazifalar:
            v.cancel()
        raise
    return natija, hamma, chala


# ---------------------------------------------------------------- Telegram

# Dastur faqat o'qishi uchun: o'zgartiradigan so'rovlar umuman yuborilmaydi.
_TAQIQLANGAN = re.compile(
    r"^(Send|Delete|Edit|Forward|Read|Report|Join|Leave|Block|Unblock|Set|Save|Update|Toggle|Invite|"
    r"Import|Add|Create|Install|Mark|Hide|Pin|Unpin|Clear|Accept|Decline|Start|Migrate|Reorder|Upload|"
    r"Reset|Change|Register|Unregister|Kick|Ban|Approve|Vote|Fave|Discard|Confirm|Bump)")


def sorov_ruxsatmi(sorov):
    """Telegram so'rovi xavfsizmi (faqat o'qish yoki kirish)."""
    if isinstance(sorov, (list, tuple)):
        return all(sorov_ruxsatmi(x) for x in sorov)
    modul = type(sorov).__module__.rsplit(".", 1)[-1]
    if modul in ("auth", "updates", "help", "upload") and not type(sorov).__name__.startswith("Save"):
        return True
    return not _TAQIQLANGAN.match(type(sorov).__name__)


def _mijoz_sinfi():
    from telethon import TelegramClient

    class FaqatOqiydiganMijoz(TelegramClient):
        async def __call__(self, request, ordered=False, flood_sleep_threshold=None):
            if not sorov_ruxsatmi(request):
                raise Xato(f"Xavfsizlik: '{type(request).__name__}' so'rovi to'xtatildi — dastur Telegramda faqat o'qiydi.")
            return await super().__call__(request, ordered=ordered, flood_sleep_threshold=flood_sleep_threshold)

    return FaqatOqiydiganMijoz


def _kod_qayerga(sent_type):
    """Telegram kodni qayerga yuborganini oddiy so'z bilan aytadi."""
    turi = type(sent_type).__name__
    if turi == "SentCodeTypeApp":
        return ("Kod Telegram ILOVASIGA yuborildi (SMS emas!).\n"
                "  Telefoningiz yoki kompyuteringizdagi Telegramda ko'k belgili 'Telegram' nomli chatni oching —\n"
                "  kod o'sha yerda bo'ladi.")
    if turi in ("SentCodeTypeSms", "SentCodeTypeFirebaseSms", "SentCodeTypeSmsWord", "SentCodeTypeSmsPhrase"):
        return "Kod SMS orqali telefoningizga yuborildi."
    if turi in ("SentCodeTypeCall", "SentCodeTypeFlashCall", "SentCodeTypeMissedCall"):
        return "Telegram telefoningizga qo'ng'iroq qiladi. Kod qo'ng'iroq qilgan raqamning oxirgi raqamlari yoki ovozli xabarda."
    if turi == "SentCodeTypeEmailCode":
        naqsh = getattr(sent_type, "email_pattern", "") or ""
        return f"Kod elektron pochtangizga yuborildi {naqsh}".strip()
    if turi == "SentCodeTypeFragmentSms":
        return "Kod Fragment orqali yuborildi (raqamingiz Fragment'da olingan)."
    if turi == "SentCodeTypeSetUpEmailRequired":
        return "Telegram avval pochta ulashni talab qilyapti. Bu holda QR kod bilan kiring."
    return f"Kod yuborildi ({turi})."


def _keyingi_usul(next_type):
    turi = type(next_type).__name__ if next_type is not None else ""
    if "Sms" in turi:
        return "SMS"
    if "Call" in turi:
        return "qo'ng'iroq"
    return ""


def _rpc_xabar(e):
    return f"{e.__class__.__name__}: {getattr(e, 'message', '') or e}"


def _kutish_daqiqa(e):
    sek = getattr(e, "seconds", 0) or 0
    if sek >= 3600:
        return f"{sek // 3600} soat {sek % 3600 // 60} daqiqa"
    return f"{max(1, round(sek / 60))} daqiqa"


async def _parol_bilan(client):
    from telethon import errors, functions
    print("\nAkkauntingizda ikki bosqichli himoya (bulutli parol) yoqilgan.")
    try:
        p = await client(functions.account.GetPasswordRequest())
        if getattr(p, "hint", None):
            print(f"Parol eslatmasi: {p.hint}")
    except Exception:
        pass
    for _ in range(3):
        parol = getpass.getpass("Bulutli parolingizni yozing (yozganda ekranda ko'rinmaydi) va Enter bosing: ")
        if not parol:
            continue
        try:
            await client.sign_in(password=parol)
            return
        except errors.PasswordHashInvalidError:
            print("Parol noto'g'ri, qayta yozing.")
        except errors.FloodWaitError as e:
            raise Xato(f"Telegram ko'p urinish uchun {_kutish_daqiqa(e)} kutishni so'radi. Keyinroq urinib ko'ring.")
    raise Xato("Parol 3 marta noto'g'ri yozildi. Dasturni qayta ishga tushiring.")


def _qr_html(url=None, xabar=None):
    if url is not None:
        import qrcode
        q = qrcode.QRCode(border=3, box_size=10)
        q.add_data(url)
        q.make(fit=True)
        buf = io.BytesIO()
        q.make_image().save(buf, format="PNG")
        b64 = base64.b64encode(buf.getvalue()).decode()
        ichi = (f'<img src="data:image/png;base64,{b64}" width="360" height="360" alt="QR">'
                "<p>Telefoningizda: <b>Telegram → Sozlamalar (Настройки) → Qurilmalar (Устройства) → "
                "Kompyuterni ulash (Подключить устройство)</b> ni bosing va kamerani shu kodga tuting.</p>"
                "<p style='color:#777'>Kod har ~30 soniyada o'zi yangilanadi, sahifa ham o'zi yangilanadi.</p>")
        yangilash = '<meta http-equiv="refresh" content="2">'
    else:
        ichi = f"<h3>{xabar}</h3><p>Bu oynani yopishingiz mumkin.</p>"
        yangilash = ""
    return ("<!DOCTYPE html><html><head><meta charset='utf-8'>" + yangilash +
            "<title>Telegramga kirish</title></head>"
            "<body style='font-family:Segoe UI,Arial,sans-serif;text-align:center;margin-top:30px'>"
            "<h2>Targibot: Telegramga QR kod bilan kirish</h2>" + ichi + "</body></html>")


def _html_yoz(matn):
    tmp = QR_HTML + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(matn)
    os.replace(tmp, QR_HTML)


def _brauzerda_och(yol):
    try:
        if hasattr(os, "startfile"):
            os.startfile(yol)
        else:
            import webbrowser
            webbrowser.open("file://" + yol)
    except Exception:
        pass


def _qr_konsolga(url):
    try:
        import qrcode
        q = qrcode.QRCode(border=2)
        q.add_data(url)
        q.make(fit=True)
        q.print_ascii(invert=True)
    except Exception:
        pass


async def _qr_bilan_kirish(client, jami_soniya=300):
    """
    QR kod bilan kirish. Token o'zi ~30 soniyada eskiradi, shuning uchun muddati tugashidan oldin
    yangilaymiz. Telefon skanerlagach Telegram UpdateLoginToken yuboradi; u kelmay qolsa ham
    keyingi yangilashda ExportLoginToken "kirildi" deb javob beradi — ikki yo'l bilan tekshiriladi.
    """
    from telethon import errors, events, functions, types
    try:
        import qrcode  # noqa: F401
    except ImportError:
        raise Xato("QR kod uchun 'qrcode' kutubxonasi yo'q. 0_ornatish.bat ni qayta ishga tushiring.")

    signal = asyncio.Event()

    async def ushlagich(_update):
        signal.set()

    client.add_event_handler(ushlagich, events.Raw(types.UpdateLoginToken))
    sorov = functions.auth.ExportLoginTokenRequest(client.api_id, client.api_hash, [])
    oxiri = asyncio.get_running_loop().time() + jami_soniya
    birinchi = True
    print("\nQR kod brauzerda ochiladi (qr_kod.html). Ochilmasa, papkadagi qr_kod.html faylini oching.")
    try:
        while True:
            try:
                javob = await client(sorov)
                if isinstance(javob, types.auth.LoginTokenMigrateTo):
                    await client._switch_dc(javob.dc_id)
                    javob = await client(functions.auth.ImportLoginTokenRequest(javob.token))
            except errors.SessionPasswordNeededError:
                _html_yoz(_qr_html(xabar="QR kod qabul qilindi. Endi dastur oynasida bulutli parolni yozing."))
                await _parol_bilan(client)
                return
            except (errors.ApiIdInvalidError, errors.ApiIdPublishedFloodError):
                raise Xato("sozlamalar.ini dagi api_id yoki api_hash noto'g'ri. my.telegram.org dan qayta ko'chiring.")
            except errors.FloodWaitError as e:
                raise Xato(f"Telegram ko'p urinish uchun {_kutish_daqiqa(e)} kutishni so'radi. Keyinroq urinib ko'ring.")
            except errors.AuthTokenExpiredError:
                print("QR kod eskirib qolgan ekan, yangisi chiqarilmoqda...")
                continue
            except errors.RPCError as e:
                raise Xato(f"QR kod bilan kirishda Telegram xatosi: {_rpc_xabar(e)}")

            if isinstance(javob, types.auth.LoginTokenSuccess):
                user = javob.authorization.user
                await client._on_login(user)
                _html_yoz(_qr_html(xabar="✅ Kirildi!"))
                return
            if not isinstance(javob, types.auth.LoginToken):
                raise Xato(f"QR kod bilan kirishda kutilmagan javob: {type(javob).__name__}")

            qoldi = oxiri - asyncio.get_running_loop().time()
            if qoldi <= 0:
                _html_yoz(_qr_html(xabar="Vaqt tugadi. Dasturni qayta ishga tushiring."))
                raise Xato("QR kod 5 daqiqa ichida skanerlanmadi. Dasturni qayta ishga tushiring.")
            url = "tg://login?token=" + base64.urlsafe_b64encode(javob.token).decode().rstrip("=")
            _html_yoz(_qr_html(url=url))
            if birinchi:
                _brauzerda_och(QR_HTML)
                print("Agar QR kod brauzerda ko'rinmasa, mana shu yerdan ham skanerlasa bo'ladi:")
                _qr_konsolga(url)
                print("Telefoningizda: Telegram > Sozlamalar (Настройки) > Qurilmalar (Устройства) >")
                print("  'Kompyuterni ulash' (Подключить устройство) ni bosing va QR kodga tuting.")
                print("Kutilyapti (5 daqiqagacha)...")
                birinchi = False
            muddat = javob.expires
            if muddat.tzinfo is None:
                muddat = muddat.replace(tzinfo=dt.timezone.utc)
            kutish = (muddat - dt.datetime.now(dt.timezone.utc)).total_seconds() - 3
            kutish = max(3.0, min(kutish, 30.0, qoldi))
            signal.clear()
            try:
                await asyncio.wait_for(signal.wait(), timeout=kutish)
            except asyncio.TimeoutError:
                pass  # keyingi aylanishda yangi QR kod yoki "kirildi" javobi olinadi
    finally:
        client.remove_event_handler(ushlagich)


def telefon_normal(matn):
    raqam = re.sub(r"\D", "", matn or "")
    if len(raqam) == 9:  # 90 123 45 67 -> +998 90 123 45 67
        raqam = "998" + raqam
    return "+" + raqam if raqam else ""


async def _kod_bilan_kirish(client):
    from telethon import errors, functions
    telefon = telefon_normal(input("Telegram telefon raqamingiz (+998901234567): "))
    if len(telefon) < 8:
        raise Xato("Telefon raqami noto'g'ri. +998901234567 ko'rinishida yozing.")
    try:
        sent = await client.send_code_request(telefon)
    except errors.FloodWaitError as e:
        raise Xato(f"Telegram ko'p urinish bo'lgani uchun kod yuborishni {_kutish_daqiqa(e)}ga to'xtatdi.\n"
                   "Hozir QR kod bilan kiring (dasturni qayta ishga tushirib, 1 ni tanlang).")
    except errors.PhoneNumberInvalidError:
        raise Xato("Telefon raqami noto'g'ri. +998901234567 ko'rinishida yozing.")
    except errors.PhoneNumberBannedError:
        raise Xato("Telegram bu raqamni bloklagan.")
    except (errors.ApiIdInvalidError, errors.ApiIdPublishedFloodError):
        raise Xato("sozlamalar.ini dagi api_id yoki api_hash noto'g'ri. my.telegram.org dan qayta ko'chiring.")
    except errors.RPCError as e:
        raise Xato(f"Telegram kod yubormadi ({_rpc_xabar(e)}). QR kod bilan kirib ko'ring.")

    def tushuntir(sent):
        print()
        print(_kod_qayerga(sent.type))
        keyingi = _keyingi_usul(getattr(sent, "next_type", None))
        if keyingi:
            print(f"  Kod kelmasa, 'q' yozib Enter bosing — {keyingi} orqali qayta yuboriladi.")

    tushuntir(sent)
    urinish = 0
    while urinish < 5:
        kod = input("Kodni yozing (kelmasa: 'q' — qayta yuborish, bo'sh Enter — QR kod bilan kirish): ").strip()
        if not kod:
            print("QR kod bilan kirishga o'tamiz.")
            await _qr_bilan_kirish(client)
            return
        if kod.lower() in ("q", "к", "qayta"):
            try:
                sent = await client(functions.auth.ResendCodeRequest(telefon, sent.phone_code_hash))
                tushuntir(sent)
            except errors.SendCodeUnavailableError:
                print("Telegram boshqa usul bilan kod yubora olmaydi. Bo'sh Enter bosib QR kod bilan kiring.")
            except errors.FloodWaitError as e:
                print(f"Telegram {_kutish_daqiqa(e)} kutishni so'radi. Bo'sh Enter bosib QR kod bilan kiring.")
            except errors.RPCError as e:
                print(f"Qayta yuborib bo'lmadi ({_rpc_xabar(e)}). Bo'sh Enter bosib QR kod bilan kiring.")
            continue
        kod = re.sub(r"\D", "", kod)
        urinish += 1
        try:
            await client.sign_in(telefon, kod, phone_code_hash=sent.phone_code_hash)
            return
        except errors.PhoneCodeInvalidError:
            print("Kod noto'g'ri, qayta yozing.")
        except errors.PhoneCodeEmptyError:
            print("Kod bo'sh. Raqamlarni yozing.")
        except errors.PhoneCodeExpiredError:
            print("Kod eskirdi. 'q' yozib yangisini so'rang yoki bo'sh Enter bosib QR kod bilan kiring.")
        except errors.SessionPasswordNeededError:
            await _parol_bilan(client)
            return
        except errors.PhoneNumberUnoccupiedError:
            raise Xato("Bu raqamda Telegram akkaunt yo'q. Raqamni tekshiring.")
        except errors.FloodWaitError as e:
            raise Xato(f"Telegram ko'p urinish uchun {_kutish_daqiqa(e)} kutishni so'radi. Keyinroq yoki QR kod bilan kiring.")
        except errors.RPCError as e:
            raise Xato(f"Kirishda Telegram xatosi: {_rpc_xabar(e)}. QR kod bilan kirib ko'ring.")
    raise Xato("Kod 5 marta noto'g'ri yozildi. Dasturni qayta ishga tushiring.")


async def telegram_ulanish(s):
    try:
        from telethon import errors
    except ImportError:
        raise Xato("telethon o'rnatilmagan. Avval 0_ornatish.bat ni ishga tushiring.")
    if not s["api_id"] or not s["api_hash"]:
        raise Xato("sozlamalar.ini da api_id va api_hash yozilmagan (QOLLANMA.txt, 3-qadam).")
    if not s["api_id"].isdigit():
        raise Xato("sozlamalar.ini dagi api_id faqat raqamlardan iborat bo'lishi kerak (masalan 1234567).")
    if not re.fullmatch(r"[0-9a-fA-F]{32}", s["api_hash"]):
        raise Xato("sozlamalar.ini dagi api_hash noto'g'ri ko'rinadi: u 32 ta harf-raqamdan iborat bo'ladi.\n"
                   "my.telegram.org dan bo'sh joysiz qayta ko'chiring.")
    Mijoz = _mijoz_sinfi()
    try:
        client = Mijoz(SESSIYA, int(s["api_id"]), s["api_hash"],
                       device_model="Targibot sanash (kompyuter)", system_version="Windows",
                       app_version="2.0", connection_retries=3, retry_delay=2, timeout=20)
    except Exception as e:
        if "locked" in str(e).lower():
            raise Xato("Dastur boshqa oynada ham ochiq turibdi. Boshqa oynalarni yopib, qayta urinib ko'ring.")
        raise
    client.flood_sleep_threshold = 0  # kirishda kutish bo'lsa, jim turmasdan darhol aytamiz
    print("Telegramga ulanilmoqda...")
    try:
        await client.connect()
    except Exception as e:
        raise Xato(f"Telegramga ulanib bo'lmadi ({e.__class__.__name__}). Internetni tekshiring.\n"
                   "VPN yoki proxy yoqilgan bo'lsa, o'chirib/yoqib ko'ring.")
    try:
        try:
            avtorizatsiya = await client.is_user_authorized()
        except errors.AuthKeyDuplicatedError:
            raise Xato("Sessiya fayli buzilgan (boshqa joyda ham ishlatilgan). Papkadagi sessiya.session faylini\n"
                       "o'chirib, dasturni qayta ishga tushiring va qaytadan kiring.")
        if not avtorizatsiya:
            print()
            print("Telegramga kirish kerak (faqat birinchi marta).")
            print("  1 - QR kod bilan (telefondagi Telegram bilan skanerlaysiz) — TAVSIYA ETILADI")
            print("  2 - telefon raqam va kod bilan")
            tanlov = input("1 yoki 2 ni yozib, Enter bosing: ").strip()
            if tanlov == "2":
                await _kod_bilan_kirish(client)
            else:
                await _qr_bilan_kirish(client)
            if not await client.is_user_authorized():
                raise Xato("Telegramga kirish yakunlanmadi. Dasturni qayta ishga tushiring.")
            men = await client.get_me()
            print(f"\nKirildi: {getattr(men, 'first_name', '') or ''} {getattr(men, 'last_name', '') or ''}".rstrip())
            print("Keyingi safar dastur o'zi kiradi (sessiya.session fayli orqali).")
    except BaseException:
        await client.disconnect()
        raise
    client.flood_sleep_threshold = 120
    return client


def _sarlavha_matni(title):
    if title is None:
        return ""
    return getattr(title, "text", title) if not isinstance(title, str) else title


async def papkalar_royxati(client):
    from telethon import functions, types
    javob = await client(functions.messages.GetDialogFiltersRequest())
    filtrlar = getattr(javob, "filters", javob)
    return [f for f in filtrlar if isinstance(f, (types.DialogFilter, types.DialogFilterChatlist))]


def papka_top(papkalar, nom):
    """Papkani nomidan topadi (katta-kichik harf, apostrof, emoji, kirill/lotin farqi hisobga olinmaydi)."""
    kerak = normal_nom(nom)
    for f in papkalar:
        if _sarlavha_matni(f.title).strip().casefold() == nom.strip().casefold():
            return f
    for f in papkalar:
        if kerak and normal_nom(_sarlavha_matni(f.title)) == kerak:
            return f
    return None


def _guruh_turi(entity):
    nom = type(entity).__name__
    if nom in ("Chat", "ChatForbidden"):
        return "guruh"
    if nom in ("Channel", "ChannelForbidden"):
        return "guruh" if getattr(entity, "megagroup", False) or getattr(entity, "gigagroup", False) else "kanal"
    return None


async def papka_guruhlari(client, papka_nomi):
    """
    "Targ'ibot" papkasidagi guruhlar: [Guruh]. Papka topilmasa yoki bo'sh bo'lsa — Xato.
    """
    from telethon import utils
    papkalar = await papkalar_royxati(client)
    f = papka_top(papkalar, papka_nomi)
    if f is None:
        bor = [_sarlavha_matni(p.title) for p in papkalar]
        royxat = ", ".join(f"'{b}'" for b in bor) if bor else "(birorta ham papka yo'q)"
        raise Xato(f"Telegramda '{papka_nomi}' nomli papka (chat folder) topilmadi.\n"
                   f"Sizdagi papkalar: {royxat}\n"
                   "Telegramda shu nomli papka oching (Sozlamalar > Chat papkalari) yoki sozlamalar.ini dagi\n"
                   "'papka =' qatoriga papkangiz nomini aynan yozing.")
    chiqarilgan = {utils.get_peer_id(p) for p in getattr(f, "exclude_peers", []) or []}
    peerlar = list(f.pinned_peers or []) + list(f.include_peers or [])
    natija, korilgan, tashlandi = [], set(), []

    async def qosh(entity):
        turi = _guruh_turi(entity)
        if turi is None:
            tashlandi.append(utils.get_display_name(entity) or str(getattr(entity, "id", "?")))
            return
        migrated = getattr(entity, "migrated_to", None)
        if migrated is not None:  # oddiy guruh supergruppaga aylangan
            try:
                entity = await client.get_entity(migrated)
                turi = _guruh_turi(entity) or turi
            except Exception:
                pass
        pid = utils.get_peer_id(entity)
        if pid in korilgan or pid in chiqarilgan:
            return
        korilgan.add(pid)
        natija.append(Guruh(pid, (getattr(entity, "title", None) or "(nomsiz)").strip(), turi, entity))

    for p in peerlar:
        try:
            entity = await client.get_entity(p)
        except Exception as e:
            tashlandi.append(f"(ochib bo'lmadi: {e.__class__.__name__})")
            continue
        await qosh(entity)

    # Papka "Barcha guruhlar"/"Barcha kanallar" turkumi bilan tuzilgan bo'lsa
    if getattr(f, "groups", False) or getattr(f, "broadcasts", False):
        async for d in client.iter_dialogs(archived=None if not getattr(f, "exclude_archived", False) else False):
            if getattr(f, "exclude_archived", False) and getattr(d, "archived", False):
                continue
            if (getattr(f, "groups", False) and d.is_group) or \
               (getattr(f, "broadcasts", False) and d.is_channel and not d.is_group):
                await qosh(d.entity)

    if not natija:
        qoshimcha = f"\n(Papkada guruh bo'lmagan chatlar bor: {', '.join(tashlandi[:5])})" if tashlandi else ""
        raise Xato(f"'{_sarlavha_matni(f.title)}' papkasi bo'sh — unda birorta ham guruh yo'q.\n"
                   "Telegramda kerakli guruhlarni shu papkaga qo'shing va qayta ishga tushiring." + qoshimcha)
    return natija, tashlandi


# ------------------------------------------------------------------ buyruqlar

async def buyruq_kirish(s):
    client = await telegram_ulanish(s)
    try:
        men = await client.get_me()
        print(f"\nTelegramga kirilgan: {getattr(men, 'first_name', '') or ''} (+{getattr(men, 'phone', '') or ''})")
        papkalar = await papkalar_royxati(client)
        print("Telegramdagi papkalaringiz: " + (", ".join(f"'{_sarlavha_matni(p.title)}'" for p in papkalar) or "(yo'q)"))
        guruhlar, tashlandi = await papka_guruhlari(client, s["papka"])
    finally:
        await client.disconnect()
    print(f"\n'{s['papka']}' papkasida {len(guruhlar)} ta guruh bor:")
    for g in sorted(guruhlar, key=lambda x: x.nom.lower()):
        print(f"  - {g.nom}" + (" (kanal)" if g.turi == "kanal" else ""))
    if tashlandi:
        print(f"Guruh bo'lmagani uchun hisobga olinmaydi: {', '.join(tashlandi)}")
    print("\nHammasi joyida. Endi 2_guruhlarni_moslash.bat ni ishga tushiring.")


async def buyruq_guruhlar(s):
    jadval = Jadval(s["excel"], s["varaq"])
    filiallar = [f for _, f, _ in jadval.qatorlar]
    plus = [f for _, f, b in jadval.qatorlar if b]
    if not plus:
        raise Xato("Jadvalda 'Targ'ibot guruhlari' ustunida '+' qo'yilgan birorta filial yo'q.")
    eski = None
    if os.path.exists(GURUHLAR_FAYL):
        if excel_ochiqmi(GURUHLAR_FAYL):
            raise Xato("guruhlar.xlsx ochiq turibdi. Uni yoping va qayta ishga tushiring.")
        try:
            eski, _, _ = guruhlar_fayl_oqish(GURUHLAR_FAYL)
        except Xato:
            raise
        except Exception:
            eski = None
    client = await telegram_ulanish(s)
    try:
        print(f"'{s['papka']}' papkasidagi guruhlar olinmoqda...")
        guruhlar, tashlandi = await papka_guruhlari(client, s["papka"])
    finally:
        await client.disconnect()
    print(f"Papkada {len(guruhlar)} ta guruh topildi. Jadvalda '+' belgili {len(plus)} ta filial bor.")
    moslik, moslanmagan = guruhlar_fayl_yoz(GURUHLAR_FAYL, filiallar, plus, guruhlar, eski)
    topilmadi = [f for f in plus if not moslik.get(f)]
    nomlar = korinadigan_nomlar(guruhlar)
    print()
    print("Tayyor: guruhlar.xlsx yaratildi.")
    print(f"  {len(plus) - len(topilmadi)} ta filialga guruh topildi.")
    if topilmadi:
        print(f"  {len(topilmadi)} ta filialga guruh TOPILMADI: " + ", ".join(topilmadi))
    if moslanmagan:
        print(f"  Papkada bor, lekin hech bir filialga moslanmagan {len(moslanmagan)} ta guruh:")
        for g in moslanmagan:
            print(f"    - {nomlar[g.id]}")
    if tashlandi:
        print(f"  Papkadagi guruh bo'lmagan chatlar (hisobga olinmaydi): {', '.join(tashlandi)}")
    print()
    print("guruhlar.xlsx ni oching va har bir filial yonidagi guruhni tekshiring.")
    print("Noto'g'ri bo'lsa, B katakni bosing — o'ng tomonda strelka chiqadi, ro'yxatdan to'g'risini tanlang.")
    print(f"'{PAPKA_VARAQ}' varag'ida qaysi guruh hech kimga moslanmagani qizil bilan ko'rinadi.")


def _moslikni_tekshir(moslik, nomlar, xatolar, guruhlar, jadval):
    """Sanashdan oldin: tanlangan guruhlar papkada bormi, moslanmagan guruhlar."""
    papka_id = {g.id: g for g in guruhlar}
    ogoh = list(xatolar)
    yaroqli = {}
    jadval_filiallar = {f for _, f, _ in jadval.qatorlar}
    for f, ids in moslik.items():
        if f not in jadval_filiallar:
            ogoh.append(f"guruhlar.xlsx dagi '{f}' filiali jadvalda topilmadi (nomi o'zgarganmi?).")
            continue
        yoq = [gid for gid in ids if gid not in papka_id]
        if yoq:
            ogoh.append(f"{f}: tanlangan '{', '.join(str(nomlar.get(g, g)) for g in yoq)}' guruhi "
                        f"papkada yo'q — bu filial sanalmadi. Guruhni papkaga qo'shing yoki guruhlar.xlsx ni tuzating.")
            continue
        if ids:
            yaroqli[f] = ids
    ishlatilgan = {gid for ids in moslik.values() for gid in ids}
    moslanmagan = [g for g in guruhlar if g.id not in ishlatilgan]
    return yaroqli, moslanmagan, ogoh, papka_id


async def sanab_chiqish(client, s, kataklar, moslik, papka_id, filial_tayyor=None, yozuvlar=None):
    """
    kataklar: [(qator, filial, kun)]
    Qaytaradi: natija {(qator, kun): son}, hamma {(qator, kun): barcha rasmlar}, ogohlantirishlar
    """
    tanigich = Tanigich() if s["rejim"] == "imkon" else None
    ocr_ishchi = concurrent.futures.ThreadPoolExecutor(max_workers=1)
    loop = asyncio.get_running_loop()
    kesh = Kesh()
    ogoh, natija, hamma_natija = [], {}, {}

    async def tahlil(baytlar, faqat_tepa=False):
        return await loop.run_in_executor(ocr_ishchi, tanigich.tahlil, baytlar, faqat_tepa)

    try:
        filial_kunlar = {}
        for qator, filial, kun in kataklar:
            filial_kunlar.setdefault((qator, filial), set()).add(kun)
        jami = len(filial_kunlar)
        for i, ((qator, filial), kunlar) in enumerate(filial_kunlar.items(), 1):
            print(f"[{i}/{jami}] {filial}: {len(kunlar)} kun")
            yigindi = {k: 0 for k in kunlar}
            barcha = {k: 0 for k in kunlar}
            chala_hammasi = set()
            for gid in moslik[filial]:
                g = papka_id[gid]
                oxiri = kun_oraligi(max(kunlar))[1]

                async def yuklab_ol(x, ent=g.entity):
                    for urinish in range(2):
                        try:
                            return await client.download_media(x, file=bytes)
                        except Exception as e:
                            if urinish == 0 and "FileReference" in type(e).__name__:
                                try:
                                    x = await client.get_messages(ent, ids=x.id) or x
                                    continue
                                except Exception:
                                    pass
                            print(f"    (rasm yuklanmadi: {e.__class__.__name__})")
                            return None

                yoz_g = [] if yozuvlar is not None else None
                son, hamma, chala = await guruhni_sanash(
                    client.iter_messages(g.entity, offset_date=oxiri), kunlar, s, tahlil, kesh, gid,
                    yuklab_ol, yoz_g)
                if yoz_g is not None:
                    for y in yoz_g:
                        y["filial"], y["guruh"] = filial, g
                    yozuvlar.extend(yoz_g)
                for k in kunlar:
                    yigindi[k] += son[k]
                    barcha[k] += hamma[k]
                chala_hammasi |= chala
                kesh.saqla()
            for k in sorted(chala_hammasi):
                ogoh.append(f"{filial}, {sana_matn(k)}: ba'zi rasmlar yuklanmadi — bu kun yozilmadi, keyingi safar qayta sanaladi.")
            qism = {(qator, k): v for k, v in yigindi.items() if k not in chala_hammasi}
            natija.update(qism)
            hamma_natija.update({(qator, k): v for k, v in barcha.items()})
            if filial_tayyor and qism:
                filial_tayyor(filial, qism)
            print("    " + ", ".join(f"{k.day:02d}.{k.month:02d}: {v}" for k, v in sorted(yigindi.items())))
    finally:
        kesh.saqla()
        ocr_ishchi.shutdown(wait=False)
    return natija, hamma_natija, ogoh


async def buyruq_sanash(s, bugun=None):
    if not os.path.exists(s["excel"]):
        raise Xato(f"Excel fayl topilmadi: {s['excel']}")
    if excel_ochiqmi(s["excel"]):
        raise Xato("Targibot.xlsx Excelda ochiq turibdi. Uni yoping va dasturni qayta ishga tushiring.")
    jadval = Jadval(s["excel"], s["varaq"])
    zaxira = jadval.zaxira()
    print(f"Jadval zaxirasi saqlandi: zaxira\\{os.path.basename(zaxira)}")
    moslik, nomlar, xatolar = guruhlar_fayl_oqish(GURUHLAR_FAYL)
    yozilganlar = Yozilganlar()
    tugash = oxirgi_kun(s, bugun)
    qoshildi = jadval.sanalarni_qosh(kunlar_oraligi(s["boshlanish"], s["tugash"]))
    if qoshildi:
        jadval.saqlash()
        print(f"Jadvalga {len(qoshildi)} ta yangi sana ustuni qo'shildi "
              f"({sana_matn(min(qoshildi))} - {sana_matn(max(qoshildi))}).")

    client = await telegram_ulanish(s)
    try:
        print(f"'{s['papka']}' papkasidagi guruhlar olinmoqda...")
        guruhlar, _ = await papka_guruhlari(client, s["papka"])
        moslik, moslanmagan, ogoh, papka_id = _moslikni_tekshir(moslik, nomlar, xatolar, guruhlar, jadval)
        kataklar, guruhsiz = kerakli_kataklar(jadval, s, moslik, yozilganlar, bugun=bugun)
        for g in guruhsiz:
            ogoh.append(f"{g}: guruhlar.xlsx da guruh tanlanmagan — yozilmadi.")
        if not kataklar:
            print(f"Sanash kerak bo'lgan bo'sh katak yo'q ({sana_matn(tugash)} gacha hammasi to'ldirilgan).")
            natija = {}
        else:
            print(f"{sana_matn(tugash)} gacha {len(kataklar)} ta katak sanaladi. Rejim: {s['rejim']}.")

            def filial_tayyor(filial, qism):
                for (qator, kun), son in qism.items():
                    jadval.yoz(qator, kun, son)
                    yozilganlar.belgila(filial, kun, son)
                jadval.saqlash()
                yozilganlar.saqla()

            natija, _, ogoh2 = await sanab_chiqish(client, s, kataklar, moslik, papka_id, filial_tayyor)
            ogoh += ogoh2
    finally:
        await client.disconnect()
    print()
    print(f"Tayyor: {len(natija)} ta katak Excelga yozildi.")
    if moslanmagan:
        print(f"\n'{s['papka']}' papkasida bor, lekin hech bir filialga moslanmagan guruhlar (sanalmadi):")
        for g in moslanmagan:
            print(f"  - {g.nom}")
    if ogoh:
        print("\nDiqqat:")
        for o in ogoh:
            print(" - " + o)


async def buyruq_tekshirish(s, bugun=None, faqat_kunlar=None):
    jadval = Jadval(s["excel"], s["varaq"])
    moslik, nomlar, xatolar = guruhlar_fayl_oqish(GURUHLAR_FAYL)
    if os.path.exists(TEKSHIRUV_FAYL) and excel_ochiqmi(TEKSHIRUV_FAYL):
        raise Xato("tekshiruv.xlsx ochiq turibdi. Uni yoping va qayta ishga tushiring.")
    client = await telegram_ulanish(s)
    try:
        guruhlar, _ = await papka_guruhlari(client, s["papka"])
        moslik, _, ogoh, papka_id = _moslikni_tekshir(moslik, nomlar, xatolar, guruhlar, jadval)
        kataklar, _ = kerakli_kataklar(jadval, s, moslik, Yozilganlar(), rejim="tekshirish",
                                       bugun=bugun, faqat_kunlar=faqat_kunlar)
        if not kataklar:
            print("Qo'lda yozilgan katak topilmadi, tekshiradigan narsa yo'q.")
            print("(Tekshirish uchun jadvalda bir-ikki kunni o'zingiz sanab yozing va qayta ishga tushiring.)")
            return
        print(f"Siz yozgan {len(kataklar)} ta katak qayta sanaladi (Targibot.xlsx o'zgarmaydi).")
        yozuvlar = []
        natija, hamma, ogoh2 = await sanab_chiqish(client, s, kataklar, moslik, papka_id, yozuvlar=yozuvlar)
        ogoh += ogoh2
    finally:
        await client.disconnect()
    teng, jami = tekshiruv_yoz(jadval, kataklar, natija, hamma, yozuvlar)
    print(f"\nTayyor: tekshiruv.xlsx ni oching. Aynan bir xil chiqqan kataklar: {teng} / {jami}.")
    for o in ogoh:
        print(" - " + o)


def _son(v):
    try:
        f = float(v)
        return int(f) if f == int(f) else f
    except (TypeError, ValueError):
        return None


def _solishtirish_jadvali(ws, jadval, kataklar, natija, hamma):
    """
    Targibot jadvali ko'rinishida: filiallar chapda pastga, sanalar tepada.
    Har bir sana ostida ikki ustun: "Siz" (qo'lda sanagan) va "Dastur".
    Farq bor kataklar sariq. Qaytaradi: (bir xil chiqqanlar, jami solishtirilgan).
    """
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Side

    sariq = PatternFill("solid", fgColor="FFEB9C")
    sarlavha_rang = PatternFill("solid", fgColor="DDEBF7")
    ingichka = Side(style="thin", color="BFBFBF")
    chegara = Border(left=ingichka, right=ingichka, top=ingichka, bottom=ingichka)
    markaz = Alignment(horizontal="center", vertical="center")
    qalin = Font(bold=True)

    tekshirilgan = {(q, k) for q, _, k in kataklar if (q, k) in natija}
    kunlar = sorted({k for _, k in tekshirilgan})
    qatorlar = [(q, f) for q, f, _ in jadval.qatorlar if any((q, k) in tekshirilgan for k in kunlar)]

    ws.cell(1, 1, "№")
    ws.cell(1, 2, "Filial nomi")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    ws.merge_cells(start_row=1, start_column=2, end_row=2, end_column=2)
    for i, kun in enumerate(kunlar + ["Jami"]):
        c = 3 + 2 * i
        bosh = ws.cell(1, c, dt.datetime(kun.year, kun.month, kun.day) if kun != "Jami" else "Jami")
        bosh.number_format = "dd.mm.yyyy"
        ws.merge_cells(start_row=1, start_column=c, end_row=1, end_column=c + 1)
        ws.cell(2, c, "Siz")
        ws.cell(2, c + 1, "Dastur")
        ws.column_dimensions[get_column_letter(c)].width = 6
        ws.column_dimensions[get_column_letter(c + 1)].width = 8
    oxirgi_ustun = 4 + 2 * len(kunlar)
    for r in (1, 2):
        for c in range(1, oxirgi_ustun + 1):
            k = ws.cell(r, c)
            k.font, k.fill, k.alignment, k.border = qalin, sarlavha_rang, markaz, chegara
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 22

    teng = jami = 0
    kun_jami = {k: [0, 0] for k in kunlar}
    for n, (q, filial) in enumerate(qatorlar, 1):
        r = n + 2
        ws.cell(r, 1, n)
        ws.cell(r, 2, filial)
        siz_j = d_j = 0
        for i, kun in enumerate(kunlar):
            c = 3 + 2 * i
            if (q, kun) not in tekshirilgan:
                continue
            siz = _son(jadval.qiymat(q, kun))
            d = natija[(q, kun)]
            k_siz = ws.cell(r, c, siz if siz is not None else jadval.qiymat(q, kun))
            k_d = ws.cell(r, c + 1, d)
            hammasi = hamma.get((q, kun))
            if hammasi is not None:
                k_d.comment = Comment(f"Guruhdagi barcha rasmlar: {hammasi}", "Targibot")
            jami += 1
            if siz == d:
                teng += 1
            else:
                k_siz.fill = k_d.fill = sariq
            siz_j += siz or 0
            d_j += d
            kun_jami[kun][0] += siz or 0
            kun_jami[kun][1] += d
        c = 3 + 2 * len(kunlar)
        ws.cell(r, c, siz_j)
        ws.cell(r, c + 1, d_j)
        if siz_j != d_j:
            ws.cell(r, c).fill = ws.cell(r, c + 1).fill = sariq
        for cc in range(1, oxirgi_ustun + 1):
            ws.cell(r, cc).border = chegara
            if cc >= 3:
                ws.cell(r, cc).alignment = markaz
        ws.cell(r, c).font = ws.cell(r, c + 1).font = qalin

    r = len(qatorlar) + 3
    ws.cell(r, 2, "Jami")
    for i, kun in enumerate(kunlar):
        ws.cell(r, 3 + 2 * i, kun_jami[kun][0])
        ws.cell(r, 4 + 2 * i, kun_jami[kun][1])
    ws.cell(r, 3 + 2 * len(kunlar), sum(v[0] for v in kun_jami.values()))
    ws.cell(r, 4 + 2 * len(kunlar), sum(v[1] for v in kun_jami.values()))
    for cc in range(1, oxirgi_ustun + 1):
        k = ws.cell(r, cc)
        k.font, k.border, k.fill = qalin, chegara, sarlavha_rang
        if cc >= 3:
            k.alignment = markaz
    ws.cell(r + 2, 2, f"Aynan bir xil chiqqan kataklar: {teng} / {jami}. "
                      "Sariq — farq bor. Dastur ustunidagi katakka sichqonchani olib borsangiz, "
                      "guruhdagi barcha rasmlar soni ko'rinadi.")
    ws.freeze_panes = "C3"
    return teng, jami


def tekshiruv_yoz(jadval, kataklar, natija, hamma, yozuvlar, yol=None):
    yol = yol or TEKSHIRUV_FAYL
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Solishtirish"
    teng, jami = _solishtirish_jadvali(ws, jadval, kataklar, natija, hamma)

    ws2 = wb.create_sheet("Har bir rasm")
    ws2.append(["Filial", "Guruh", "Sana", "Vaqt (Toshkent)", "Sanaldimi", "Sabab", "O'lchami",
                "Telegramda ochish", "Rasmdagi yozuv (OCR)"])
    for y in sorted(yozuvlar, key=lambda y: (y["filial"], y["xabar"].date)):
        x, info = y["xabar"], y["info"]
        vaqt = x.date if x.date.tzinfo else x.date.replace(tzinfo=dt.timezone.utc)
        havola = xabar_havola(y["guruh"].entity, x.id)
        olcham = f"{info.get('w')}x{info.get('h')}" if info.get("w") else ""
        ws2.append([y["filial"], y["guruh"].nom, sana_matn(y["kun"]), vaqt.astimezone(TOSHKENT).strftime("%H:%M"),
                    "HA" if y["mos"] else "yo'q", y["sabab"], olcham, havola, (info.get("t") or "")[:300]])
        if havola:
            c = ws2.cell(ws2.max_row, 8)
            c.hyperlink = havola
            c.font = Font(color="0563C1", underline="single")
    for col, w in zip("ABCDEFGHI", (18, 30, 12, 10, 10, 24, 11, 32, 80)):
        ws2.column_dimensions[col].width = w
    for c in ws2[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    ws2.freeze_panes = "A2"
    atomik_saqlash(wb, yol)
    return teng, jami


# --------------------------------------------------------------------- asosiy

def _konsol_sozlash():
    for oqim in (sys.stdout, sys.stderr):
        try:
            oqim.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    logging.basicConfig(level=logging.ERROR, format="%(message)s")
    logging.getLogger("telethon").setLevel(logging.ERROR)


def main(argv):
    _konsol_sozlash()
    buyruqlar = {"kirish": buyruq_kirish, "guruhlar": buyruq_guruhlar, "sanash": buyruq_sanash,
                 "tekshirish": buyruq_tekshirish}
    if len(argv) < 2 or argv[1] not in buyruqlar:
        print(__doc__)
        return 1
    try:
        s = sozlamalarni_oqish()
        if argv[1] == "tekshirish" and len(argv) > 2:
            kunlar = {sana_oqish(a) for a in argv[2:]}
            asyncio.run(buyruq_tekshirish(s, faqat_kunlar=kunlar))
        else:
            asyncio.run(buyruqlar[argv[1]](s))
        return 0
    except Xato as e:
        print("\nXATO: " + str(e))
        return 2
    except KeyboardInterrupt:
        print("\nTo'xtatildi.")
        return 3
    except Exception:
        matn = traceback.format_exc()
        try:
            with open(XATO_LOG, "a", encoding="utf-8") as f:
                f.write(f"\n===== {dt.datetime.now():%Y-%m-%d %H:%M:%S} =====\n{matn}")
        except OSError:
            pass
        print("\nKUTILMAGAN XATO yuz berdi:")
        print(matn.strip().splitlines()[-1])
        print("Batafsil ma'lumot xato.log fayliga yozildi. Shu faylni dasturchiga yuboring.")
        return 4


if __name__ == "__main__":
    sys.exit(main(sys.argv))
