# -*- coding: utf-8 -*-
"""Telegramsiz testlar: python -m pytest tests"""
import asyncio
import datetime as dt
import os
import sys
import types as pytypes

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import sanash  # noqa: E402

S = {
    "rejim": "imkon", "belgilar": ["IMKON", "yangi yil simfoniyasi", "73 240 04 40", "xEKQGgDwnidiZWMy"], "min_nisbat": 0,
    "boshlanish": dt.date(2026, 12, 1), "tugash": dt.date(2026, 12, 31),
    "ustiga_yozish": False, "dastur_qayta": False, "bugun_ham": False,
}


def jadval_yarat(yol):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Лист1"
    ws.append(["№", "Filial nomi", "Targ'ibot guruhlari"] + [46357 + i for i in range(17)])
    for c in range(4, 21):
        ws.cell(1, c).number_format = "dd.mm"
    ws.append([1, "Шаҳрихон", "+"] + [None] * 17)
    ws.append([2, "Риштон", "+"] + [None] * 17)
    ws.append([3, "Андижон", None] + [None] * 17)
    ws.append([4, "Қўқон", "+"] + [None] * 17)
    ws.cell(2, 4).value = 7     # Шаҳрихон 1-dekabr qo'lda yozilgan
    ws.cell(3, 5).value = 0     # Риштон 2-dekabr qo'lda yozilgan 0
    wb.save(yol)


# ------------------------------------------------------------------ Excel

def test_jadval_sanalar_va_ustunlar(tmp_path):
    yol = str(tmp_path / "Targibot.xlsx")
    jadval_yarat(yol)
    j = sanash.Jadval(yol, "Лист1")
    assert [f for _, f, b in j.qatorlar if b] == ["Шаҳрихон", "Риштон", "Қўқон"]
    assert min(j.sana_col) == dt.date(2026, 12, 1) and max(j.sana_col) == dt.date(2026, 12, 17)
    q = j.sanalarni_qosh(sanash.kunlar_oraligi(S["boshlanish"], S["tugash"]))
    assert len(q) == 14
    j.saqlash()
    wb = openpyxl.load_workbook(yol)
    ws = wb["Лист1"]
    # 18-dekabr ustuni = U (21), 31-dekabr = AH (34), qiymati Excel sanasi
    assert ws.cell(1, 21).number_format == "dd.mm"
    assert sanash.katak_sana(ws.cell(1, 34).value) == dt.date(2026, 12, 31)
    j2 = sanash.Jadval(yol)
    assert len(j2.sana_col) == 31


def test_excel_sana_raqami():
    assert sanash.katak_sana(46357) == dt.date(2026, 12, 1)
    assert sanash.katak_sana(46373) == dt.date(2026, 12, 17)


def test_kerakli_kataklar_qolda_yozilganga_tegmaydi(tmp_path):
    yol = str(tmp_path / "Targibot.xlsx")
    jadval_yarat(yol)
    j = sanash.Jadval(yol)
    yoz = sanash.Yozilganlar(str(tmp_path / "y.json"))
    moslik = {"Шаҳрихон": [1], "Риштон": [2]}
    bugun = dt.date(2026, 12, 4)  # 1-3 dekabr sanaladi
    k, guruhsiz = sanash.kerakli_kataklar(j, S, moslik, yoz, bugun=bugun)
    assert guruhsiz == ["Қўқон"]
    assert (2, "Шаҳрихон", dt.date(2026, 12, 1)) not in k
    assert (3, "Риштон", dt.date(2026, 12, 2)) not in k
    assert len(k) == 4
    assert all(kun <= dt.date(2026, 12, 3) for _, _, kun in k)
    # tekshirish: faqat qo'lda yozilganlar; dastur yozgani hisobga olinmaydi
    yoz.belgila("Шаҳрихон", dt.date(2026, 12, 1), 7)
    t, _ = sanash.kerakli_kataklar(j, S, moslik, yoz, rejim="tekshirish", bugun=bugun)
    assert t == [(3, "Риштон", dt.date(2026, 12, 2))]
    # qolda_yozilganni_ozgartirish = ha
    k2, _ = sanash.kerakli_kataklar(j, dict(S, ustiga_yozish=True), moslik, yoz, bugun=bugun)
    assert (3, "Риштон", dt.date(2026, 12, 2)) in k2
    assert (2, "Шаҳрихон", dt.date(2026, 12, 1)) not in k2  # dastur yozgani
    k3, _ = sanash.kerakli_kataklar(j, dict(S, dastur_qayta=True), moslik, yoz, bugun=bugun)
    assert (2, "Шаҳрихон", dt.date(2026, 12, 1)) in k3


def test_zaxira(tmp_path):
    yol = str(tmp_path / "Targibot.xlsx")
    jadval_yarat(yol)
    j = sanash.Jadval(yol)
    z = j.zaxira()
    assert os.path.exists(z) and "zaxira" in z


# --------------------------------------------------------------- moslash

def test_moslik_taklif():
    filiallar = ["Шаҳрихон", "Риштон", "Андижон", "Андижон 2", "Қўқон"]
    guruhlar = [("Shahrixon IMKON targ'ibot", 1), ("Rishton reklama", 2), ("Andijon 2 filial", 3),
                ("Qo'qon targ'ibot", 4), ("Oila chati", 5)]
    t = sanash.moslik_taklif(filiallar, guruhlar)
    assert t["Шаҳрихон"][0][2] == 1
    assert t["Риштон"][0][2] == 2
    assert t["Андижон 2"][0][2] == 3
    assert t["Андижон"] == []
    assert t["Қўқон"][0][2] == 4


def test_guruhlar_fayl(tmp_path):
    yol = str(tmp_path / "guruhlar.xlsx")
    G = sanash.Guruh
    guruhlar = [G(-1001, "Shahrixon targ'ibot", "guruh", None), G(-1002, "Rishton", "guruh", None),
                G(-1003, "Boshqa guruh", "guruh", None)]
    filiallar = ["Шаҳрихон", "Риштон", "Андижон"]
    moslik, moslanmagan = sanash.guruhlar_fayl_yoz(yol, filiallar, ["Шаҳрихон", "Риштон"], guruhlar)
    assert moslik == {"Шаҳрихон": [-1001], "Риштон": [-1002]}
    assert [g.id for g in moslanmagan] == [-1003]
    m, nomlar, xatolar = sanash.guruhlar_fayl_oqish(yol)
    assert m == {"Шаҳрихон": [-1001], "Риштон": [-1002]} and not xatolar
    # foydalanuvchi Риштон ni "Boshqa guruh" ga o'zgartiradi
    wb = openpyxl.load_workbook(yol)
    wb["Moslik"]["B3"] = "Boshqa guruh"
    wb.save(yol)
    eski, _, _ = sanash.guruhlar_fayl_oqish(yol)
    # guruh nomi Telegramda o'zgardi — tanlov ID bo'yicha saqlanadi
    guruhlar2 = [G(-1001, "Shahrixon targ'ibot", "guruh", None), G(-1002, "Rishton", "guruh", None),
                 G(-1003, "Rishton YANGI", "guruh", None)]
    moslik2, moslanmagan2 = sanash.guruhlar_fayl_yoz(yol, filiallar, ["Шаҳрихон", "Риштон"], guruhlar2, eski)
    assert moslik2["Риштон"] == [-1003]
    assert [g.id for g in moslanmagan2] == [-1002]


# ---------------------------------------------------------------- belgilar

@pytest.mark.parametrize("matn,kutilgan", [
    ("12:45 IMKON savdo markazi", True),
    ("Imkon savdo markazida chegirma", True),
    ("IMK0N", True),
    ("Yangi yil\nsimfoniyasi!", True),
    ("YANGI YIL SIMFONIYASI", True),
    ("Tel: +998 73 240-04-40", True),
    ("Batafsil ma'lumot uchun https://t.me/+xEKQGgDwnidiZWMy 10:21", True),
    ("https://t.me/+boshqaHavola123", False),
    ("Yangi imkoniyatlar sizni kutmoqda", False),
    ("Bugun ob-havo yaxshi 12:30 87%", False),
    ("", False),
])
def test_belgi(matn, kutilgan):
    assert sanash.belgi_bormi(matn, S["belgilar"]) is kutilgan


def test_rasm_baho_nisbat():
    info = {"t": "IMKON", "w": 1000, "h": 1000}
    assert sanash.rasm_baho(info, S)[0] is True
    assert sanash.rasm_baho(info, dict(S, min_nisbat=1.5))[0] is False
    assert sanash.rasm_baho({"t": "IMKON", "w": 600, "h": 1300}, dict(S, min_nisbat=1.5))[0] is True


# ---------------------------------------------------------------- sanash

class Xabar:
    def __init__(self, id, vaqt, photo=True):
        self.id = id
        self.date = vaqt
        self.photo = object() if photo else None
        self.document = None


async def _oqim(xabarlar):
    for x in xabarlar:
        yield x


def test_guruhni_sanash_toshkent_vaqti(tmp_path):
    utc = dt.timezone.utc
    xabarlar = [  # yangisidan eskisiga
        Xabar(6, dt.datetime(2026, 12, 2, 19, 5, tzinfo=utc)),   # Toshkentda 3-dekabr 00:05 -> sanalmaydi
        Xabar(5, dt.datetime(2026, 12, 2, 18, 55, tzinfo=utc)),  # 2-dekabr 23:55
        Xabar(4, dt.datetime(2026, 12, 2, 10, 0, tzinfo=utc), photo=False),
        Xabar(3, dt.datetime(2026, 12, 1, 8, 0, tzinfo=utc)),    # boshqa rasm
        Xabar(2, dt.datetime(2026, 11, 30, 19, 30, tzinfo=utc)),  # Toshkentda 1-dekabr 00:30
        Xabar(1, dt.datetime(2026, 11, 30, 18, 30, tzinfo=utc)),  # 30-noyabr -> to'xtaydi
    ]
    matnlar = {6: "IMKON", 5: "IMKON", 3: "kitob rasmi", 2: "73 240 04 40", 1: "IMKON"}
    kesh = sanash.Kesh(str(tmp_path / "k.json"))
    yuklandi = []

    async def yuklab_ol(x):
        yuklandi.append(x.id)
        return str(x.id).encode()

    async def tahlil(b):
        return {"t": matnlar[int(b)], "w": 600, "h": 1300}

    kunlar = {dt.date(2026, 12, 1), dt.date(2026, 12, 2)}
    yozuv = []
    son, hamma, chala = asyncio.run(sanash.guruhni_sanash(_oqim(xabarlar), kunlar, S, tahlil, kesh, 99,
                                                          yuklab_ol, yozuv))
    assert son == {dt.date(2026, 12, 1): 1, dt.date(2026, 12, 2): 1}
    assert hamma == {dt.date(2026, 12, 1): 2, dt.date(2026, 12, 2): 1}
    assert not chala and sorted(yuklandi) == [2, 3, 5]
    assert len(yozuv) == 3
    # ikkinchi marta: hammasi keshdan, hech narsa yuklanmaydi
    yuklandi.clear()
    son2, _, _ = asyncio.run(sanash.guruhni_sanash(_oqim(xabarlar), kunlar, S, tahlil, kesh, 99, yuklab_ol))
    assert son2 == son and yuklandi == []


def test_yuklanmagan_kun_yozilmaydi(tmp_path):
    x = [Xabar(1, dt.datetime(2026, 12, 1, 8, 0, tzinfo=dt.timezone.utc))]

    async def yuklab_ol(_):
        return None

    async def tahlil(_):
        raise AssertionError

    kun = dt.date(2026, 12, 1)
    son, hamma, chala = asyncio.run(sanash.guruhni_sanash(_oqim(x), {kun}, S, tahlil,
                                                          sanash.Kesh(str(tmp_path / "k.json")), 1, yuklab_ol))
    assert chala == {kun}


# ----------------------------------------------------------------- Telegram

def test_faqat_oqish():
    from telethon.tl import functions as F
    assert not sanash.sorov_ruxsatmi(F.messages.SendMessageRequest(peer=None, message="x"))
    assert not sanash.sorov_ruxsatmi(F.messages.ReadHistoryRequest(peer=None, max_id=0))
    assert not sanash.sorov_ruxsatmi(F.messages.DeleteMessagesRequest(id=[1]))
    assert not sanash.sorov_ruxsatmi(F.channels.LeaveChannelRequest(channel=None))
    assert not sanash.sorov_ruxsatmi(F.upload.SaveFilePartRequest(file_id=1, file_part=0, bytes=b""))
    assert sanash.sorov_ruxsatmi(F.messages.GetHistoryRequest(peer=None, offset_id=0, offset_date=None,
                                                              add_offset=0, limit=1, max_id=0, min_id=0, hash=0))
    assert sanash.sorov_ruxsatmi(F.messages.GetDialogFiltersRequest())
    assert sanash.sorov_ruxsatmi(F.auth.SendCodeRequest("+1", 1, "h", None))
    assert sanash.sorov_ruxsatmi(F.upload.GetFileRequest(location=None, offset=0, limit=1))


def _papka(nom, **kw):
    from telethon.tl import types as T
    return T.DialogFilter(id=2, title=T.TextWithEntities(nom, []), pinned_peers=kw.get("pinned", []),
                          include_peers=kw.get("include", []), exclude_peers=[], groups=kw.get("groups"))


def test_papka_top():
    p = [_papka("Ish"), _papka("Targ‘ibot 📢")]
    assert sanash.papka_top(p, "Targ'ibot") is p[1]
    assert sanash.papka_top(p, "targibot") is p[1]
    assert sanash.papka_top(p, "Тарғибот") is p[1]
    assert sanash.papka_top(p, "Reklama") is None


class SoxtaMijoz:
    """Telegram o'rniga: papkalar va QR kirish uchun."""

    def __init__(self, javoblar=None, entities=None, papkalar=None):
        self.javoblar = list(javoblar or [])
        self.entities = entities or {}
        self.papkalar = papkalar or []
        self.api_id, self.api_hash = 1, "x"
        self.handlers = []
        self.kirdi = None
        self.dc = None
        self.parol = None

    def add_event_handler(self, h, ev):
        self.handlers.append(h)

    def remove_event_handler(self, h):
        self.handlers.remove(h)

    async def __call__(self, so):
        from telethon.tl import types as T
        nom = type(so).__name__
        if nom == "GetDialogFiltersRequest":
            return T.messages.DialogFilters(filters=[T.DialogFilterDefault()] + self.papkalar)
        j = self.javoblar.pop(0)
        if isinstance(j, Exception):
            raise j
        if callable(j):
            return j(so)
        return j

    async def get_entity(self, p):
        return self.entities[p.channel_id if hasattr(p, "channel_id") else p.chat_id]

    async def _switch_dc(self, dc):
        self.dc = dc

    async def _on_login(self, user):
        self.kirdi = user

    async def sign_in(self, password=None):
        self.parol = password


def _token(soniya=30):
    from telethon.tl import types as T
    return T.auth.LoginToken(expires=dt.datetime.now(dt.timezone.utc) + dt.timedelta(seconds=soniya), token=b"abc")


def _muvaffaqiyat():
    from telethon.tl import types as T
    u = T.User(id=5, first_name="Test")
    return T.auth.LoginTokenSuccess(authorization=T.auth.Authorization(user=u))


@pytest.fixture
def qr_muhit(tmp_path, monkeypatch):
    monkeypatch.setattr(sanash, "QR_HTML", str(tmp_path / "qr.html"))
    monkeypatch.setattr(sanash, "_brauzerda_och", lambda y: None)
    return tmp_path


def test_qr_yangilanadi_va_kiradi(qr_muhit):
    # 1-token tezda eskiradi -> yangisi so'raladi -> keyingi so'rovda "kirildi"
    m = SoxtaMijoz([_token(4), _token(4), _muvaffaqiyat()])
    asyncio.run(sanash._qr_bilan_kirish(m, jami_soniya=60))
    assert m.kirdi.first_name == "Test"
    assert "Kirildi" in open(sanash.QR_HTML, encoding="utf-8").read()


def test_qr_update_bilan_tez_kiradi(qr_muhit):
    m = SoxtaMijoz([_token(60), _muvaffaqiyat()])

    async def ish():
        async def skaner():
            await asyncio.sleep(0.3)
            for h in list(m.handlers):
                await h(None)
        t = asyncio.ensure_future(skaner())
        bosh = asyncio.get_running_loop().time()
        await sanash._qr_bilan_kirish(m, jami_soniya=60)
        await t
        return asyncio.get_running_loop().time() - bosh

    assert asyncio.run(ish()) < 5
    assert m.kirdi is not None and m.handlers == []


def test_qr_boshqa_dc_va_parol(qr_muhit, monkeypatch):
    from telethon import errors
    from telethon.tl import types as T
    migr = T.auth.LoginTokenMigrateTo(dc_id=4, token=b"t")
    m = SoxtaMijoz([migr, _muvaffaqiyat()])
    asyncio.run(sanash._qr_bilan_kirish(m, jami_soniya=10))
    assert m.dc == 4 and m.kirdi is not None

    m2 = SoxtaMijoz([errors.SessionPasswordNeededError(request=None), Exception("GetPassword yo'q")])
    monkeypatch.setattr(sanash.getpass, "getpass", lambda _: "maxfiy")
    asyncio.run(sanash._qr_bilan_kirish(m2, jami_soniya=10))
    assert m2.parol == "maxfiy"


def test_qr_vaqt_tugaydi(qr_muhit):
    m = SoxtaMijoz([_token(4)] * 10)
    with pytest.raises(sanash.Xato):
        asyncio.run(sanash._qr_bilan_kirish(m, jami_soniya=0.5))


def test_papka_guruhlari():
    from telethon.tl import types as T
    ch = T.Channel(id=111, title="Shahrixon targ'ibot", photo=T.ChatPhotoEmpty(), date=None, megagroup=True,
                   access_hash=1)
    chat = T.Chat(id=222, title="Rishton", photo=T.ChatPhotoEmpty(), participants_count=3, date=None, version=1)
    user = T.User(id=333, first_name="Bot")
    p = _papka("Targ'ibot", include=[T.InputPeerChannel(111, 1), T.InputPeerChat(222),
                                      T.InputPeerChannel(111, 1)])
    p.include_peers.append(pytypes.SimpleNamespace(chat_id=333))
    m = SoxtaMijoz(entities={111: ch, 222: chat, 333: user}, papkalar=[p])
    g, tashlandi = asyncio.run(sanash.papka_guruhlari(m, "targ'ibot"))
    assert [(x.id, x.nom) for x in g] == [(-1000000000111, "Shahrixon targ'ibot"), (-222, "Rishton")]
    assert tashlandi == ["Bot"]
    with pytest.raises(sanash.Xato, match="topilmadi"):
        asyncio.run(sanash.papka_guruhlari(m, "Reklama"))
    bosh = SoxtaMijoz(papkalar=[_papka("Targ'ibot")])
    with pytest.raises(sanash.Xato, match="bo'sh"):
        asyncio.run(sanash.papka_guruhlari(bosh, "Targ'ibot"))


# ------------------------------------------------------- to'liq sanash oqimi

def test_buyruq_sanash_toliq(tmp_path, monkeypatch):
    yol = str(tmp_path / "Targibot.xlsx")
    jadval_yarat(yol)
    for nom in ("GURUHLAR_FAYL", "KESH_FAYL", "YOZILGANLAR_FAYL"):
        monkeypatch.setattr(sanash, nom, str(tmp_path / os.path.basename(getattr(sanash, nom))))
    G = sanash.Guruh
    ent = pytypes.SimpleNamespace(id=1, title="g")
    guruhlar = [G(-1001, "Shahrixon targ'ibot", "guruh", ent), G(-1002, "Rishton", "guruh", ent),
                G(-1003, "Qo'qon", "guruh", ent), G(-1009, "Begona", "guruh", ent)]
    sanash.guruhlar_fayl_yoz(sanash.GURUHLAR_FAYL, ["Шаҳрихон", "Риштон", "Андижон", "Қўқон"],
                             ["Шаҳрихон", "Риштон", "Қўқон"], guruhlar)

    utc = dt.timezone.utc

    class Mijoz:
        async def disconnect(self):
            pass

        def iter_messages(self, entity, offset_date=None):
            x = [Xabar(i, dt.datetime(2026, 12, 3, 6, i, tzinfo=utc)) for i in range(3)] + \
                [Xabar(10, dt.datetime(2026, 12, 1, 6, 0, tzinfo=utc))] + \
                [Xabar(11, dt.datetime(2026, 11, 20, 6, 0, tzinfo=utc))]
            return _oqim([m for m in x if m.date < offset_date])

        async def download_media(self, x, file=None):
            return b"IMKON" if x.id != 1 else b"boshqa"

    async def ulan(_):
        return Mijoz()

    async def papka(_c, _n):
        return guruhlar, []

    class Tan:
        def tahlil(self, b, faqat_tepa=False):
            return {"t": b.decode(), "y": "12:00 67%", "w": 600, "h": 1300}

    monkeypatch.setattr(sanash, "telegram_ulanish", ulan)
    monkeypatch.setattr(sanash, "papka_guruhlari", papka)
    monkeypatch.setattr(sanash, "Tanigich", Tan)
    s = dict(S, excel=yol, varaq="Лист1", papka="Targ'ibot", faqat_screenshot=True)
    asyncio.run(sanash.buyruq_sanash(s, bugun=dt.date(2026, 12, 4)))
    ws = openpyxl.load_workbook(yol)["Лист1"]
    assert [ws.cell(2, c).value for c in (4, 5, 6)] == [7, 0, 2]   # 7 qo'lda yozilgan, o'zgarmadi
    assert [ws.cell(3, c).value for c in (4, 5, 6)] == [1, 0, 2]   # 0 qo'lda yozilgan, o'zgarmadi
    assert [ws.cell(4, c).value for c in (4, 5, 6)] == [None] * 3  # Андижон ("+" yo'q)
    assert [ws.cell(5, c).value for c in (4, 5, 6, 7)] == [1, 0, 2, None]  # 4-dekabr hali sanalmaydi
    assert ws.max_column == 34
    assert os.listdir(tmp_path / "zaxira")

    # tekshirish rejimi: qo'lda yozilgan 7 va 0 ni solishtiradi
    monkeypatch.setattr(sanash, "TEKSHIRUV_FAYL", str(tmp_path / "tekshiruv.xlsx"))
    asyncio.run(sanash.buyruq_tekshirish(s, bugun=dt.date(2026, 12, 4)))
    t = openpyxl.load_workbook(str(tmp_path / "tekshiruv.xlsx"))
    ws = t["Solishtirish"]
    # filiallar chapda pastga, sanalar tepada; har sana ostida "Siz" | "Dastur"
    assert ws["B1"].value == "Filial nomi"
    assert sanash.katak_sana(ws["C1"].value) == dt.date(2026, 12, 1)
    assert sanash.katak_sana(ws["E1"].value) == dt.date(2026, 12, 2)
    assert (ws["C2"].value, ws["D2"].value) == ("Siz", "Dastur")
    qatorlar = [r for r in ws.iter_rows(min_row=3, max_row=5, values_only=True)]
    assert qatorlar[0][:8] == (1, "Шаҳрихон", 7, 1, None, None, 7, 1)
    assert qatorlar[1][:8] == (2, "Риштон", None, None, 0, 0, 0, 0)
    assert qatorlar[2][1] == "Jami" and qatorlar[2][6:8] == (7, 1)
    assert ws["C3"].fill.fgColor.rgb.endswith("FFEB9C")  # farq bor -> sariq
    assert ws["E4"].fill.fgColor.rgb != ws["C3"].fill.fgColor.rgb
    assert t["Har bir rasm"].max_row == 2


# ------------------------------------------------------- screenshot yoki flayer

def test_soat_bormi():
    assert sanash.soat_bormi("15:30回 4G 67") == "15:30"
    assert sanash.soat_bormi("10:21$ Q 55%") == "10:21"
    assert sanash.soat_bormi("9.05 LTE") == "9.05"
    assert sanash.soat_bormi("IMKON 31 - dekabr 30%") is None
    assert sanash.soat_bormi("25:70") is None


def test_faqat_screenshot():
    s = dict(S, faqat_screenshot=True)
    screenshot = {"t": "YANGI YIL SIMFONIYASI IMKON", "y": "15:30 4G 67", "w": 591, "h": 1280}
    flayer = {"t": "YANGI YIL SIMFONIYASI IMKON", "y": "IMKON SAVDO", "w": 960, "h": 1280}
    assert sanash.rasm_baho(screenshot, s) == (True, "topildi: IMKON; tepada soat 15:30")
    mos, sabab = sanash.rasm_baho(flayer, s)
    assert mos is False and "flayer" in sabab
    assert sanash.rasm_baho(flayer, S)[0] is True  # faqat_screenshot = yoq
    assert sanash.tepa_kerakmi({"t": "IMKON", "w": 1, "h": 2}, s)
    assert not sanash.tepa_kerakmi(screenshot, s)
    assert not sanash.tepa_kerakmi({"t": "IMKON", "w": 1, "h": 2}, S)


def test_eski_kesh_tepasi_oqiladi(tmp_path):
    """Eski keshda tepadagi matn yo'q: rasm qayta yuklanib, faqat tepasi o'qiladi."""
    s = dict(S, faqat_screenshot=True)
    kun = dt.date(2026, 12, 1)
    x = [Xabar(1, dt.datetime(2026, 12, 1, 8, 0, tzinfo=dt.timezone.utc)),
         Xabar(2, dt.datetime(2026, 12, 1, 7, 0, tzinfo=dt.timezone.utc))]
    kesh = sanash.Kesh(str(tmp_path / "k.json"))
    kesh.d = {"7:1": {"t": "IMKON", "w": 600, "h": 1300}, "7:2": {"t": "IMKON", "w": 900, "h": 1200}}
    chaqiruv = []

    async def yuklab_ol(m):
        return str(m.id).encode()

    async def tahlil(b, faqat_tepa=False):
        chaqiruv.append((int(b), faqat_tepa))
        return {"y": "15:30 67%" if b == b"1" else "IMKON SAVDO MARKAZI", "w": 600, "h": 1300}

    son, hamma, _ = asyncio.run(sanash.guruhni_sanash(_oqim(x), {kun}, s, tahlil, kesh, 7, yuklab_ol))
    assert son == {kun: 1} and hamma == {kun: 2}
    assert sorted(chaqiruv) == [(1, True), (2, True)]
    assert kesh.d["7:1"]["t"] == "IMKON" and kesh.d["7:1"]["y"].startswith("15:30")
    chaqiruv.clear()
    asyncio.run(sanash.guruhni_sanash(_oqim(x), {kun}, s, tahlil, kesh, 7, yuklab_ol))
    assert chaqiruv == []


# ------------------------------------------------------------------ OCR

def test_ocr_haqiqiy():
    pytest.importorskip("rapidocr")
    from PIL import Image, ImageDraw, ImageFont
    import io
    shrift = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    if not os.path.exists(shrift):
        pytest.skip("shrift yo'q")
    img = Image.new("RGB", (576, 1280), "white")
    d = ImageDraw.Draw(img)
    d.text((20, 10), "12:45  4G  87%", fill="black", font=ImageFont.truetype(shrift, 22))
    d.text((60, 320), "IMKON savdo markazi", fill="black", font=ImageFont.truetype(shrift, 28))
    d.text((60, 440), "Tel: 73 240 04 40", fill="black", font=ImageFont.truetype(shrift, 20))
    buf = io.BytesIO()
    img.save(buf, "JPEG")
    tan = sanash.Tanigich()
    info = tan.tahlil(buf.getvalue())
    assert info["w"] == 576 and info["h"] == 1280
    assert sanash.rasm_baho(info, S)[0]
    s = dict(S, faqat_screenshot=True)
    assert sanash.rasm_baho(info, s)[0], info
    assert tan.tahlil(buf.getvalue(), faqat_tepa=True)["y"].startswith("12:45")
    # flayer: kamerada olingan rasm, tepada soat yo'q
    flayer = Image.new("RGB", (960, 1280), (240, 230, 250))
    d = ImageDraw.Draw(flayer)
    d.text((80, 200), "YANGI YIL SIMFONIYASI!", fill="black", font=ImageFont.truetype(shrift, 48))
    d.text((80, 320), "IMKON savdo markazi", fill="black", font=ImageFont.truetype(shrift, 40))
    buf2 = io.BytesIO()
    flayer.save(buf2, "JPEG")
    finfo = tan.tahlil(buf2.getvalue())
    assert sanash.rasm_baho(finfo, S)[0] is True
    assert sanash.rasm_baho(finfo, s)[0] is False
    assert sanash.Tanigich().tahlil(b"rasm emas")["x"] == 1
