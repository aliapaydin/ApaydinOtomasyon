# -*- coding: utf-8 -*-
"""rpt_MalKabulFisi: rpt_TeslimFisi'nin başlık/altlık bölümleriyle yeni ayrıntı bölümü"""
import os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from accessgen import q, KOYU, ALTIN, METIN, GRI_METIN, CIZGI, BEYAZ

R = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'kaynak', 'raporlar')
ETIKET_RENK = 6584440


class Detay:
    def __init__(self):
        self.k = []
        self.n = 0
        self.tab = 0

    def _ad(self, on):
        self.n += 1
        return '%s%d' % (on, self.n)

    def metin(self, kaynak, l, t, w, h=260, boyut=8, kalin=False, renk=METIN, hiza=None, buyu=False):
        o = []
        if buyu:
            o.append(('CanGrow', 'NotDefault'))
        o += [('OldBorderStyle', 0), ('OverlapFlags', 4)]
        if hiza:
            o.append(('TextAlign', hiza))
        o += [('BackStyle', 0), ('IMESentenceMode', 3), ('Left', l), ('Top', t), ('Width', w), ('Height', h),
              ('FontSize', boyut)]
        if kalin:
            o.append(('FontWeight', 700))
        o += [('TabIndex', self.tab), ('ForeColor', renk), ('Name', q(self._ad('Text'))),
              ('ControlSource', q(kaynak)), ('FontName', q('Segoe UI')),
              ('ThemeFontIndex', -1), ('ForeThemeColorIndex', -1)]
        self.tab += 1
        self.k.append(('TextBox', o))

    def kutu(self, l, t, w, h, arka=None, kenar=None):
        o = [('OldBorderStyle', 1 if kenar is not None else 0), ('OverlapFlags', 4)]
        if arka is not None:
            o.insert(0, ('BackStyle', 1))
        else:
            o.insert(0, ('BackStyle', 0))
        o += [('Left', l), ('Top', t), ('Width', w), ('Height', h)]
        if arka is not None:
            o.append(('BackColor', arka))
        if kenar is not None:
            o.append(('BorderColor', kenar))
        o += [('Name', q(self._ad('Box'))), ('BackThemeColorIndex', -1), ('BorderThemeColorIndex', -1)]
        self.k.append(('Rectangle', o))

    def bolum(self, metin, t):
        self.metin('="%s"' % metin, 0, t, 7200, 280, 9, True, ALTIN)
        self.kutu(0, t + 280, 7200, 12, arka=CIZGI)

    def cift(self, t, e1, k1, e2=None, k2=None):
        self.metin('="%s"' % e1, 0, t, 1250, renk=ETIKET_RENK)
        self.metin(k1, 1250, t, 2300 if e2 else 5950, kalin=True, buyu=e2 is None)
        if e2:
            self.metin('="%s"' % e2, 3650, t, 1250, renk=ETIKET_RENK)
            self.metin(k2, 4900, t, 2300, kalin=True)

    def blok(self):
        out = []
        for tur, o in self.k:
            out.append(' ' * 16 + 'Begin ' + tur)
            for k, v in o:
                out.append(' ' * 20 + ('%s = NotDefault' % k if v == 'NotDefault' else '%s =%s' % (k, v)))
            out.append(' ' * 16 + 'End')
        return '\n'.join(out) + '\n'


def mal_kabul_fisi():
    src = open(os.path.join(R, 'rpt_TeslimFisi.txt'), encoding='utf-8').read().replace('\r\n', '\n')
    src = re.sub(r'\n\s*GUID = Begin\n(?:\s*0x[0-9a-f]+\n)?\s*End', '', src)
    src = re.sub(r'\n    NameMap = Begin\n.*?\n    End', '', src, flags=re.S)
    src = re.sub(r'^Checksum =.*\n', '', src, flags=re.M)
    src = src.replace('Caption ="Yağ Teslim Fişi"', 'Caption ="Mal Kabul Fişi"')
    # Ayrıntı bölümünün kontrol listesi
    a = src.index('        Begin Section\n')
    b = src.index('            Begin\n', a) + len('            Begin\n')
    c = src.index('        Begin PageFooter')
    son = src.rindex('            End\n        End\n', a, c)

    d = Detay()
    d.kutu(0, 60, 7200, 420, arka=KOYU)
    d.metin('="MAL KABUL FİŞİ"', 120, 120, 3800, 320, 12, True, BEYAZ)
    d.metin('="Fiş No: " & [PartiKodu]', 4000, 140, 3080, 300, 9, True, ALTIN, hiza=3)
    d.bolum('MÜŞTERİ', 580)
    d.cift(910, 'Müşteri', '=[Musteri]', 'TCKN / VKN', '=Nz([TCKN_VKN],"-")')
    d.cift(1190, 'Telefon', '=Nz([Telefon],"-")', 'Adres', '=Nz([MusteriAdres],"-")')
    d.bolum('ZEYTİN', 1550)
    d.cift(1880, 'Parti No', '=[PartiKodu]', 'Kabul Tarihi', '=Format([Tarih],"dd.mm.yyyy")')
    d.cift(2160, 'Cinsi', '=Nz([Cinsi],"") & IIf(IsNull([Ozellik]),""," / " & [Ozellik])', 'Giriş Personeli',
           '=Nz([GirisPersoneli],"-")')
    d.cift(2440, 'Ödeme Tipi', '=[OdemeTipi]', 'Sezon', '=Nz([Sezon],"")')
    d.cift(2720, 'Bidonlar', '=Nz([BidonDetay],"-")')
    d.cift(3000, 'Açıklama', '=Nz([KabulAciklama],"")')
    d.bolum('TARTIM', 3360)
    d.cift(3690, 'Brüt', '=KgMetin(Nz([BrutKg],[ZeytinMiktari_Kg]))', 'Dara', '=KgMetin(Nz([DaraKg],0))')
    d.kutu(0, 4050, 7200, 520, arka=15921906)
    d.metin('="NET ZEYTİN:  " & KgMetin(Nz([ZeytinMiktari_Kg],0))', 120, 4150, 6960, 330, 12, True, KOYU)
    d.metin('=IIf([OdemeTipi] Like "S*","Sıkım ücreti: çıkan yağ x %" & Nz([HakYagiOrani_Yuzde],0) & " x " & '
            'Format(Nz([YagFiyati],0),"#,##0.00") & " TL (1 kg yağ fiyatı)","Hakyağı: çıkan yağın %" & '
            'Nz([HakYagiOrani_Yuzde],0) & " kadarı")', 0, 4680, 7200, 260, 8, False, GRI_METIN)
    for x, baslik, kim in [(0, 'TESLİM EDEN (MÜŞTERİ)', '=Nz([Musteri],"")'),
                           (3700, 'TESLİM ALAN', '=Nz([GirisPersoneli],"")')]:
        d.kutu(x, 5100, 3500, 1150, kenar=CIZGI)
        d.metin('="%s"' % baslik, x + 100, 5160, 3300, 260, 8, True, KOYU)
        d.metin(kim, x + 100, 5430, 3300, 260, 8)
        d.metin('="İmza"', x + 100, 5920, 3300, 240, 7, False, GRI_METIN)

    yeni = src[:b] + d.blok() + src[son:]
    yeni = re.sub(r'(        Begin Section\n(?:.*\n)*?            Height =)\d+', lambda m: m.group(1) + '6400', yeni, count=1)
    open(os.path.join(R, 'rpt_MalKabulFisi.txt'), 'w', encoding='utf-8', newline='').write(yeni.replace('\n', '\r\n'))
    print('rpt_MalKabulFisi yazıldı')


# ---------------------------------------------------------------
# 3.7: raporlarda büyük tutarların #### görünmemesi için sütun düzeni
# ---------------------------------------------------------------
def _oku(ad):
    return open(os.path.join(R, ad + '.txt'), encoding='utf-8').read().replace('\r\n', '\n')


def _yaz(ad, s):
    open(os.path.join(R, ad + '.txt'), 'w', encoding='utf-8', newline='').write(s.replace('\n', '\r\n'))


_BLOK = re.compile(r' {16}Begin (\w+)\n((?:(?! {16}End\n).*\n)*?) {16}End\n')
_BOLUM = re.compile(r'^ {8}Begin (\w+)\n', re.M)


def _oz(b, k, vars=None):
    m = re.search(r'\n {20}%s =([^\n]*)' % k, '\n' + b)
    return m.group(1) if m else vars


def _oz_yaz(b, k, v):
    """Blok içinde özelliği değiştirir (yoksa Name'den önce ekler); konum değişince LayoutCached silinir."""
    if re.search(r'(^|\n) {20}%s =' % k, b):
        b = re.sub(r'((?:^|\n) {20}%s =)[^\n]*' % k, lambda m: m.group(1) + str(v), b, count=1)
    else:
        b = b.replace(' ' * 20 + 'Name =', ' ' * 20 + '%s =%s\n' % (k, v) + ' ' * 20 + 'Name =', 1)
    if k in ('Left', 'Top', 'Width', 'Height'):
        b = re.sub(r'(^|\n) {20}LayoutCached%s =[^\n]*' % k, '', b)
    return b


def _buyusun(b):
    if 'CanGrow' in b:
        return b
    return ' ' * 20 + 'CanGrow = NotDefault\n' + b


def _bolum_buyusun(s, bolum='Section'):
    """Bölüm (varsayılan: ayrıntı) içindeki kontroller büyüdüğünde bölüm de büyüsün."""
    bas = '        Begin %s\n' % bolum
    i = s.index(bas) + len(bas)
    son = s.index('            Begin\n', i)
    if 'CanGrow' not in s[i:son]:
        s = s[:i] + '            CanGrow = NotDefault\n' + s[i:]
    return s


def _kontroller(s):
    """(başlangıç, bitiş, tür, blok, bölüm) listesi"""
    bolumler = [(m.start(), m.group(1)) for m in _BOLUM.finditer(s)]
    out = []
    for m in _BLOK.finditer(s):
        bol = ''
        for p, ad in bolumler:
            if p < m.start():
                bol = ad
        out.append((m.start(2), m.end(2), m.group(1), m.group(2), bol))
    return out


def sutun_duzenle(rapor, sutunlar):
    """sutunlar: [(eskiSol, eskiGen, yeniSol, yeniGen, buyu)]  buyu: ayrıntıda metin sarılsın.
    Aynı satırdaki (aynı Top) başlık/toplam metinleri sayısal sütunların üstüne taşarsa kısaltılır."""
    s = _oku(rapor)
    harita = {(a, b): (c, d, e) for a, b, c, d, e in sutunlar}
    # Sayısal sütunlar: sarılan metin sütunlarından sonra gelenler
    metin_son = max([c + d for a, b, c, d, e in sutunlar if e] + [0])
    sayisal = sorted(c for a, b, c, d, e in sutunlar if c >= metin_son and c > 1000)
    ilk_sayi = sayisal[0] if sayisal else None
    parcalar, son, buyuyen = [], 0, False
    eslesen_top = {}
    kontroller = _kontroller(s)
    for a, b, tur, blok, bol in kontroller:
        sol = int(_oz(blok, 'Left', 0))
        gen = _oz(blok, 'Width')
        if gen is not None and (sol, int(gen)) in harita:
            eslesen_top.setdefault(bol, set()).add(_oz(blok, 'Top', '0'))
    for a, b, tur, blok, bol in kontroller:
        sol = int(_oz(blok, 'Left', 0))
        gen = _oz(blok, 'Width')
        yeni = blok
        if gen is not None and (sol, int(gen)) in harita:
            ns, ng, bu = harita[(sol, int(gen))]
            yeni = _oz_yaz(_oz_yaz(yeni, 'Left', ns), 'Width', ng)
            if bu and bol == 'Section' and tur == 'TextBox':
                yeni = _buyusun(yeni)
                buyuyen = True
        elif gen is not None and ilk_sayi and tur in ('TextBox', 'Label') and bol != 'PageFooter' \
                and _oz(blok, 'Top', '0') in eslesen_top.get(bol, ()) and sol < ilk_sayi < sol + int(gen):
            yeni = _oz_yaz(yeni, 'Width', ilk_sayi - sol - 80)
        parcalar.append(s[son:a])
        parcalar.append(yeni)
        son = b
    parcalar.append(s[son:])
    s = ''.join(parcalar)
    if buyuyen:
        s = _bolum_buyusun(s)
    _yaz(rapor, s)
    print(rapor, 'sütunları düzenlendi')


RAPOR_SUTUNLARI = {
    'rpt_Uretim': [(40, 620, 40, 620, False), (740, 920, 660, 860, False), (1740, 1820, 1520, 1700, True),
                   (3640, 1120, 3220, 1250, False), (4840, 1170, 4470, 1250, False), (6090, 970, 5720, 850, False),
                   (7140, 1070, 6570, 1000, False), (8290, 1020, 7570, 1050, False), (9390, 1170, 8620, 1650, False)],
    'rpt_Ucretler': [(40, 620, 40, 620, False), (740, 920, 660, 820, False), (1740, 2220, 1480, 1900, True),
                     (4040, 1020, 3380, 1000, False), (5140, 820, 4380, 1380, False), (6040, 1120, 5760, 1380, False)],
    'rpt_AlacakBorc': [(40, 2520, 40, 2500, True), (2640, 1420, 2540, 1380, False),
                       (4140, 1470, 3920, 1600, False), (5690, 1470, 5520, 1640, False)],
    'rpt_CariEkstre': [(40, 870, 40, 780, False), (990, 470, 820, 480, False), (1540, 1170, 1300, 980, True),
                       (2790, 1420, 2280, 1000, True), (4290, 870, 3280, 1280, False), (5240, 870, 4560, 1280, False),
                       (6190, 970, 5840, 1340, False)],
    'rpt_Kasa': [(40, 870, 40, 780, False), (990, 1420, 820, 1220, True), (2490, 1720, 2040, 1220, True),
                 (4290, 870, 3260, 1280, False), (5240, 870, 4540, 1280, False), (6190, 970, 5820, 1340, False)],
    'rpt_StokHareket': [(40, 870, 40, 780, False), (990, 1420, 820, 1300, True), (2490, 470, 2120, 500, False),
                        (3040, 1320, 2620, 1100, True), (4440, 820, 3720, 1120, False), (5340, 820, 4840, 1120, False),
                        (6240, 920, 5960, 1200, False)],
    'rpt_Teslimler': [(40, 620, 40, 620, False), (740, 1070, 660, 1000, False), (1890, 1920, 1660, 1800, True),
                      (3890, 1670, 3460, 1500, True), (5640, 1420, 4960, 1350, True), (7140, 1020, 6310, 1250, False),
                      (8240, 920, 7560, 1150, False), (9240, 1220, 8710, 1350, False)],
}


def rapor_sutunlari():
    for ad, sutunlar in RAPOR_SUTUNLARI.items():
        sutun_duzenle(ad, sutunlar)


# ---------------------------------------------------------------
# 3.7: fişlerde uzun bidon listesi tam görünsün
# ---------------------------------------------------------------
def _kontrol_degistir(s, ad, **oz):
    for a, b, tur, blok, bol in _kontroller(s):
        if _oz(blok, 'Name') == q(ad):
            yeni = blok
            for k, v in oz.items():
                yeni = _buyusun(yeni) if k == 'buyu' else _oz_yaz(yeni, k, v)
            return s[:a] + yeni + s[b:]
    raise KeyError(ad)


def teslim_fisi_bidon():
    """Bidonlar, Teslim Alan'ın yanından alınıp kendi tam genişlikteki satırına taşınır ve sarılır."""
    ad = 'rpt_TeslimFisi'
    s = _oku(ad)
    if re.search(r'Name ="Text60"\n(?:.*\n)*?', s) and '"Text59"' in s:
        blok60 = [blok for a, b, t, blok, bol in _kontroller(s) if _oz(blok, 'Name') == '"Text60"'][0]
        if _oz(blok60, 'Width') == '5950':
            print(ad, 'zaten düzenli')
            return
    KAY = 280
    # Alttaki kutuları ve imza alanlarını aşağı kaydır
    parcalar, son = [], 0
    for a, b, tur, blok, bol in _kontroller(s):
        if bol == 'Section' and int(_oz(blok, 'Top', 0)) >= 5880:
            parcalar += [s[son:a], _oz_yaz(blok, 'Top', int(_oz(blok, 'Top', 0)) + KAY)]
            son = b
    s = ''.join(parcalar) + s[son:]
    s = _kontrol_degistir(s, 'Text59', Left=0, Top=5500)
    s = _kontrol_degistir(s, 'Text60', Left=1250, Top=5500, Width=5950, buyu=True)
    s = _kontrol_degistir(s, 'Text61', Top=5780)
    s = _kontrol_degistir(s, 'Text62', Top=5780, Width=5950, buyu=True)
    s = re.sub(r'(        Begin Section\n(?:.*\n)*?            Height =)\d+', lambda m: m.group(1) + '8060', s, count=1)
    s = _bolum_buyusun(s)
    _yaz(ad, s)
    print(ad, 'bidon satırı düzenlendi')


def mal_kabul_fisi_buyu():
    s = _bolum_buyusun(_oku('rpt_MalKabulFisi'))
    _yaz('rpt_MalKabulFisi', s)


if __name__ == '__main__':
    mal_kabul_fisi()
    mal_kabul_fisi_buyu()
    rapor_sutunlari()
    teslim_fisi_bidon()
