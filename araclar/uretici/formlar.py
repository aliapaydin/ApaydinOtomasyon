# -*- coding: utf-8 -*-
"""Yeni / yeniden tasarlanan formları üretir:  python3 formlar.py"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from accessgen import *

HEDEF = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'kaynak', 'formlar')
MUSTERI_SQL = 'SELECT MusteriID, AdSoyad FROM tbl_Musteri ORDER BY AdSoyad;'
PERSONEL_SQL = 'SELECT PersonelID, AdSoyad FROM tbl_Personel ORDER BY AdSoyad;'
SATIR = 420


def satirlar(bas, adet, aralik=SATIR):
    return [bas + i * aralik for i in range(adet)]


# ---------------------------------------------------------------
def mal_kabul():
    f = Form('frm_MalKabul', 'Mal Kabul', 15800, 10250, onload='=MalKabulYukle()', bant='MAL KABUL  (ZEYTİN GİRİŞİ)')
    r = satirlar(1250, 5)
    f.bolum('lblB1', 'PARTİ', 300, 850, 4000)
    f.bolum('lblB2', 'ZEYTİN', 5300, 850, 4000)
    f.bolum('lblB3', 'TARTIM', 10500, 850, 4000)
    # A sütunu
    f.alan('Parti No', 'txtPartiKodu', 300, r[0], 1700, 1200, kalin=True)
    f.etiket('lblSezonE', 'Sezon', 3280, r[0] + 30, 680)
    f.kutu('txtSezon', 3950, r[0], 950, salt=True, hiza=2)
    f.alan('Kabul Tarihi', 'txtTarih', 300, r[1], 1700, 1500, bicim='dd\\.mm\\.yyyy', varsayilan='=Date()',
           sonra='=MalKabulTarihDegisti()')
    f.etiket('lblMusteri', 'Müşteri', 300, r[2] + 30, 1640)
    f.acilir('cmbMusteri', 2000, r[2], 2000, MUSTERI_SQL, tablo=True, sutun=2, genislikler='0;3200', listeGen=3500,
             sonra='=MalKabulMusteriSecildi()')
    f.dugme('btnYeniCari', '+ Yeni', 4050, r[2], 850, h=330, tik='=MalKabulYeniCari()', stil='altin', boyut=9)
    f.alan('Müşteri Bilgisi', 'txtMusteriBilgi', 300, r[3], 1700, 2900, salt=True, boyut=9)
    f.alanAcilir('Giriş Personeli', 'cmbGirisPersonel', 300, r[4], 1700, 2900, PERSONEL_SQL, tablo=True, sutun=2,
                 genislikler='0;2900')
    # B sütunu
    f.alanAcilir('Cinsi', 'cmbCinsi', 5300, r[0], 1500, 3200, 'Yağlık Zeytin;Sofralık Zeytin', sinirli=False)
    f.alanAcilir('Özellik', 'cmbOzellik', 5300, r[1], 1500, 3200, 'Dip;Tepe;Karma', sinirli=False)
    f.alanAcilir('Ödeme Tipi', 'cmbOdemeTipi', 5300, r[2], 1500, 3200, 'Hakyağı;Sıkım Ücreti')
    f.alan('Açıklama', 'txtKabulAciklama', 5300, r[3], 1500, 3200)
    # Uzun bidon listesi sarılarak görünsün (3.7)
    f.alan('Bidonlar', 'txtBidonDetay', 5300, r[4], 1500, 3200, h=560, cokSatir=True, sonra='=MalKabulBidonDuzenle()')
    # C sütunu
    f.alan('Brüt Kg', 'txtBrut', 10500, r[0], 1800, 1600, sonra='=MalKabulHesapla()', degisince='=MalKabulHesapla()', hiza=3, bicim='General Number')
    f.alan('Dara Kg', 'txtDara', 10500, r[1], 1800, 1600, sonra='=MalKabulHesapla()', degisince='=MalKabulHesapla()', hiza=3, bicim='General Number')
    f.alan('Net Zeytin Kg', 'txtNet', 10500, r[2], 1800, 1600, salt=True, kalin=True, hiza=3, bicim='#,##0.0 "kg"')
    f.alan('Durum', 'txtDurum', 10500, r[3], 1800, 1600, salt=True)
    f.etiket('lblBidonIpucu', 'Bidon no: 11, 12, 13 veya 11-14 yazılabilir.', 10500, r[4] + 40, 4900, boyut=9,
             renk=GRI_METIN)
    f.kutu('txtPartiNo', 100, 250, 100, gorunur=False, tabstop=False)
    # Düğmeler
    x, t = 300, 3550
    for ad, metin, w, tik, stil in [
        ('btnYeni', 'Yeni Kayıt', 1650, '=MalKabulYeni()', 'altin'),
        ('btnKaydet', 'Kaydet', 1500, '=MalKabulKaydet()', 'yesil'),
        ('btnGuncelle', 'Güncelle', 1500, '=MalKabulGuncelle()', 'yesil'),
        ('btnSil', 'Sil', 1200, '=MalKabulSil()', 'kirmizi'),
        ('btnTemizle', 'Temizle', 1400, '=MalKabulTemizle()', 'gri'),
        ('btnFisOnizle', 'Fiş Önizle', 1650, '=MalKabulFisi("onizle")', 'acik'),
        ('btnFisYazdir', 'Fiş Yazdır', 1650, '=MalKabulFisi("yazdir")', 'acik'),
        ('btnKapat', 'Kapat', 1300, '=AktifFormuKapat()', 'gri')]:
        f.dugme(ad, metin, x, t, w, tik=tik, stil=stil)
        x += w + 100
    f.etiket('lblListe', 'Liste', 300, 4280, 700)
    f.acilir('cmbListeFiltre', 1000, 4250, 2600, 'Üretim Bekleyenler;Teslim Bekleyenler;Bu Sezon Tümü;Tüm Sezonlar',
             sonra='=MalKabulListeFiltrele()')
    liste_arama(f, 4250, '=MalKabulListeFiltrele()', '=MalKabulAramaTemizle()')
    f.liste('lstPartiler', 300, 4700, 15200, 5300, 'SELECT * FROM qry_MalKabulListe WHERE 1=0;', 16,
            '0;900;1100;2300;1600;900;800;1000;1300;1700;1300;1100;1100;0;0;0', ciftTik='=MalKabulListedenSec()')
    return f


def liste_arama(f, t, degisince, temizle, ipucu='Müşteri adı, parti no veya bidon no  •  çift tıklayarak seçin',
                ipucuGen=6900):
    """Liste filtresinin yanındaki arama kutusu (Mal Kabul / Üretim / Yağ Teslim)."""
    f.etiket('lblAra', 'Ara', 3800, t + 30, 450)
    f.kutu('txtAra', 4250, t, 2900, degisince=degisince, sonra=degisince, kalin=True)
    f.dugme('btnAraTemizle', 'Temizle', 7200, t, 1000, h=330, tik=temizle, stil='gri', boyut=9)
    f.etiket('lblIpucu', ipucu, 8350, t + 40, ipucuGen, boyut=9, renk=GRI_METIN)


# ---------------------------------------------------------------
def uretim():
    f = Form('frm_Uretim', 'Üretim', 15800, 10350, onload='=UretimYukle()', bant='ÜRETİM  (SIKIM)')
    r = satirlar(1250, 7)
    f.bolum('lblB1', 'PARTİ', 300, 850, 4000)
    f.bolum('lblB2', 'ÜRETİM', 5600, 850, 4000)
    f.bolum('lblB3', 'HESAP', 10600, 850, 2000)
    f.etiket('lblSezon', '', 12700, 860, 2800, kalin=True, renk=ALTIN, hiza=3, kontrol=False)
    f.etiket('lblParti', 'Parti', 300, r[0] + 30, 1640)
    f.acilir('cmbParti', 2000, r[0], 3000, 'SELECT PartiNo FROM tbl_Parti WHERE 1=0;', tablo=True, sutun=5,
             genislikler='0;900;2300;1100;1100', listeGen=5500, basliklar=True, sonra='=UretimPartiSecildi()', kalin=True)
    for i, (et, ad) in enumerate([('Müşteri', 'txtMusteri'), ('Kabul Tarihi', 'txtKabulTarihi'),
                                   ('Cinsi / Özellik', 'txtCinsi'), ('Net Zeytin (kg)', 'txtNetZeytin'),
                                   ('Durum', 'txtDurum'), ('Bidonlar', 'txtBidonlar')]):
        f.alan(et, ad, 300, r[i + 1], 1700, 3000, salt=True, bicim='#,##0.0 "kg"' if ad == 'txtNetZeytin' else None,
               h=560 if ad == 'txtBidonlar' else 330, cokSatir=ad == 'txtBidonlar')
    f.alan('Sıkım Tarihi', 'txtSikimTarihi', 5600, r[0], 2250, 2150, bicim='dd\\.mm\\.yyyy')
    f.alan('Çıkan Yağ (kg)', 'txtCikanYag', 5600, r[1], 2250, 2150, sonra='=UretimHesapla()', kalin=True, hiza=3,
           bicim='General Number')
    f.alanAcilir('Ödeme Tipi', 'cmbOdemeTipi', 5600, r[2], 2250, 2150, 'Hakyağı;Sıkım Ücreti', sonra='=UretimHesapla()')
    f.alan('Hakyağı Oranı (%)', 'txtOran', 5600, r[3], 2250, 2150, sonra='=UretimHesapla()', hiza=3)
    f.alan('1 kg Yağ Fiyatı (TL)', 'txtYagFiyati', 5600, r[4], 2250, 2150, sonra='=UretimHesapla()', hiza=3,
           bicim='#,##0.00')
    f.alan('Açıklama', 'txtUretimAciklama', 5600, r[5], 2250, 2150)
    f.etiket('lblFormul', 'Sıkım ücreti = çıkan yağ × oran × 1 kg yağ fiyatı', 5600, r[6] + 40, 4800, boyut=9,
             renk=GRI_METIN)
    for i, (et, ad) in enumerate([('Kızıl Su / Posa', 'txtPosa'), ('Randıman', 'txtRandiman'), ('Verim', 'txtVerim'),
                                   ('Hakyağı (kg)', 'txtHakyagi'), ('Sıkım Ücreti', 'txtUcret'),
                                   ('Müşteriye Kalan', 'txtKalanYag')]):
        if ad == 'txtHakyagi':
            # Elle düzeltilebilir (yuvarlama): hesaplanan değer altında yazar
            f.alan(et, ad, 10600, r[i], 1800, 3100, kalin=True, bicim='#,##0.00 "kg"',
                   sonra='=UretimHakyagiDegisti()')
        else:
            f.alan(et, ad, 10600, r[i], 1800, 3100, salt=True, kalin=ad in ('txtKalanYag', 'txtUcret'))
    f.etiket('lblHakHesap', '', 10600, r[6] + 40, 4900, boyut=9, renk=GRI_METIN, kontrol=False)
    x, t = 300, 4400
    for ad, metin, w, tik, stil in [
        ('btnKaydet', 'Üretimi Kaydet', 2100, '=UretimKaydet()', 'yesil'),
        ('btnHesapla', 'Hesapla', 1500, '=UretimHesapla()', 'altin'),
        ('btnGeriAl', 'Üretimi Geri Al', 2200, '=UretimGeriAl()', 'kirmizi'),
        ('btnTemizle', 'Temizle', 1400, '=UretimTemizle()', 'gri'),
        ('btnKapat', 'Kapat', 1300, '=AktifFormuKapat()', 'gri')]:
        f.dugme(ad, metin, x, t, w, tik=tik, stil=stil)
        x += w + 100
    f.etiket('lblListe', 'Liste', 300, 5130, 700)
    f.acilir('cmbListeFiltre', 1000, 5100, 2600, 'Üretim Bekleyenler;Üretilenler;Bu Sezon Tümü', sonra='=UretimListeFiltrele()')
    liste_arama(f, 5100, '=UretimListeFiltrele()', '=UretimAramaTemizle()')
    f.liste('lstUretim', 300, 5550, 15200, 4600, 'SELECT * FROM qry_UretimListe WHERE 1=0;', 18,
            '0;800;1050;1900;1100;1050;1000;1000;1250;700;1000;1100;1000;1100;1100;0;0;0', ciftTik='=UretimListedenSec()')
    return f


# ---------------------------------------------------------------
def teslim():
    f = Form('frm_CicerTeslim', 'Yağ Teslim', 15800, 10500, onload='=TeslimFormYukle()', bant='YAĞ TESLİM')
    f.bolum('lblB1', 'PARTİ BİLGİLERİ', 300, 850, 4000)
    f.etiket('lblDurum', '', 5600, 860, 3900, kalin=True, renk=2785131, hiza=3, kontrol=False)
    f.bolum('lblB2', 'TESLİM BİLGİLERİ', 10000, 850, 4000)
    rA = satirlar(1250, 7, 400)
    f.etiket('lblParti', 'Parti', 300, rA[0] + 30, 1540)
    f.acilir('cmbParti', 1900, rA[0], 2600, 'SELECT PartiNo FROM tbl_Parti WHERE 1=0;', tablo=True, sutun=5,
             genislikler='0;900;2300;1100;1200', listeGen=5600, basliklar=True, sonra='=TeslimPartiSecildi()', kalin=True)
    for i, (et, ad) in enumerate([('Müşteri', 'txtMusteri'), ('Telefon', 'txtTelefon'), ('Kabul Tarihi', 'txtPartiTarihi'),
                                   ('Cinsi / Özellik', 'txtCinsi'), ('Ödeme Tipi', 'txtOdemeTipi'), ('Bidonlar', 'txtBidonlar')]):
        f.alan(et, ad, 300, rA[i + 1], 1600, 2600, salt=True,
               h=1100 if ad == 'txtBidonlar' else 330, cokSatir=ad == 'txtBidonlar')
    rB = satirlar(1250, 9, 400)
    for i, (et, ad) in enumerate([('Gelen Zeytin', 'txtZeytin'), ('Çıkan Yağ', 'txtYag'), ('Randıman', 'txtRandiman'),
                                   ('Hakyağı', 'txtHakyagi'), ('Kalan Net Yağ', 'txtNetYag'), ('Sıkım Ücreti', 'txtUcret'),
                                   ('Tahsil Edilen', 'txtOdenen'), ('Kalan Borç', 'txtKalanBorc'),
                                   ('Cari Bakiye', 'txtCariBakiye')]):
        f.alan(et, ad, 4800, rB[i], 1600, 2900, salt=True, kalin=ad in ('txtNetYag', 'txtKalanBorc'))
    rC = [1250, 1650, 2050, 2450, 2850]
    f.alan('Teslim Tarihi', 'txtTeslimTarihi', 10000, rC[0], 2000, 1500, bicim='dd\\.mm\\.yyyy')
    f.alan('Teslim Alan', 'txtTeslimAlan', 10000, rC[1], 2000, 3400)
    f.alanAcilir('Teslim Eden', 'cmbTeslimEden', 10000, rC[2], 2000, 3400, PERSONEL_SQL, tablo=True, sutun=2,
                 genislikler='0;3500')
    f.alan('Teslim Edilen Yağ', 'txtTeslimYag', 10000, rC[3], 2000, 1500, kalin=True, hiza=3, bicim='General Number')
    f.etiket('lblKg', 'kg', 13550, rC[3] + 30, 400)
    f.alan('Açıklama', 'txtTeslimAciklama', 10000, rC[4], 2000, 3400)
    f.bolum('lblB3', 'TAHSİLAT  (sıkım ücreti)', 10000, 3330, 5000)
    f.etiket('lblTahsilat', 'Tahsilat', 10000, 3730, 1940)
    f.acilir('cmbTahsilat', 12000, 3700, 1800, 'Tahsil Edilmedi;Peşin;Kısmi', sonra='=TahsilatAlanDurumu()')
    f.etiket('lblTutar', 'Tutar', 13850, 3730, 600)
    f.kutu('txtTahsilatTutar', 14450, 3700, 950, hiza=3, bicim='#,##0.00')
    f.etiket('lblYontem', 'Yöntem', 10000, 4130, 1940)
    f.acilir('cmbYontem', 12000, 4100, 1500, 'Nakit;Havale;Kart', sonra='=TahsilatYontemDegisti()')
    f.etiket('lblHesap', 'Kasa / Banka', 10000, 4530, 1940)
    f.acilir('cmbHesap', 12000, 4500, 3400, 'SELECT KasaID, KasaAdi FROM tbl_Kasa WHERE 1=0;', tablo=True, sutun=2,
             genislikler='0;3500')
    f.etiket('lblTutarIpucu', 'Peşinde alınan tutar yazılabilir (küsurat farkı cariye işlenir).',
             10000, 4880, 5500, h=240, boyut=8, renk=GRI_METIN)
    x, t = 300, 5100
    for ad, metin, w, tik, stil in [
        ('btnKaydet', 'Teslim Kaydet', 1950, '=TeslimKaydet()', 'yesil'),
        ('btnGeriAl', 'Teslimi Geri Al', 2050, '=TeslimGeriAl()', 'kirmizi'),
        ('btnTemizle', 'Temizle', 1350, '=TeslimTemizle()', 'gri'),
        ('btnOnizle', 'Fiş Önizle', 1650, '=TeslimFisi("onizle")', 'acik'),
        ('btnPdf', 'PDF Kaydet', 1750, '=TeslimFisi("pdf")', 'acik'),
        ('btnYazdir', 'Yazdır (A5)', 1700, '=TeslimFisi("yazdir")', 'acik'),
        ('btnKapat', 'Kapat', 1300, '=AktifFormuKapat()', 'gri')]:
        f.dugme(ad, metin, x, t, w, tik=tik, stil=stil)
        x += w + 100
    f.etiket('lblListe', 'Liste', 300, 5830, 700)
    f.acilir('cmbDurumFiltre', 1000, 5800, 2600, 'Teslim Bekleyenler;Teslim Edilenler;Borcu Kalanlar;Bu Sezon Tümü',
             sonra='=TeslimListeFiltrele()')
    liste_arama(f, 5800, '=TeslimListeFiltrele()', '=TeslimAramaTemizle()', ipucu='Müşteri, parti no veya bidon no',
                ipucuGen=3000)
    f.etiket('lblSezon', '', 11500, 5830, 4000, kalin=True, renk=ALTIN, hiza=3, kontrol=False)
    f.liste('lstTeslim', 300, 6250, 15200, 4100, 'SELECT * FROM qry_TeslimListe WHERE 1=0;', 18,
            '0;800;1050;1900;1250;1000;1150;1600;1150;1100;1100;1250;1200;0;0;0;0;0', ciftTik='=TeslimListedenSec()')
    return f


# ---------------------------------------------------------------
def hizli_cari():
    f = Form('frm_HizliCari', 'Yeni Müşteri', 7200, 3900, onload='=HizliCariYukle()', popup=True, modal=True,
             kenarlik=3, minmax=False)
    f._ekle('Label', [('BackStyle', 1), ('OverlapFlags', 93), ('TextAlign', 1), ('Left', 0), ('Top', 0),
                      ('Width', 7200), ('Height', 560), ('FontSize', 13), ('FontWeight', 700), ('LeftMargin', 300),
                      ('TopMargin', 110), ('BackColor', KOYU), ('ForeColor', BEYAZ), ('Name', 'lblBaslik'),
                      ('Caption', q('YENİ MÜŞTERİ')), ('FontName', q('Segoe UI')), ('ThemeFontIndex', -1),
                      ('BackThemeColorIndex', -1), ('ForeThemeColorIndex', -1)], tab=False)
    f.cizgi('rctCizgi', 0, 560, 7200, 45, ALTIN)
    r = satirlar(800, 5, 410)
    f.alan('Ad Soyad', 'txtAdSoyad', 300, r[0], 1700, 4900, kalin=True)
    f.alan('Baba Adı', 'txtBabaAdi', 300, r[1], 1700, 2600)
    f.alan('TCKN / VKN', 'txtTCKN', 300, r[2], 1700, 2600)
    f.alan('Telefon', 'txtTelefon', 300, r[3], 1700, 2600)
    f.alan('Adres', 'txtAdres', 300, r[4], 1700, 4900)
    f.dugme('btnKaydet', 'Kaydet', 3700, 3000, 1650, tik='=HizliCariKaydet()', stil='yesil')
    f.dugme('btnVazgec', 'Vazgeç', 5450, 3000, 1450, tik='=HizliCariVazgec()', stil='gri')
    return f


# ---------------------------------------------------------------
def ana_menu():
    W = 15000
    f = Form('frm_CicerAnaMenu', 'Ana Menü', W, 7300, onload='=MenuYukle()')
    f._ekle('Rectangle', [('BackStyle', 1), ('OldBorderStyle', 0), ('OverlapFlags', 85), ('Left', 0), ('Top', 0),
                          ('Width', W), ('Height', 1500), ('BackColor', KOYU), ('Name', 'rctBant'), ('Tag', q('tema')),
                          ('BackThemeColorIndex', -1)], tab=False)
    f._ekle('LOGO_BUYUK', [('Name', 'imgLogo')], tab=False)
    f._ekle('TextBox', [('Enabled', 'NotDefault'), ('Locked', 'NotDefault'), ('TabStop', 'NotDefault'),
                        ('OldBorderStyle', 0), ('OverlapFlags', 215), ('TextAlign', 1), ('BackStyle', 0),
                        ('IMESentenceMode', 3), ('Left', 1750), ('Top', 300), ('Width', 9500), ('Height', 600),
                        ('FontSize', 22), ('FontWeight', 700), ('ForeColor', BEYAZ), ('Name', 'txtMarka'),
                        ('ControlSource', q('=FirmaAdiBuyuk()')), ('FontName', q('Segoe UI')), ('Tag', q('tema')),
                        ('ThemeFontIndex', -1), ('ForeThemeColorIndex', -1)])
    f.etiket('lblAltBaslik', 'ZEYTİNYAĞI ÜRETİM OTOMASYONU', 1800, 880, 7000, 400, 13, True, ALTIN, tag='tema')
    f.etiket('lblSezon', '', 10500, 950, 4200, 360, 11, True, ALTIN, hiza=3, tag='tema', kontrol=False)
    f.cizgi('rctCizgi', 0, 1500, W, 60, ALTIN)
    dugmeler = [
        [('btnMalKabul', 'Mal Kabul', 'frm_MalKabul', 'yesil'), ('btnUretim', 'Üretim', 'frm_Uretim', 'yesil'),
         ('btnTeslim', 'Yağ Teslim', 'frm_CicerTeslim', 'yesil'), ('btnMusteri', 'Müşteriler', 'frm_CicerMusteri', 'yesil'),
         ('btnCari', 'Cari Hareketler', 'frm_CicerCari', 'yesil')],
        [('btnKasa', 'Kasa / Banka', 'frm_CicerKasa', 'yesil'), ('btnStok', 'Stok Hareketleri', 'frm_CicerStok', 'yesil'),
         ('btnUrun', 'Ürün Kartları', 'frm_CicerUrun', 'yesil'), ('btnAlimSatim', 'Alım / Satım', 'frm_CicerAlimSatim', 'yesil'),
         ('btnRaporlar', 'Raporlar', 'frm_Raporlar', 'altin')],
        [('btnPersonel', 'Personel', 'frm_CicerPersonel', 'yesil'), ('btnKullanicilar', 'Kullanıcılar', 'frm_Kullanicilar', 'acik'),
         ('btnAyarlar', 'Ayarlar', 'frm_Ayarlar', 'acik'), ('btnBidon', 'Bidon Sorgula', 'frm_BidonSorgu', 'yesil')]]
    bw, bh, gap, x0, y0 = 2700, 850, 200, 350, 1850
    for i, satir in enumerate(dugmeler):
        for j, (ad, metin, form, stil) in enumerate(satir):
            f.dugme(ad, metin, x0 + j * (bw + gap), y0 + i * (bh + 150), bw, bh, tik='=MenuAc("%s")' % form,
                    stil=stil, boyut=12)
    y = y0 + 3 * (bh + 150) + 250
    f.etiket('lblOturum', '', 450, y, 6000, 330, 11, True, KOYU, kontrol=False)
    f.etiket('lblAltBilgi', 'Geliştirici: Ali Apaydın', 450, y + 350, 6000, 300, 10, renk=GRI_METIN)
    f.dugme('btnHakkinda', 'Hakkında', 8500, y, 1800, 600, tik='=MenuAc("frm_Hakkinda")', stil='altin')
    f.dugme('btnOturum', 'Oturumu Kapat', 10400, y, 2350, 600, tik='=OturumuKapat()', stil='gri')
    f.dugme('btnCikis', 'Çıkış', 12850, y, 1800, 600, tik='=AktifFormuKapat()', stil='gri')
    f.H = y + 900
    return f


# ---------------------------------------------------------------
def ayarlar():
    W = 15000
    f = Form('frm_Ayarlar', 'Ayarlar', W, 10500, onload='=AyarlarYukle()', bant='AYARLAR')
    f.bolum('lblB1', 'FİRMA BİLGİLERİ  (başlıklarda ve raporlarda görünür)', 300, 850, 7000)
    f.alan('Firma Adı', 'txtFirmaAdi', 300, 1250, 1900, 5000)
    f.alan('Telefon', 'txtFirmaTelefon', 300, 1650, 1900, 2600)
    f.alan('Adres', 'txtFirmaAdres', 300, 2050, 1900, 5000)
    f.bolum('lblB2', 'ÜRETİM VE SEZON', 300, 2600, 7000)
    f.alan('Hakyağı Oranı (%)', 'txtHakyagiOrani', 300, 3000, 2300, 1300, hiza=3)
    f.alan('1 kg Yağ Fiyatı (TL)', 'txtYagFiyati', 300, 3400, 2300, 1300, hiza=3, bicim='#,##0.00')
    f.etiket('lblAktifSezon', 'Aktif Sezon', 300, 3830, 2240)
    f.acilir('cmbAktifSezon', 2600, 3800, 1600, '')
    f.etiket('lblSezonNot', '(sezon 1 Eylül\'de başlar)', 4300, 3840, 3000, boyut=9, renk=GRI_METIN)
    f.etiket('lblNot1', 'Sıkım ücreti = çıkan yağ × hakyağı oranı × 1 kg yağ fiyatı.', 300, 4250, 6900, boyut=9,
             renk=GRI_METIN)
    f.etiket('lblNot2', 'Oran ve fiyat değişince yalnızca yeni açılan partilere uygulanır.', 300, 4500, 6900, boyut=9,
             renk=GRI_METIN)
    f.dugme('btnAyarKaydet', 'Ayarları Kaydet', 300, 4900, 2400, tik='=AyarlarKaydet()', stil='yesil')
    f.bolum('lblB3', 'YÖNETİCİ ŞİFRESİ', 300, 5600, 7000)
    f.alan('Mevcut Şifre', 'txtEskiSifre', 300, 6000, 2300, 2200, girisMaskesi='Password')
    f.alan('Yeni Şifre', 'txtYeniSifre', 300, 6400, 2300, 2200, girisMaskesi='Password')
    f.alan('Yeni Şifre (tekrar)', 'txtYeniSifre2', 300, 6800, 2300, 2200, girisMaskesi='Password')
    f.dugme('btnSifre', 'Şifreyi Değiştir', 5000, 6750, 2400, tik='=SifreDegistir()', stil='gri')
    # Sağ sütun: hesaplar
    X = 7800
    f.bolum('lblB4', 'KASA VE BANKA HESAPLARI', X, 850, 6900)
    f.liste('lstHesaplar', X, 1250, 6900, 1650, 'SELECT * FROM qry_HesapListe;', 6, '0;2100;800;1500;2500;0',
            ciftTik='=HesapListedenSec()')
    f.alan('Hesap Adı', 'txtHesapAdi', X, 3050, 1400, 3000)
    f.etiket('lblTur', 'Tür', 12350, 3080, 450)
    f.acilir('cmbHesapTuru', 12850, 3050, 1850, 'Nakit;Banka')
    f.alan('Banka', 'txtHesapBanka', X, 3450, 1400, 3000)
    f.alan('IBAN', 'txtHesapIBAN', X, 3850, 1400, 5500)
    f.kutu('txtHesapID', 100, 250, 100, gorunur=False, tabstop=False)
    f.dugme('btnHesapKaydet', 'Hesabı Kaydet', X, 4350, 2100, tik='=HesapKaydet()', stil='yesil')
    f.dugme('btnHesapSil', 'Hesabı Sil', X + 2200, 4350, 1800, tik='=HesapSil()', stil='kirmizi')
    f.dugme('btnHesapTemizle', 'Temizle', X + 4100, 4350, 1500, tik='=HesapTemizle()', stil='gri')
    f.bolum('lblB5', 'YEDEKLEME', X, 5000, 6900)
    f.dugme('btnYedekAl', 'Yedek Al', X, 5400, 3350, tik='=YedekEkraniAc()', stil='yesil')
    f.dugme('btnGeriYukle', 'Yedekten Geri Yükle', X + 3450, 5400, 3450, tik='=GeriYukleEkraniAc()', stil='altin')
    f.etiket('lblSonYedek', '', X, 5950, 6900, h=520, boyut=9, renk=GRI_METIN, kontrol=False)
    f.bolum('lblB6', 'YÖNETİCİ ARAÇLARI', X, 6600, 6900)
    f.dugme('btnKaynak', 'Kaynakları Dışa Aktar', X, 7000, 3350, tik='=KaynakAktarDugme()', stil='acik')
    f.dugme('btnYeniden', 'Kayıtları Yeniden Oluştur', X + 3450, 7000, 3450, tik='=KayitlariYenidenOlustur()', stil='gri')
    f.dugme('btnGelistirici', 'Geliştirici Modu (Shift)', X, 7550, 3350, tik='=GelistiriciModu()', stil='gri')
    f.dugme('btnCariYonetim', 'Cari İşlem Yönetimi', X + 3450, 7550, 3450, tik='=CariYonetimiAc()', stil='kirmizi')
    f.bolum('lblB7', 'KULLANIM DURUMU', 300, 7450, 7000)
    f.etiket('lblLisans', '', 300, 7850, 7200, h=300, boyut=9, renk=GRI_METIN, kontrol=False)
    f.bolum('lblB8', 'GÜNCELLEME', 300, 8350, 7000)
    f.etiket('lblGuncelleme', '', 300, 8750, 14400, h=300, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnGuncelle', 'Güncellemeleri Denetle', 300, 9100, 3200, h=420, tik='=GuncellemeElleDenetle()',
            stil='yesil', boyut=10)
    f.dugme('btnGuncelleBilgi', 'Güncelleme ve Güvenlik Bilgisi', 3600, 9100, 3600, h=420,
            tik='=GuncellemeBilgisiAc()', stil='gri', boyut=10)
    f.etiket('lblVeriYolu', '', 300, 9850, 11800, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnKapat', 'Kapat', 13200, 9750, 1500, tik='=AktifFormuKapat()', stil='gri')
    return f


# ---------------------------------------------------------------
def kasa():
    f = Form('frm_CicerKasa', 'Kasa / Banka Hareketleri', 15800, 10200, onload='=KasaFormYukle()',
             bant='KASA / BANKA HAREKETLERİ')
    f.etiket('lblKasa', 'Hesap', 300, 930, 1100, kalin=True)
    f.acilir('cmbKasa', 1500, 900, 3600,
             "SELECT KasaID, KasaAdi & IIf(Nz(KasaTuru,'Nakit')='Banka','  (Banka)','') AS Hesap FROM tbl_Kasa "
             "WHERE Aktif=True ORDER BY IIf(Nz(KasaTuru,'Nakit')='Nakit',0,1), KasaAdi;",
             tablo=True, sutun=2, genislikler='0;3600', sonra='=KasaHesapDegisti()', kalin=True)
    f.etiket('lblBakiye', 'Hesap Bakiyesi', 5300, 930, 1620)
    f.kutu('txtKasaBakiye', 6950, 900, 1900, salt=True, kalin=True, hiza=3, bicim='#,##0.00')
    f.etiket('lblAcilis', 'Açılış Bakiyesi', 9150, 930, 1620)
    f.kutu('txtKasaAcilis', 10800, 900, 1500, hiza=3, bicim='#,##0.00')
    f.dugme('btnAcilis', 'Açılışı Kaydet', 12400, 870, 2000, h=400, tik='=KasaAcilisGuncelle()', stil='gri', boyut=10)
    f.cizgi('rctAyrac', 300, 1430, 15200)
    f.bolum('lblB1', 'HAREKET', 300, 1550)
    f.alan('Tarih', 'txtTarih', 300, 1950, 1200, 1500, bicim='dd\\.mm\\.yyyy')
    f.alanAcilir('Hareket', 'cmbHareketTuru', 3300, 1950, 1000, 1600, 'Tahsilat;Ödeme')
    f.alanAcilir('Yöntem', 'cmbOdemeYontemi', 6200, 1950, 1000, 1600, 'Nakit;Havale;Kart;EFT;Çek', sinirli=False)
    f.alan('Tutar', 'txtTutar', 9100, 1950, 800, 1600, hiza=3, bicim='#,##0.00', kalin=True)
    f.alanAcilir('Müşteri', 'cmbMusteri', 300, 2370, 1200, 3500, MUSTERI_SQL, tablo=True, sutun=2, genislikler='0;3500',
                 sonra='=KasaMusteriSecildi()')
    f.etiket('lblParti', 'Parti', 5300, 2400, 640)
    f.acilir('cmbParti', 6000, 2370, 2300, 'SELECT PartiNo FROM tbl_Parti WHERE 1=0;', tablo=True, sutun=4,
             genislikler='0;900;1100;1300', listeGen=3500, basliklar=True)
    f.alan('Açıklama', 'txtAciklama', 8600, 2370, 1100, 5800)
    f.etiket('lblIpucu', 'Sonradan gelen havaleyi borcu olan partiye bağlamak için müşteri ve parti seçin; tutar partinin kalan borcundan düşer.',
             300, 2790, 15000, boyut=9, renk=GRI_METIN)
    f.kutu('txtKasaHareketID', 100, 250, 100, gorunur=False, tabstop=False)
    x, t = 300, 3150
    for ad, metin, w, tik, stil in [
        ('btnYeni', 'Yeni Kayıt', 1600, '=KasaYeni()', 'altin'),
        ('btnKaydet', 'Kaydet', 1400, '=KasaHareketKaydet()', 'yesil'),
        ('btnGuncelle', 'Güncelle', 1500, '=KasaHareketGuncelle()', 'yesil'),
        ('btnSil', 'Sil', 1100, '=KasaHareketSil()', 'kirmizi'),
        ('btnTemizle', 'Temizle', 1400, '=KasaTemizle()', 'gri'),
        ('btnKapat', 'Kapat', 1300, '=AktifFormuKapat()', 'gri')]:
        f.dugme(ad, metin, x, t, w, tik=tik, stil=stil)
        x += w + 100
    f.alan('Başlangıç', 'txtBaslangic', 300, 3850, 1200, 1500, bicim='dd\\.mm\\.yyyy')
    f.alan('Bitiş', 'txtBitis', 3300, 3850, 700, 1500, bicim='dd\\.mm\\.yyyy')
    f.dugme('btnFiltre', 'Tarih Filtrele', 5700, 3810, 1900, h=410, tik='=KasaFiltrele()', stil='acik', boyut=10)
    f.dugme('btnTumu', 'Tümü', 7700, 3810, 1100, h=410, tik='=KasaTumu()', stil='gri', boyut=10)
    f.liste('lstHareketler', 300, 4400, 15200, 5600, 'SELECT * FROM qry_KasaEkstre WHERE 1=0;', 14,
            '0;1050;0;2200;700;1000;900;3900;1250;1250;1350;1100;0;0', ciftTik='=KasaListedenSec()')
    return f


# ---------------------------------------------------------------
# YEDEKLEME
# ---------------------------------------------------------------
KIRMIZI_METIN = 3158192
KAPANIS_KODU = """
Option Compare Database
Option Explicit

' Gizli form: Access penceresi X ile kapatilirken cikis sorusunu gosterir (bkz. modYedek)
' Program gorunumunde ayni zamanlayici Access penceresinin boyutunu izler ve
' pencere kucultulup buyutuldugunde acik ekranlari ortalar (bkz. modGiris.PencereIzle)
' ve saatte bir kullanim (lisans) kontrolunu tekrarlar (bkz. modLisans.LisansSureliDenetim)
Private CikisBekliyor As Boolean

Private Sub Form_Unload(Cancel As Integer)
    If Not CikisOnaylandi() Then
        Cancel = True
        CikisBekliyor = True
        Me.TimerInterval = 150
    End If
End Sub

Private Sub Form_Timer()
    If CikisBekliyor Then
        CikisBekliyor = False
        Me.TimerInterval = 0
        CikisSor
        Me.TimerInterval = PencereIzlemeAraligi()
    Else
        PencereIzle
        LisansSureliDenetim
    End If
End Sub
"""


def kucuk_baslik(f, metin):
    f._ekle('Label', [('BackStyle', 1), ('OverlapFlags', 93), ('TextAlign', 1), ('Left', 0), ('Top', 0),
                      ('Width', f.W), ('Height', 560), ('FontSize', 13), ('FontWeight', 700), ('LeftMargin', 300),
                      ('TopMargin', 110), ('BackColor', KOYU), ('ForeColor', BEYAZ), ('Name', 'lblBaslik'),
                      ('Caption', q(metin)), ('FontName', q('Segoe UI')), ('ThemeFontIndex', -1),
                      ('BackThemeColorIndex', -1), ('ForeThemeColorIndex', -1)], tab=False)
    f.cizgi('rctCizgi', 0, 560, f.W, 45, ALTIN)


def cikis():
    W = 7400
    f = Form('frm_Cikis', 'Çıkış', W, 2900, onload='=CikisFormYukle()', popup=True, modal=True, kenarlik=3,
             minmax=False)
    kucuk_baslik(f, 'ÇIKIŞ')
    f.etiket('lblSoru', 'Programdan çıkmak istiyor musunuz?', 400, 850, 6600, h=360, boyut=12, kalin=True)
    f.etiket('lblSonYedek', '', 400, 1300, 6600, h=520, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnEvet', 'Evet, Çık', 400, 2050, 1800, tik='=CikisEvet()', stil='kirmizi')
    f.dugme('btnYedek', 'Yedek Alıp Kapat', 2300, 2050, 2800, tik='=CikisYedekle()', stil='yesil')
    f.dugme('btnHayir', 'Hayır', 5200, 2050, 1800, tik='=CikisHayir()', stil='gri')
    return f


def yedek():
    W = 11400
    f = Form('frm_Yedek', 'Yedek Al', W, 7500, onload='=YedekFormYukle()', bant='YEDEK AL', popup=True,
             modal=True, kenarlik=3, minmax=False)
    f.etiket('lblAciklama', "Veri dosyası seçtiğiniz sürücüde 'ApaydinOtomasyon_Yedek' klasörüne tarihli adla "
             "kopyalanır. Klasör yoksa oluşturulur; eski yedekler silinmez.", 300, 850, 10800, h=520, boyut=9,
             renk=GRI_METIN, kontrol=False)
    f.bolum('lblB1', 'YEDEĞİN ALINACAĞI YER', 300, 1450, 6000)
    f.liste('lstSuruculer', 300, 1850, 10800, 2550, '', 6, '0;900;3300;2300;1700;1100', tik='=HedefGoster()',
            degerListesi=True, boyut=10)
    f.dugme('btnYenile', 'Sürücüleri Yenile', 300, 4550, 2500, h=400, tik='=SuruculeriListele()', stil='acik',
            boyut=10)
    f.dugme('btnKlasor', 'Klasör Seç...', 2900, 4550, 2000, h=400, tik='=YedekKlasorSec()', stil='gri', boyut=10)
    f.etiket('lblUyari', '', 5100, 4560, 6000, h=420, boyut=9, renk=KIRMIZI_METIN, kontrol=False)
    f.etiket('lblHedef', '', 300, 5100, 10800, h=760, boyut=9, kontrol=False)
    f.etiket('lblSonYedek', '', 300, 5950, 10800, h=300, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnYedekle', 'Yedeği Al', 6200, 6600, 3000, tik='=YedekAl()', stil='yesil')
    f.dugme('btnVazgec', 'Vazgeç', 9300, 6600, 1800, tik='=YedekVazgec()', stil='gri')
    return f


def geri_yukle():
    W = 12400
    f = Form('frm_GeriYukle', 'Yedekten Geri Yükle', W, 9000, onload='=GeriYukleFormYukle()',
             bant='YEDEKTEN GERİ YÜKLE', popup=True, modal=True, kenarlik=3, minmax=False)
    f.etiket('lblAciklama', "Takılı flaş bellekler, bu bilgisayardaki sürücüler ve seçtiğiniz klasörler "
             "'ApaydinOtomasyon_Yedek' klasörü için taranır. Yüklenen yedek mevcut verinin yerine geçer; mevcut "
             "veri silinmez, bu bilgisayardaki Yedek klasörüne taşınır.", 300, 850, 11800, h=520, boyut=9,
             renk=GRI_METIN, kontrol=False)
    f.bolum('lblB1', 'ÖNERİLEN YEDEK  (en güncel)', 300, 1450, 6000)
    f.cerceve('rctOneri', 300, 1850, 11800, 1050, arka=SALT)
    f.etiket('lblOneri', '', 500, 1950, 8500, h=400, boyut=12, kalin=True, kontrol=False)
    f.etiket('lblOneriYol', '', 500, 2380, 8500, h=480, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnOneriYukle', 'Bu Yedeği Yükle', 9200, 2100, 2700, tik='=OneriYukle()', stil='yesil')
    f.bolum('lblSayi', 'DİĞER YEDEKLER', 300, 3200, 6000)
    f.liste('lstYedekler', 300, 3600, 11800, 3700, '', 5, '0;1900;3400;4300;1100', ciftTik='=SeciliYukle()',
            degerListesi=True, boyut=10)
    f.dugme('btnSeciliYukle', 'Seçili Yedeği Yükle', 300, 7500, 3000, tik='=SeciliYukle()', stil='altin')
    f.dugme('btnTara', 'Yeniden Tara', 3400, 7500, 2000, tik='=YedekleriTara()', stil='gri')
    f.dugme('btnKlasor', 'Klasör Seç...', 5500, 7500, 2000, tik='=GeriYukleKlasorSec()', stil='gri')
    f.dugme('btnKapat', 'Kapat', 10500, 7500, 1600, tik='=GeriYukleKapat()', stil='gri')
    f.etiket('lblNot', 'Listeden daha eski bir yedek seçerseniz yüklemeden önce uyarı gösterilir.', 300, 8200,
             11800, boyut=9, renk=GRI_METIN, kontrol=False)
    return f


def kapanis():
    f = Form('frm_Kapanis', 'Kapanış', 3000, 600, kod=KAPANIS_KODU, olaylar=['OnUnload', 'OnTimer'])
    f.etiket('lblBilgi', 'Çıkış kontrolü', 100, 100, 2800, kontrol=False)
    return f


def kilit():
    W = 9400
    f = Form('frm_Kilit', 'Program Kullanıma Kapalı', W, 5400, onload='=KilitFormYukle()',
             bant='PROGRAM KULLANIMA KAPALI', popup=True, modal=True, kenarlik=3, minmax=False)
    f.etiket('lblMesaj', '', 400, 950, 8600, h=1250, boyut=12, kalin=True, renk=KIRMIZI_METIN, kontrol=False)
    f.etiket('lblIletisim', '', 400, 2300, 8600, h=650, boyut=11, kontrol=False)
    f.etiket('lblKod', '', 400, 3050, 8600, h=320, boyut=10, kalin=True, kontrol=False)
    f.etiket('lblDurum', '', 400, 3400, 8600, h=320, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnTekrar', 'Tekrar Dene', 400, 4400, 2200, tik='=KilitTekrarDene()', stil='acik')
    f.dugme('btnYedek', 'Yedek Al', 2700, 4400, 2000, tik='=KilitYedekAl()', stil='yesil')
    f.dugme('btnCikis', 'Çıkış', 7200, 4400, 1800, tik='=KilitCikis()', stil='kirmizi')
    return f


def guncelleme_bilgi():
    W = 11600
    f = Form('frm_GuncellemeBilgi', 'Güncelleme ve Güvenlik Bilgisi', W, 9300, onload='=GuncellemeBilgiYukle()',
             bant='GÜNCELLEME VE GÜVENLİK BİLGİSİ', popup=True, modal=True, kenarlik=3, minmax=False)
    y = 850
    f.bolum('lblB1', 'GÜNCELLEME NASIL YAPILIR', 300, y, 8000)
    f.etiket('lblMetin1', 'Program her açılışta yeni sürüm olup olmadığını denetler. Zorunlu güncellemeler sorulmadan, '
             'diğerleri onayınızla kurulur. Güncelleme sırasında program kapanır; program klasörüne yazılan küçük bir '
             'yardımcı betik (Guncelle.vbs) eski sürümü Yedek klasörüne alır, yenisini yerine koyar ve programı yeniden '
             'açar. Verileriniz değişmez.', 300, y + 380, 11000, h=900, boyut=10, kontrol=False)
    y = 2250
    f.bolum('lblB2', 'ANTİVİRÜS UYARISI', 300, y, 8000)
    f.etiket('lblMetin2', 'Bazı antivirüs programları indirilen yeni sürümü ya da Guncelle.vbs betiğini yanlışlıkla '
             'engelleyebilir veya silebilir. Güncelleme yapılamazsa program klasörünü antivirüsün dışlama '
             '(istisna) listesine ekleyin.', 300, y + 380, 11000, h=650, boyut=10, renk=KIRMIZI_METIN, kontrol=False)
    f.etiket('lblMetin3', 'Windows Güvenliği (Defender):  Virüs ve tehdit koruması  >  Ayarları yönet  >  Dışlamalar: '
             'Dışlama ekle veya kaldır  >  Dışlama ekle  >  Klasör  >  aşağıdaki klasörü seçin. '
             'Başka bir antivirüs kullanıyorsanız "İstisnalar" ya da "Dışlamalar" bölümüne aynı klasörü ekleyin.',
             300, y + 1080, 11000, h=650, boyut=10, kontrol=False)
    y = 4150
    f.etiket('lblKlasor', 'Program klasörü', 300, y + 30, 1900, kalin=True)
    f.kutu('txtKlasor', 2200, y, 9100, salt=True)
    f.dugme('btnDefender', "Windows Güvenliği'ni Aç", 2200, y + 500, 3300, h=420, tik='=WindowsGuvenligiAc()',
            stil='yesil', boyut=10)
    f.dugme('btnKlasorAc', 'Klasörü Aç', 5600, y + 500, 1900, h=420, tik='=ProgramKlasorunuAc()', stil='gri',
            boyut=10)
    y = 5400
    f.bolum('lblB3', '"İÇERİĞİ ETKİNLEŞTİR" UYARISI', 300, y, 8000)
    f.etiket('lblMetin4', 'Güncellemeden sonra Access sarı "İçeriği Etkinleştir" çubuğunu gösterirse program klasörünü '
             'güvenilen konum olarak ekleyin:  Dosya  >  Seçenekler  >  Güven Merkezi  >  Güven Merkezi Ayarları  >  '
             'Güvenilen Konumlar  >  Yeni konum ekle  >  yukarıdaki klasör ("Bu konumun alt klasörlerine de güvenilsin" '
             'işaretli).', 300, y + 380, 11000, h=900, boyut=10, kontrol=False)
    y = 6800
    f.bolum('lblB4', 'GERİ DÖNÜŞ', 300, y, 8000)
    f.etiket('lblMetin5', 'Her güncellemede önceki sürüm Yedek klasörüne "ApaydinOtomasyon_eski_tarih" adıyla saklanır. '
             'Yeni sürümde sorun olursa yazılımcıya haber verin.', 300, y + 380, 11000, h=650, boyut=10, kontrol=False)
    f.dugme('btnKapat', 'Kapat', 9700, 8550, 1600, tik='=GuncellemeBilgiKapat()', stil='gri')
    return f


# ---------------------------------------------------------------
def cari_yonetim():
    W = 15800
    f = Form('frm_CariYonetim', 'Cari İşlem Yönetimi', W, 10250, onload='=CariYonYukle()',
             bant='CARİ İŞLEM YÖNETİMİ')
    # Sol: cari listesi
    f.bolum('lblB1', 'CARİLER', 300, 850, 5000)
    f.etiket('lblAra', 'Ara', 300, 1280, 520)
    f.kutu('txtAra', 850, 1250, 4450, degisince='=CariYonAra()')
    f.liste('lstCariler', 300, 1700, 5000, 8050, '', 4, '0;2550;1300;1100', tik='=CariYonSecildi()')
    # Sağ: seçili carinin bilgileri ve kayıtları
    X, R = 5600, 9900
    f.bolum('lblB2', 'SEÇİLİ CARİ', X, 850, 5000)
    f.etiket('lblCari', '', X, 1220, R, h=400, boyut=13, kalin=True, kontrol=False)
    f.etiket('lblCariDetay', '', X, 1640, R, boyut=9, renk=GRI_METIN, kontrol=False)
    f.etiket('lblOzet', '', X, 1960, R, boyut=10, kontrol=False)
    f.etiket('lblGorunum', 'Gösterilen kayıtlar', X, 2430, 2000)
    f.acilir('cmbGorunum', X + 2050, 2400, 3000,
             'Cari Hareketler;Partiler;Kasa / Banka;Alım / Satım;Stok Hareketleri', sonra='=CariYonGorunum()')
    f.liste('lstKayitlar', X, 2850, R, 3950, '', 1, '0')
    # Silme
    f.bolum('lblB3', 'CARİYİ TÜMÜYLE SİL', X, 6980, 5000)
    f.etiket('lblEtki', '', X, 7340, R, h=980, boyut=9, renk=KIRMIZI_METIN, kontrol=False)
    f.alan('Onay için carinin adı', 'txtOnayAd', X, 8420, 2500, 3900)
    f.alan('Yönetici şifreniz', 'txtSifre', X, 8840, 2500, 2300, girisMaskesi='Password')
    f.dugme('btnSil', 'Cariyi Tümüyle Sil', 12300, 8400, 3200, h=760, tik='=CariTumuyleSil()', stil='kirmizi')
    f.etiket('lblNot', 'Silmeden önce otomatik yedek alınır. Silme bitince veri dosyası temizlenir ve program '
             'yeniden başlar.', X, 9330, R, boyut=9, renk=GRI_METIN, kontrol=False)
    f.dugme('btnKapat', 'Kapat', 14000, 9700, 1500, h=420, tik='=AktifFormuKapat()', stil='gri', boyut=10)
    return f


# ---------------------------------------------------------------
def bidon_sorgu():
    """Bidon no (veya müşteri / parti no) ile hangi bidonun kimde olduğunu bulma ekranı."""
    W = 15800
    f = Form('frm_BidonSorgu', 'Bidon Sorgula', W, 10250, onload='=BidonSorguYukle()', bant='BİDON SORGULA')
    f.bolum('lblB1', 'ARA', 300, 850, 4000)
    f.etiket('lblSezon', '', 11500, 860, 4000, kalin=True, renk=ALTIN, hiza=3, kontrol=False)
    f.etiket('lblAra', 'Bidon No', 300, 1280, 1000)
    f.kutu('txtAra', 1350, 1250, 2600, h=360, degisince='=BidonSorguAra()', sonra='=BidonSorguAra()', kalin=True,
           boyut=11)
    f.etiket('lblKapsam', 'Sezon', 4250, 1280, 700)
    f.acilir('cmbSezon', 4950, 1250, 2000, 'Bu Sezon;Tüm Sezonlar', sonra='=BidonSorguAra()')
    f.etiket('lblDurum', 'Durum', 7250, 1280, 700)
    f.acilir('cmbDurum', 8000, 1250, 2600, 'Tümü;Teslim Bekleyenler;Teslim Edilenler', sonra='=BidonSorguAra()')
    f.dugme('btnTemizle', 'Temizle', 10900, 1210, 1400, h=420, tik='=BidonSorguTemizle()', stil='gri', boyut=10)
    f.dugme('btnKapat', 'Kapat', 14000, 1210, 1500, h=420, tik='=AktifFormuKapat()', stil='gri', boyut=10)
    f.etiket('lblIpucu', 'Bidon numarasını yazın (ör. 125). Müşteri adı veya parti no ile de arayabilirsiniz. '
             'Satıra çift tıklayınca parti Mal Kabul ekranında açılır.', 300, 1750, 15200, boyut=9, renk=GRI_METIN,
             kontrol=False)
    f.etiket('lblSonuc', '', 300, 2100, 15200, kalin=True, kontrol=False)
    f.liste('lstBidon', 300, 2500, 15200, 7500, 'SELECT * FROM qry_BidonSorgu WHERE 1=0;', 14,
            '0;0;1100;2800;1500;1000;1300;1100;2400;1300;2600;0;0;0', ciftTik='=BidonSorguSec()')
    return f

if __name__ == '__main__':
    for fn in (mal_kabul, uretim, teslim, hizli_cari, ana_menu, ayarlar, kasa, cikis, yedek, geri_yukle,
               kapanis, kilit, guncelleme_bilgi, cari_yonetim, bidon_sorgu):
        frm = fn()
        print(frm.yaz(HEDEF))
