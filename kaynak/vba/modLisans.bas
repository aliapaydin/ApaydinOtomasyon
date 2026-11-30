Option Compare Database
Option Explicit

' =============================================================
' KULLANIM (LİSANS) KONTROLÜ   (form: frm_Kilit)
' -------------------------------------------------------------
' Program her açılışta (ve oturum kapatılıp giriş ekranına
' dönüldüğünde) apaydin_otomasyon/lisans.txt dosyasını okur:
'   1. Herkese açık aliapaydin/app_licenses deposundan, anahtarsız.
'   2. Okunamazsa (depo henüz gizliyse) aynı depodan eski okuma
'      anahtarıyla. Tüm kurulumlar 3.5'e geçip eski anahtar GitHub'da
'      iptal edilince bu adım kendiliğinden devre dışı kalır ve sonraki
'      sürümde koddan silinir.
' Dosyayı okumak gizli değildir; programı kapatma / güncelleme yayınlama
' yetkisi dosyayı DEĞİŞTİREBİLEN GitHub hesabındadır. Bu yüzden dosyaya
' müşteri adı veya kişisel not yazılmaz, yalnızca kurulum kodları yazılır.
'
' Dosya biçimi:
'
'   HERKES = acik                 tüm kurulumlar için durum
'   AO-7K3M9P = kapali | mesaj    tek kurulum için durum (HERKES'in yerine geçer)
'   MESAJ = ...                   program kapalıyken gösterilecek mesaj
'   ILETISIM = ...                mesajın altındaki iletişim bilgisi
'
' Lisans kodu her kurulumda ilk açılışta üretilir ve Ayarlar ekranında
' görünür. Okunan durum veri dosyasına (tbl_Ayarlar) yazılır:
'   - Dosyaya ulaşılamazsa son bilinen durum geçerlidir; kapatılmış bir
'     kurulum internet kesilince açılmaz.
'   - Son başarılı kontrolden bu yana 7 günden (7 x 24 saat) fazla
'     geçtiyse giriş durdurulur.
'   - Program açık kaldıkça kontrol saatte bir tekrarlanır (gizli
'     frm_Kapanis zamanlayıcısı); kapanırsa kilit ekranı açılır.
'   - Görülen en geç saat (LisansSonGorulen) saklanır: bilgisayarın
'     saati bundan 2 saatten fazla geri alınmışsa program kilitlenir;
'     süre de bu en geç saate göre hesaplanır. İnternetten başarılı bir
'     kontrol bu kaydı sıfırlar (saat düzeltilince kilit kalkar).
'   - Kontrol sırasında beklenmedik bir hata olursa son bilinen duruma
'     göre karar verilir; o da değerlendirilemezse program açılmaz.
' Program kapalıyken yalnızca "Tekrar Dene", "Yedek Al" ve "Çıkış"
' kullanılabilir; müşteri kendi verisinin yedeğini her zaman alabilir.
'
' Geliştirici anahtarı: program klasöründe geçerli bir
' "gelistirici.anahtar" dosyası varsa lisans kontrolü hiç yapılmaz.
' Kodda yalnızca anahtarın SHA-256 özeti durur; dosya olmadan
' bu özetten anahtar üretilemez.
' =============================================================

Private Const DEPO As String = "aliapaydin/app_licenses"       ' herkese açık; anahtarsız okunur
Private Const DOSYA As String = "apaydin_otomasyon/lisans.txt"
Private Const DAL As String = "main"
Private Const ANAHTAR_DOSYASI As String = "gelistirici.anahtar"
' ESKİ okuma anahtarının karıştırılmış hali (yalnızca geçiş dönemi; iptal edilecek)
Private Const JETON_KODU As String = "26191511110B313F151B3250423B2B2374252D20540F0678062B142303375737252F1734015E1E091F283933254D21040F35513B035E2222421F2731343202023713230F2E0B37291E5C0A19384C242F13202B20503A0415070B0C3509"
Private Const ANAHTAR_OZETI As String = "4852496fcbe7e1a423bf967e8d9ae852182004a97ff3088cca46ed5bfb0d691e"
Private Const CEVRIMDISI_GUN As Long = 7
Private Const ZAMAN_ASIMI As Single = 6
Private Const DENETIM_DAKIKA As Long = 60          ' program açıkken kontrol aralığı
Private Const SAAT_TOLERANSI As Double = 2 / 24    ' saat geri alma toleransı (yaz saati, küçük düzeltmeler)

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function CryptAcquireContextW Lib "advapi32" (ByRef phProv As LongPtr, ByVal pszContainer As LongPtr, _
    ByVal pszProvider As LongPtr, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptCreateHash Lib "advapi32" (ByVal hProv As LongPtr, ByVal Algid As Long, _
    ByVal hKey As LongPtr, ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
Private Declare PtrSafe Function CryptHashData Lib "advapi32" (ByVal hHash As LongPtr, ByRef pbData As Byte, _
    ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32" (ByVal hHash As LongPtr, ByVal dwParam As Long, _
    ByRef pbData As Byte, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32" (ByVal hHash As LongPtr) As Long
Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32" (ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long

Private LisansAcildi As Boolean
Private AnahtarDurumu As Long          ' 0 bakılmadı, 1 geçerli, 2 yok / geçersiz
Private SonOkumaBasarili As Boolean
Private SonDenetim As Date             ' bu oturumdaki son lisans kontrolü (saatlik denetim için)
Private Denetimde As Boolean

' ---------------------------------------------------------------
' Yardımcılar
' ---------------------------------------------------------------
Private Function IsoSimdi() As String
    IsoSimdi = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function

Private Function IsoTarihOku(ByVal s As String) As Date
    On Error Resume Next
    IsoTarihOku = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + _
                  TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
End Function

Private Sub AyarKisa(ByVal anahtar As String, ByVal deger As String)
    AyarYaz anahtar, Left$(deger, 250)
End Sub

Public Function LisansKodu() As String
    Dim k As String
    k = Ayar("LisansKodu")
    If k = "" Then
        k = YeniLisansKodu()
        AyarYaz "LisansKodu", k
    End If
    LisansKodu = k
End Function

Private Function YeniLisansKodu() As String
    Dim harfler As String, i As Long, s As String
    harfler = "ABCDEFGHJKLMNPRSTUVYZ23456789"
    Randomize
    For i = 1 To 6
        s = s & Mid$(harfler, Int(Rnd * Len(harfler)) + 1, 1)
    Next
    YeniLisansKodu = "AO-" & s
End Function

' ---------------------------------------------------------------
' Geliştirici anahtarı
' ---------------------------------------------------------------
Private Function Sha256Hex(ByVal metin As String) As String
    Dim b() As Byte
    b = StrConv(metin, vbFromUnicode)
    Sha256Hex = Sha256Bayt(b)
End Function

' Bayt dizisinin SHA-256 özeti (küçük harf onaltılık). Güncellemede dosya doğrulamak için de kullanılır.
Public Function Sha256Bayt(ByRef b() As Byte) As String
    Dim hProv As LongPtr, hHash As LongPtr, h(0 To 31) As Byte, n As Long, i As Long, s As String
    If CryptAcquireContextW(hProv, 0, 0, 24, &HF0000000) = 0 Then Exit Function   ' PROV_RSA_AES, VERIFYCONTEXT
    If CryptCreateHash(hProv, &H800C&, 0, 0, hHash) <> 0 Then                     ' CALG_SHA_256
        If UBound(b) >= 0 Then CryptHashData hHash, b(0), UBound(b) + 1, 0
        n = 32
        If CryptGetHashParam(hHash, 2, h(0), n, 0) <> 0 Then                       ' HP_HASHVAL
            For i = 0 To 31
                s = s & Right$("0" & Hex$(h(i)), 2)
            Next
        End If
        CryptDestroyHash hHash
    End If
    CryptReleaseContext hProv, 0
    Sha256Bayt = LCase$(s)
End Function

Public Function GelistiriciAnahtariVar() As Boolean
    On Error GoTo Yok
    Dim yol As String, f As Integer, satir As String, son As String
    If AnahtarDurumu = 0 Then
        AnahtarDurumu = 2
        yol = CurrentProject.Path & "\" & ANAHTAR_DOSYASI
        If Dir(yol) <> "" Then
            f = FreeFile
            Open yol For Input Access Read Shared As #f
            Do While Not EOF(f)
                Line Input #f, satir
                If Trim$(satir) <> "" Then son = Trim$(satir)
            Loop
            Close #f
            If Len(son) = 64 Then
                If Sha256Hex("ApaydinOtomasyon-gelistirici:" & UCase$(son)) = ANAHTAR_OZETI Then AnahtarDurumu = 1
            End If
        End If
    End If
    GelistiriciAnahtariVar = (AnahtarDurumu = 1)
    Exit Function
Yok:
    Close
    AnahtarDurumu = 2
End Function

' ---------------------------------------------------------------
' Okuma anahtarı (yalnızca app_licenses deposunu okuyabilir)
' Kaynakta düz metin olarak durmaz; jeton_gizle.py ile üretilir.
' ---------------------------------------------------------------
Private Function OkumaAnahtari() As String
    Dim kod As String, karistir As String, i As Long, s As String
    kod = JETON_KODU
    karistir = "ApaydinOtomasyon"
    For i = 1 To Len(kod) \ 2
        s = s & Chr$(CLng("&H" & Mid$(kod, i * 2 - 1, 2)) Xor Asc(Mid$(karistir, ((i - 1) Mod Len(karistir)) + 1, 1)))
    Next
    OkumaAnahtari = s
End Function

' Lisans dosyasını indirir (bkz. GizliDosyaOku)
Private Function UzakMetin(ByRef metin As String) As Boolean
    UzakMetin = GizliDosyaOku(DOSYA, metin)
End Function

' Durum dosyasını okur (lisans.txt; güncelleme bildirimi surum.txt de bunu kullanır).
' Sıra: anahtarsız (API, sonra raw) -> aynı depo eski anahtarla (depo gizliyken / geçiş dönemi).
' İlk adresten hiç yanıt gelmezse (internet yok) diğerleri denenmez, açılış uzamaz.
Public Function GizliDosyaOku(ByVal yol As String, ByRef metin As String) As Boolean
    Dim durum As Long
    If AdrestenOku("https://api.github.com/repos/" & DEPO & "/contents/" & yol & "?ref=" & DAL, _
                   "application/vnd.github.raw", False, metin, durum) Then GizliDosyaOku = True: Exit Function
    If durum = 0 Then Exit Function
    If AdrestenOku("https://raw.githubusercontent.com/" & DEPO & "/" & DAL & "/" & yol, "", False, metin, durum) Then GizliDosyaOku = True: Exit Function
    ' Geçiş dönemi: eski okuma anahtarıyla
    If AdrestenOku("https://api.github.com/repos/" & DEPO & "/contents/" & yol & "?ref=" & DAL, _
                   "application/vnd.github.raw", True, metin, durum) Then GizliDosyaOku = True: Exit Function
    If AdrestenOku("https://raw.githubusercontent.com/" & DEPO & "/" & DAL & "/" & yol, "", True, metin, durum) Then GizliDosyaOku = True
End Function

' Windows'un internet / proxy ayarlarıyla okur, en fazla 6 sn bekler
' Bir adresi okur. durum: HTTP kodu (200, 404...), yanıt gelmezse 0.
Private Function AdrestenOku(ByVal adres As String, ByVal kabul As String, ByVal anahtarli As Boolean, _
        ByRef metin As String, ByRef durum As Long) As Boolean
    On Error GoTo Hata
    Dim h As Object, bas As Single
    durum = 0
    Set h = CreateObject("MSXML2.XMLHTTP.6.0")
    h.Open "GET", adres & IIf(InStr(1, adres, "?") > 0, "&", "?") & "t=" & Format$(Now, "yyyymmddhhnnss"), True
    h.setRequestHeader "Cache-Control", "no-cache"
    h.setRequestHeader "Pragma", "no-cache"
    If kabul <> "" Then h.setRequestHeader "Accept", kabul
    If anahtarli Then
        If OkumaAnahtari() <> "" Then h.setRequestHeader "Authorization", "Bearer " & OkumaAnahtari()
    End If
    h.send
    bas = Timer
    Do While h.readyState <> 4
        DoEvents
        Sleep 50
        If Timer - bas > ZAMAN_ASIMI Or Timer < bas Then
            h.abort
            Exit Function
        End If
    Loop
    durum = h.Status
    If durum = 200 Then
        metin = h.responseText
        AdrestenOku = True
    End If
    Exit Function
Hata:
End Function

Private Function NormalDurum(ByVal s As String) As String
    s = Replace(Replace(Replace(s, "ı", "i"), "İ", "i"), "ç", "c")
    s = LCase$(Trim$(s))
    If s = "kapali" Or s = "kapat" Or s = "kapalidir" Then
        NormalDurum = "kapali"
    Else
        NormalDurum = "acik"
    End If
End Function

' lisans.txt içeriğini bu kurulumun koduna göre çözer
Private Function LisansCoz(ByVal metin As String, ByVal kod As String, ByRef durum As String, _
                           ByRef mesaj As String, ByRef iletisim As String) As Boolean
    Dim satirlar() As String, i As Long, s As String, p As Long, anahtar As String, deger As String
    Dim genel As String, ozel As String, genelVar As Boolean, ozelVar As Boolean
    metin = Replace(metin, vbCr, "")
    satirlar = Split(metin, vbLf)
    For i = 0 To UBound(satirlar)
        s = Trim$(satirlar(i))
        If s <> "" And Left$(s, 1) <> "#" Then
            p = InStr(1, s, "=")
            If p > 1 Then
                anahtar = UCase$(Trim$(Left$(s, p - 1)))
                deger = Trim$(Mid$(s, p + 1))
                If InStr(1, deger, "#") > 0 Then deger = Trim$(Left$(deger, InStr(1, deger, "#") - 1))   ' satır sonu notu
                If anahtar = "HERKES" Then
                    genel = deger: genelVar = True
                ElseIf anahtar = "MESAJ" Then
                    mesaj = deger
                ElseIf anahtar = "ILETISIM" Or anahtar = "İLETİŞİM" Then
                    iletisim = deger
                ElseIf anahtar = UCase$(kod) Then
                    ozel = deger: ozelVar = True
                End If
            End If
        End If
    Next
    If Not genelVar Then Exit Function   ' beklenen biçimde değil (ör. hata sayfası)
    If ozelVar Then s = ozel Else s = genel
    p = InStr(1, s, "|")
    If p > 0 Then
        If Trim$(Mid$(s, p + 1)) <> "" Then mesaj = Trim$(Mid$(s, p + 1))
        s = Left$(s, p - 1)
    End If
    durum = NormalDurum(s)
    LisansCoz = True
End Function

' ---------------------------------------------------------------
' Kontrol
' ---------------------------------------------------------------
' Dosyayı okuyup sonucu veri dosyasına yazar. Okunabildiyse True.
Public Function LisansGuncelle() As Boolean
    On Error GoTo Hata
    Dim metin As String, durum As String, mesaj As String, iletisim As String
    If Ayar("LisansIlkCalisma") = "" Then AyarYaz "LisansIlkCalisma", IsoSimdi()
    SonOkumaBasarili = False
    If Not UzakMetin(metin) Then Exit Function
    If Not LisansCoz(metin, LisansKodu(), durum, mesaj, iletisim) Then Exit Function
    AyarKisa "LisansDurum", durum
    AyarKisa "LisansMesaj", mesaj
    AyarKisa "LisansIletisim", iletisim
    AyarYaz "LisansSonKontrol", IsoSimdi()
    AyarYaz "LisansSonGorulen", IsoSimdi()     ' internetten doğrulandı: saat kaydı sıfırlanır
    SonOkumaBasarili = True
    LisansGuncelle = True
    Exit Function
Hata:
End Function

' Programın gördüğü en geç saat (yoksa 0)
Private Function EnGecSaat() As Date
    Dim s As String
    s = Ayar("LisansSonGorulen")
    If s <> "" Then EnGecSaat = IsoTarihOku(s)
End Function

' Şimdiki saat görülen en geç saatten ilerideyse kaydeder
Private Sub SaatiKaydet()
    On Error Resume Next
    If Now > EnGecSaat() Then AyarYaz "LisansSonGorulen", IsoSimdi()
End Sub

' Bilgisayarın saati, programın daha önce gördüğü saatten geri alınmış mı?
Public Function SaatGeriAlinmis() As Boolean
    Dim g As Date
    g = EnGecSaat()
    If g = 0 Then Exit Function
    SaatGeriAlinmis = (CDbl(Now) < CDbl(g) - SAAT_TOLERANSI)
End Function

' Son bilinen duruma göre program açık mı?
Public Function LisansAcik() As Boolean
    Dim son As String, simdi As Date, g As Date
    If Ayar("LisansDurum") = "kapali" Then Exit Function
    If SaatGeriAlinmis() Then Exit Function
    son = Ayar("LisansSonKontrol")
    If son = "" Then son = Ayar("LisansIlkCalisma")
    If son = "" Then
        LisansAcik = True
        Exit Function
    End If
    ' Geçen süre: son kontrolden bu yana, görülen en geç saate göre (saat geri alınsa da azalmaz)
    simdi = Now
    g = EnGecSaat()
    If g > simdi Then simdi = g
    If CDbl(simdi) - CDbl(IsoTarihOku(son)) > CEVRIMDISI_GUN Then Exit Function
    LisansAcik = True
End Function

' Giriş ekranı açılırken çağrılır. False dönerse program kapanır.
Public Function LisansKontrol() As Boolean
    On Error GoTo Hata
    If TestModu Or GelistiriciAnahtariVar() Then
        LisansKontrol = True
        Exit Function
    End If
    LisansKodu
    LisansGuncelle
    SaatiKaydet
    SonDenetim = Now
    If LisansAcik() Then
        LisansKontrol = True
        Exit Function
    End If
    LisansKontrol = KilitEkraniGoster()
    Exit Function
Hata:
    LisansKontrol = HatadaKarar()
End Function

' Kilit ekranını açar; kullanıcı "Tekrar Dene" ile açabildiyse True
Private Function KilitEkraniGoster() As Boolean
    LisansAcildi = False
    DoCmd.OpenForm "frm_Kilit", WindowMode:=acDialog
    KilitEkraniGoster = LisansAcildi
End Function

' Kontrol sırasında beklenmedik hata: son bilinen duruma göre karar ver.
' O da değerlendirilemezse program açılmaz (önceden açılıyordu).
Private Function HatadaKarar() As Boolean
    On Error GoTo Kapali
    If LisansAcik() Then
        HatadaKarar = True
    Else
        HatadaKarar = KilitEkraniGoster()
    End If
    Exit Function
Kapali:
    On Error Resume Next
    Mesaj "Kullanım durumu denetlenemedi (hata " & Err.Number & "). Program kapatılacak." & vbCrLf & _
          "Sorun sürerse yazılımcı ile iletişime geçin: " & GELISTIRICI_TELEFON, vbCritical
    HatadaKarar = False
End Function

' Program açıkken saatlik kontrol. Gizli frm_Kapanis formunun zamanlayıcısından çağrılır.
' Kontrol başarısızsa (kapatıldı, 7 gün doldu, saat geri alındı) kilit ekranı açılır;
' "Tekrar Dene" ile açılmazsa program kapanır.
Public Function LisansSureliDenetim()
    On Error GoTo Hata
    If Denetimde Then Exit Function
    If TestModu Or GelistiriciAnahtariVar() Then Exit Function
    If FormAcikMi("frm_Kilit") Then Exit Function
    If SonDenetim = 0 Then SonDenetim = Now: Exit Function
    If Abs(DateDiff("n", SonDenetim, Now)) < DENETIM_DAKIKA Then Exit Function
    Denetimde = True
    SonDenetim = Now
    LisansGuncelle
    SaatiKaydet
    If Not LisansAcik() Then
        Mesaj "Programın kullanım kontrolü başarısız oldu; kilit ekranı açılacak." & vbCrLf & _
              "Kaydedilmemiş bilgiler kaybolabilir.", vbExclamation
        If Not KilitEkraniGoster() Then
            CikisOnay = True
            DoCmd.Quit acQuitSaveNone
        End If
    End If
    Denetimde = False
    Exit Function
Hata:
    Denetimde = False
End Function

Private Function SonKontrolMetni() As String
    Dim son As String
    son = Ayar("LisansSonKontrol")
    If son = "" Then
        SonKontrolMetni = "henüz yapılamadı"
    Else
        SonKontrolMetni = Format$(IsoTarihOku(son), "dd\.mm\.yyyy hh:nn")
    End If
End Function

Public Function LisansBilgiMetni() As String
    If GelistiriciAnahtariVar() Then
        LisansBilgiMetni = "Lisans kodu: " & LisansKodu() & "   •   Geliştirici anahtarı etkin: lisans kontrolü yapılmıyor."
        Exit Function
    End If
    LisansBilgiMetni = "Lisans kodu: " & LisansKodu() & "   •   Durum: " & _
                       IIf(LisansAcik(), "açık", "kapalı") & "   •   Son kontrol: " & SonKontrolMetni()
End Function

' ---------------------------------------------------------------
' Kilit ekranı   (form: frm_Kilit)
' ---------------------------------------------------------------
Public Function KilitFormYukle()
    On Error Resume Next
    Dim frm As Form, mesaj As String, iletisim As String
    Set frm = Forms("frm_Kilit")
    If Ayar("LisansDurum") = "kapali" Then
        mesaj = Ayar("LisansMesaj")
        If mesaj = "" Then mesaj = "Programın kullanımı durdurulmuştur. Lütfen yazılımcı ile iletişime geçin."
    ElseIf SaatGeriAlinmis() Then
        mesaj = "Bilgisayarın tarihi / saati geri alınmış görünüyor." & vbCrLf & _
                "Tarih ve saati düzeltin ya da internete bağlanıp 'Tekrar Dene'ye basın."
    Else
        mesaj = "Kullanım durumu " & CEVRIMDISI_GUN & " gündür kontrol edilemedi." & vbCrLf & _
                "Bilgisayarın internete bağlı olduğundan emin olup 'Tekrar Dene'ye basın."
    End If
    iletisim = Ayar("LisansIletisim")
    If iletisim = "" Then iletisim = "Yazılımcı: " & GELISTIRICI & "   •   " & GELISTIRICI_TELEFON & "   •   " & GELISTIRICI_EPOSTA
    frm!lblMesaj.Caption = mesaj
    frm!lblIletisim.Caption = iletisim
    frm!lblKod.Caption = "Lisans kodu: " & LisansKodu() & "   (yazılımcıya bu kodu bildirin)"
    frm!lblDurum.Caption = "Son kontrol: " & SonKontrolMetni() & _
                           IIf(SonOkumaBasarili, "", "   •   Bu açılışta lisans dosyasına ulaşılamadı.")
End Function

Public Function KilitTekrarDene()
    On Error Resume Next
    DoCmd.Hourglass True
    LisansGuncelle
    SaatiKaydet
    DoCmd.Hourglass False
    If LisansAcik() Then
        LisansAcildi = True
        SonDenetim = Now
        Mesaj "Program kullanıma açıldı."
        DoCmd.Close acForm, "frm_Kilit"
        Exit Function
    End If
    KilitFormYukle
    If Not SonOkumaBasarili Then
        Mesaj "Lisans dosyasına ulaşılamadı. İnternet bağlantısını kontrol edin.", vbExclamation
    Else
        Mesaj "Program hâlâ kullanıma kapalı. Lütfen yazılımcı ile iletişime geçin.", vbExclamation
    End If
End Function

Public Function KilitYedekAl()
    On Error Resume Next
    DoCmd.OpenForm "frm_Yedek", WindowMode:=acDialog
End Function

Public Function KilitCikis()
    LisansAcildi = False
    DoCmd.Close acForm, "frm_Kilit"
End Function
