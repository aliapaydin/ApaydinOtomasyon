Option Compare Database
Option Explicit

' =============================================================
' BİDON SORGULA   (form: frm_BidonSorgu)
' -------------------------------------------------------------
' Bidon numarası yazılınca o bidonun hangi müşteride, hangi partide
' olduğu, yağının teslim edilip edilmediği ve kime teslim edildiği
' görünür. Müşteri adı veya parti no ile de aranabilir.
'   Sezon : Bu Sezon / Tüm Sezonlar
'   Durum : Tümü / Teslim Bekleyenler / Teslim Edilenler
' Satıra çift tıklanınca parti Mal Kabul ekranında açılır.
' =============================================================

Private Const FORM_ADI As String = "frm_BidonSorgu"

Private Function F() As Form
    Set F = Forms(FORM_ADI)
End Function

Public Function BidonSorguYukle()
    On Error Resume Next
    Dim frm As Form
    Set frm = F()
    frm!cmbSezon = "Bu Sezon"
    frm!cmbDurum = "Tümü"
    frm!lblSezon.Caption = AktifSezonMetni()
    BidonSorguAra
    frm!txtAra.SetFocus
End Function

Public Function BidonSorguAra()
    On Error Resume Next
    Dim frm As Form, w As String, s As String, c As Variant, sira As String, n As Long
    Set frm = F()
    w = " WHERE 1=1"
    If Nz(frm!cmbSezon, "Bu Sezon") = "Bu Sezon" Then w = w & " AND Sezon=" & SqlMetin(AktifSezon())
    Select Case Nz(frm!cmbDurum, "")
        Case "Teslim Bekleyenler": w = w & " AND TeslimHam Is Null"
        Case "Teslim Edilenler": w = w & " AND TeslimHam Is Not Null"
    End Select
    s = Trim$(AramaMetni(frm, "txtAra"))
    For Each c In Array("[", "]", "*", "?", "#", """", "'")
        s = Replace(s, c, "")
    Next
    sira = ""
    If s <> "" Then
        w = w & " AND (Bidon=" & SqlMetin(UCase$(s)) & " OR [Müşteri] Like '*" & s & "*'" & _
            " OR [Parti No]=" & SqlMetin(s) & " OR [Parti No] Like '" & s & "/*')"
        ' Bidon numarası tam tutanlar en üstte
        sira = "IIf(Bidon=" & SqlMetin(UCase$(s)) & ",0,1), "
    End If
    frm!lstBidon.RowSource = "SELECT * FROM qry_BidonSorgu" & w & " ORDER BY " & sira & "TarihHam DESC, BidonSira, Bidon;"
    n = frm!lstBidon.ListCount - 1     ' başlık satırı hariç
    If n < 0 Then n = 0
    If s = "" Then
        frm!lblSonuc.Caption = n & " bidon listeleniyor."
    ElseIf n = 0 Then
        frm!lblSonuc.Caption = """" & s & """ için kayıt bulunamadı" & IIf(Nz(frm!cmbSezon, "") = "Bu Sezon", " (Tüm Sezonlar'ı deneyin).", ".")
    Else
        frm!lblSonuc.Caption = """" & s & """ için " & n & " kayıt bulundu."
    End If
End Function

Public Function BidonSorguTemizle()
    Dim frm As Form
    Set frm = F()
    frm!txtAra = Null
    frm!cmbDurum = "Tümü"
    BidonSorguAra
    frm!txtAra.SetFocus
End Function

' Çift tık: partiyi Mal Kabul ekranında aç
Public Function BidonSorguSec()
    Dim lst As Control, partiNo As Long
    Set lst = F().Controls("lstBidon")
    If lst.ListIndex < 0 Then Exit Function
    partiNo = Nz(lst.Column(1), 0)
    If partiNo = 0 Then Exit Function
    If Not FormAcikMi("frm_MalKabul") Then DoCmd.OpenForm "frm_MalKabul"
    Forms("frm_MalKabul").SetFocus
    MalKabulPartiAc partiNo
End Function
