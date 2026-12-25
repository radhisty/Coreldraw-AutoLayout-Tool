VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPola 
   Caption         =   "UserForm1"
   ClientHeight    =   2316
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   3624
   OleObjectBlob   =   "frmPola.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPola"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' lapisan bening di atas tiap tombol untuk menangkap klik
Private WithEvents kCRF As MSForms.Label
Attribute kCRF.VB_VarHelpID = -1
Private WithEvents kDTR As MSForms.Label
Attribute kDTR.VB_VarHelpID = -1
Private WithEvents kWR As MSForms.Label
Attribute kWR.VB_VarHelpID = -1
Private WithEvents kProses As MSForms.Label
Attribute kProses.VB_VarHelpID = -1
Private WithEvents kBatal As MSForms.Label
Attribute kBatal.VB_VarHelpID = -1
Private WithEvents kTema As MSForms.Label
Attribute kTema.VB_VarHelpID = -1

Private kartu(0 To 3) As MSForms.Label
Private JUDUL(0 To 3) As MSForms.Label
Private ket(0 To 3) As MSForms.Label
Private garis(0 To 3) As MSForms.Label

Private kepala As MSForms.Label, merek As MSForms.Label, subMerek As MSForms.Label
Private seksi As MSForms.Label, tips As MSForms.Label
Private bgProses As MSForms.Label, tProses As MSForms.Label

Private gelap As Boolean
Private pilih As Long          ' -1 = belum ada, 0 CRF, 1 DTR, 2 WR

Private Sub UserForm_AddControl(ByVal Control As MSForms.Control)

End Sub

Private Sub UserForm_Initialize()
    Dim i As Long, x As Single, y As Single
    Dim nama As Variant, info As Variant
    nama = Array("CRF", "DTR", "WR", "KLX")
    info = Array("Target hijau", "Target hijau", "Target hijau", "Segera hadir")

    pilih = -1
    gelap = (GetSetting("RKDESIGN", "AutoLayout", "Gelap", "1") = "1")

    Me.Caption = "Auto Layout Decal By RKDESIGN.ID"
    Me.Width = 300 + (Me.Width - Me.InsideWidth)
    Me.Height = 312 + (Me.Height - Me.InsideHeight)

    Set kepala = Baru(0, 0, 300, 58)
    Set merek = Baru(16, 11, 160, 22, "RKDESIGN", 16, True)
    Set subMerek = Baru(16, 35, 180, 14, "Auto Layout Decal", 9)
    Set kTema = Baru(214, 17, 70, 22, "", 9, True)
    kTema.TextAlign = fmTextAlignCenter
    Set seksi = Baru(16, 68, 200, 14, "PILIH POLA", 8, True)

    For i = 0 To 3
        x = 16 + (i Mod 2) * 138
        y = 86 + (i \ 2) * 66
        Set kartu(i) = Baru(x, y, 130, 58)
        Set garis(i) = Baru(x, y, 4, 58)
        Set JUDUL(i) = Baru(x + 16, y + 9, 106, 24, CStr(nama(i)), 15, True)
        Set ket(i) = Baru(x + 16, y + 36, 106, 14, CStr(info(i)), 8)
    Next i
    Set kCRF = Baru(16, 86, 130, 58)
    Set kDTR = Baru(154, 86, 130, 58)
    Set kWR = Baru(16, 152, 130, 58)

    Set bgProses = Baru(16, 224, 268, 36)
    Set tProses = Baru(16, 233, 268, 18, "", 11, True)
    tProses.TextAlign = fmTextAlignCenter
    Set kProses = Baru(16, 224, 268, 36)

    Set kBatal = Baru(110, 268, 80, 16, "Batal", 9)
    kBatal.TextAlign = fmTextAlignCenter
    Set tips = Baru(16, 292, 268, 14, "Pastikan Ungroup dan Break Apart (CTRL+K) Semua Pola Design.", 8)
    tips.TextAlign = fmTextAlignCenter

    Warnai
End Sub

Private Function Baru(ByVal x As Single, ByVal y As Single, ByVal l As Single, ByVal t As Single, _
                      Optional ByVal isi As String = "", Optional ByVal ukuran As Single = 9, _
                      Optional ByVal tebal As Boolean = False) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    c.Move x, y, l, t
    c.BackStyle = fmBackStyleTransparent
    c.Font.Name = "Segoe UI"
    c.Font.Size = ukuran
    c.Font.Bold = tebal
    c.Caption = isi
    Set Baru = c
End Function

Private Sub Blok(ByVal c As MSForms.Label, ByVal warna As Long)
    c.BackStyle = fmBackStyleOpaque
    c.BackColor = warna
End Sub

' semua warna diatur di sini
Private Sub Warnai()
    Dim latar As Long, panel As Long, tepi As Long, teksUtama As Long, redup As Long
    Dim hijau As Long, pilihan As Long, i As Long

    If gelap Then
        latar = RGB(15, 17, 23)
        panel = RGB(27, 31, 41)
        tepi = RGB(46, 52, 66)
        teksUtama = RGB(240, 242, 247)
        redup = RGB(139, 147, 167)
        pilihan = RGB(22, 54, 42)
    Else
        latar = RGB(243, 244, 248)
        panel = RGB(255, 255, 255)
        tepi = RGB(220, 223, 231)
        teksUtama = RGB(23, 28, 40)
        redup = RGB(107, 114, 130)
        pilihan = RGB(224, 247, 234)
    End If
    hijau = RGB(16, 185, 100)

    Me.BackColor = latar
    Blok kepala, panel
    merek.ForeColor = teksUtama
    subMerek.ForeColor = redup
    seksi.ForeColor = redup
    tips.ForeColor = redup
    kBatal.ForeColor = redup

    Blok kTema, latar
    kTema.ForeColor = teksUtama
    If gelap Then
        kTema.Caption = ChrW(&H2600) & " Terang"
    Else
        kTema.Caption = ChrW(&H263E) & " Gelap"
    End If

    For i = 0 To 3
        Blok kartu(i), IIf(i = pilih, pilihan, panel)
        kartu(i).BorderStyle = fmBorderStyleSingle
        kartu(i).BorderColor = IIf(i = pilih, hijau, tepi)
        Blok garis(i), IIf(i = pilih, hijau, tepi)
        JUDUL(i).ForeColor = IIf(i = 3, redup, teksUtama)
        ket(i).ForeColor = IIf(i = pilih, hijau, redup)
    Next i

    If pilih < 0 Then
        Blok bgProses, tepi
        tProses.ForeColor = redup
        tProses.Caption = "Pilih pola dulu"
    Else
        Blok bgProses, hijau
        tProses.ForeColor = vbWhite
        tProses.Caption = "PROSES " & JUDUL(pilih).Caption
    End If
    Me.Repaint
End Sub

Private Sub Tandai(ByVal nomor As Long)
    pilih = nomor
    Warnai
End Sub

Private Sub Proses()
    If pilih < 0 Then Exit Sub
    PolaDipilih = JUDUL(pilih).Caption
    Me.Hide
End Sub

Private Sub kCRF_Click()
    Tandai 0
End Sub

Private Sub kDTR_Click()
    Tandai 1
End Sub

Private Sub kWR_Click()
    Tandai 2
End Sub

Private Sub kProses_Click()
    Proses
End Sub

Private Sub kBatal_Click()
    Me.Hide
End Sub

Private Sub kTema_Click()
    gelap = Not gelap
    SaveSetting "RKDESIGN", "AutoLayout", "Gelap", IIf(gelap, "1", "0")
    Warnai
End Sub

Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyC: Tandai 0
        Case vbKeyD: Tandai 1
        Case vbKeyW: Tandai 2
        Case vbKeyReturn: Proses
        Case vbKeyEscape: Me.Hide
    End Select
End Sub

Private Sub UserForm_Zoom(Percent As Integer)

End Sub
