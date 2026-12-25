Attribute VB_Name = "RecordedMacros"
Option Explicit

Private Const PI As Double = 3.14159265358979
Private Const NSTRIP As Long = 160
Private Const RES As Long = 96            ' ketelitian perbandingan bentuk
Private Const MINSKOR As Double = 0.5     ' di bawah ini tidak dipasang
Private Const SKORCEK As Double = 0.82    ' di bawah ini ditandai untuk dicek
Private Const JUDUL As String = "AUTO LAYOUT BY RKDESIGN"

Public PolaDipilih As String

Private Type PieceStats
    Ok As Boolean
    Area As Double
    cx As Double
    cy As Double
    Theta As Double
    SkewU As Double
    SkewV As Double
    Ecc As Double
    Compact As Double
    n As Long
    x1() As Double
    y1() As Double
    x2() As Double
    y2() As Double
    id() As Long
End Type

Private ex1() As Double, ey1() As Double, ex2() As Double, ey2() As Double
Private eLeaf() As Long
Private nE As Long

' ================= MENU =================

Sub LAYOUTCRF()
    PolaDipilih = ""
    frmPola.Show
    Unload frmPola

    Select Case PolaDipilih
        Case "CRF", "DTR", "WR"
            Jalankan
    End Select
End Sub

' ================= PROSES UTAMA =================

Private Sub Jalankan()
    Dim semua As Object, s As Shape, daun As Collection, lf As Variant
    Dim src() As Shape, tgt() As Shape, ns As Long, nT As Long
    Dim i As Long, j As Long, n As Long, c As Long, dalam As Long

    If ActiveDocument Is Nothing Then
        MsgBox "Tidak ada dokumen aktif.", vbExclamation, JUDUL
        Exit Sub
    End If

    If ActiveSelection.Shapes.Count > 1 Then
        Set semua = ActiveSelection.Shapes.All
    Else
        Set semua = ActivePage.Shapes.All
    End If
    If semua.Count = 0 Then
        MsgBox "Tidak ada objek di halaman ini.", vbExclamation, JUDUL
        Exit Sub
    End If

    ' pisahkan target (seluruh isinya berwarna target) dan calon desain
    ReDim src(1 To semua.Count)
    ReDim tgt(1 To semua.Count)
    For Each s In semua
        Set daun = New Collection
        AmbilDaun s, daun
        c = 0
        For Each lf In daun
            If WarnaTarget(lf) Then c = c + 1
        Next lf
        If daun.Count > 0 Then
            If c = daun.Count Then
                nT = nT + 1: Set tgt(nT) = s
            Else
                ns = ns + 1: Set src(ns) = s
            End If
        End If
    Next s

    If nT = 0 Then
        MsgBox "Pola target hijau tidak ditemukan.", vbExclamation, JUDUL
        Exit Sub
    End If

    ' buang alas putih (objek yang membungkus 2 target atau lebih)
    For i = 1 To ns
        dalam = 0
        For j = 1 To nT
            If Membungkus(src(i), tgt(j)) Then dalam = dalam + 1
        Next j
        If dalam < 2 Then n = n + 1: Set src(n) = src(i)
    Next i
    ns = n
    If ns = 0 Then
        MsgBox "Pola desain tidak ditemukan.", vbExclamation, JUDUL
        Exit Sub
    End If

    ActiveDocument.BeginCommandGroup "AutoLayoutPola"
    Optimization = True
    On Error GoTo Gagal

    Dim pS() As PieceStats, pT() As PieceStats
    ReDim pS(1 To ns)
    ReDim pT(1 To nT)
    For i = 1 To ns: Ukur src(i), False, pS(i): Next i
    For j = 1 To nT: Ukur tgt(j), True, pT(j): Next j

    ' skala = median rasio ukuran pasangan yang paling mirip
    Dim rasio() As Double, idx() As Double
    Dim nr As Long, bj As Long, biaya As Double, terbaik As Double, k As Double
    ReDim rasio(1 To ns)
    ReDim idx(1 To ns)
    For i = 1 To ns
        bj = 0: terbaik = 1E+30
        For j = 1 To nT
            If pS(i).Ok And pT(j).Ok Then
                biaya = BedaBentuk(pS(i), pT(j))
                If biaya < terbaik Then terbaik = biaya: bj = j
            End If
        Next j
        If bj > 0 And terbaik < 0.5 Then
            nr = nr + 1
            rasio(nr) = Sqr(pT(bj).Area / pS(i).Area)
        End If
    Next i
    Urutkan rasio, idx, nr
    k = 1
    If nr > 0 Then k = rasio((nr + 1) \ 2)
    If Abs(k - 1) < 0.02 Then k = 1

    ' nilai kecocokan bentuk tiap pasangan (0 sampai 1) beserta sudut putarnya
    Dim skor() As Double, sudut() As Double
    Dim target() As Byte, r As Double
    ReDim skor(1 To ns, 1 To nT)
    ReDim sudut(1 To ns, 1 To nT)
    For j = 1 To nT
        If pT(j).Ok Then
            r = JariJari(pT(j))
            Raster pT(j), 0, 1, r, target
            For i = 1 To ns
                If pS(i).Ok Then
                    If Abs(Log(pT(j).Area / (pS(i).Area * k * k))) < 0.3 Then
                        CariSudut pS(i), pT(j), k, r, target, skor(i, j), sudut(i, j)
                    End If
                End If
            Next i
        End If
    Next j

    ' pasangkan mulai dari yang paling cocok
    Dim sudahS() As Boolean, sudahT() As Boolean
    Dim pasang As Long, bi As Long, cek As Long
    Dim ragu As New Collection, v As Variant
    ReDim sudahS(1 To ns)
    ReDim sudahT(1 To nT)
    Do
        bi = 0: terbaik = MINSKOR
        For i = 1 To ns
            For j = 1 To nT
                If Not sudahS(i) And Not sudahT(j) And skor(i, j) > terbaik Then
                    terbaik = skor(i, j): bi = i: bj = j
                End If
            Next j
        Next i
        If bi = 0 Then Exit Do
        sudahS(bi) = True: sudahT(bj) = True
        If Pasang1(src(bi), pS(bi), pT(bj), k, sudut(bi, bj)) Then
            pasang = pasang + 1
            If terbaik < SKORCEK Then ragu.Add src(bi)
        End If
    Loop

    ' potongan yang ragu langsung diseleksi supaya mudah dicek
    ActiveDocument.ClearSelection
    For Each v In ragu
        v.AddToSelection
        cek = cek + 1
    Next v

    Selesai
    MsgBox "Pola " & PolaDipilih & vbCrLf & "Desain: " & ns & "   Target: " & nT & vbCrLf & _
           pasang & " terpasang, " & (ns - pasang) & " dilewati." & vbCrLf & _
           cek & " perlu dicek (sedang terseleksi).", vbInformation, JUDUL
    Exit Sub

Gagal:
    Dim pesan As String
    pesan = "Error " & Err.Number & ": " & Err.Description
    Selesai
    MsgBox pesan, vbCritical, JUDUL
End Sub

Private Sub Selesai()
    ActiveDocument.EndCommandGroup
    Optimization = False
    ActiveWindow.Refresh
End Sub

Private Function Pasang1(ByVal s As Shape, ByRef p As PieceStats, ByRef g As PieceStats, _
                         ByVal k As Double, ByVal sdt As Double) As Boolean
    On Error GoTo GagalPasang
    If k <> 1 Then
        s.Stretch k, k
        Ukur s, False, p
        If Not p.Ok Then Exit Function
    End If
    s.RotateEx sdt, p.cx, p.cy
    s.Move g.cx - p.cx, g.cy - p.cy
    s.OrderToFront
    Pasang1 = True
GagalPasang:
End Function

' ================= PENCOCOKAN ARAH =================

Private Function JariJari(ByRef p As PieceStats) As Double
    Dim i As Long, d As Double
    For i = 1 To p.n
        d = (p.x1(i) - p.cx) ^ 2 + (p.y1(i) - p.cy) ^ 2
        If d > JariJari Then JariJari = d
    Next i
    JariJari = Sqr(JariJari) * 1.05
End Function

' gambar bentuk (diputar "sdt" derajat di titik beratnya) ke kotak RES x RES
Private Sub Raster(ByRef p As PieceStats, ByVal sdt As Double, ByVal k As Double, _
                   ByVal r As Double, ByRef m() As Byte)
    Dim ax() As Double, ay() As Double, bx() As Double, by() As Double
    Dim cr() As Double, dm() As Double
    Dim i As Long, baris As Long, q As Long, c As Long, c1 As Long, c2 As Long, nx As Long
    Dim co As Double, si As Double, h As Double, ym As Double, akhir As Boolean

    ReDim m(1 To RES * RES)
    ReDim ax(1 To p.n): ReDim ay(1 To p.n): ReDim bx(1 To p.n): ReDim by(1 To p.n)
    ReDim cr(1 To p.n): ReDim dm(1 To p.n)
    co = Cos(sdt * PI / 180) * k
    si = Sin(sdt * PI / 180) * k
    For i = 1 To p.n
        ax(i) = (p.x1(i) - p.cx) * co - (p.y1(i) - p.cy) * si
        ay(i) = (p.x1(i) - p.cx) * si + (p.y1(i) - p.cy) * co
        bx(i) = (p.x2(i) - p.cx) * co - (p.y2(i) - p.cy) * si
        by(i) = (p.x2(i) - p.cx) * si + (p.y2(i) - p.cy) * co
    Next i

    h = 2 * r / RES
    For baris = 1 To RES
        ym = -r + (baris - 0.5) * h
        nx = 0
        For i = 1 To p.n
            If (ay(i) <= ym) <> (by(i) <= ym) Then
                nx = nx + 1
                cr(nx) = ax(i) + (ym - ay(i)) / (by(i) - ay(i)) * (bx(i) - ax(i))
            End If
            akhir = (i = p.n)
            If Not akhir Then akhir = (p.id(i + 1) <> p.id(i))
            If akhir Then
                Urutkan cr, dm, nx
                For q = 1 To nx - 1 Step 2
                    c1 = Int((cr(q) + r) / h + 0.5) + 1
                    c2 = Int((cr(q + 1) + r) / h + 0.5)
                    If c1 < 1 Then c1 = 1
                    If c2 > RES Then c2 = RES
                    For c = c1 To c2
                        m((baris - 1) * RES + c) = 1
                    Next c
                Next q
                nx = 0
            End If
        Next i
    Next baris
End Sub

Private Function Tumpang(ByRef a() As Byte, ByRef b() As Byte) As Double
    Dim i As Long, sama As Long, gabung As Long
    For i = 1 To RES * RES
        If a(i) = 1 Or b(i) = 1 Then
            gabung = gabung + 1
            If a(i) = 1 And b(i) = 1 Then sama = sama + 1
        End If
    Next i
    If gabung > 0 Then Tumpang = sama / gabung
End Function

Private Sub CariSudut(ByRef p As PieceStats, ByRef g As PieceStats, ByVal k As Double, _
                      ByVal r As Double, ByRef target() As Byte, _
                      ByRef skor As Double, ByRef sudut As Double)
    Dim m() As Byte, i As Long, dasar As Double, a As Double, v As Double
    Dim nilai As Double, terbaik As Double, pilih As Double

    ' 4 arah utama; jika sama cocok (simetris), pilih putaran paling kecil
    dasar = (g.Theta - p.Theta) * 180 / PI
    terbaik = -1
    For i = 0 To 3
        a = Normal(dasar + 90 * i)
        Raster p, a, k, r, m
        v = Tumpang(m, target)
        nilai = v - 0.01 * Abs(a) / 180
        If nilai > terbaik Then terbaik = nilai: skor = v: pilih = a
    Next i

    ' haluskan beberapa derajat
    sudut = pilih
    For i = -2 To 2
        If i <> 0 Then
            Raster p, pilih + 2 * i, k, r, m
            v = Tumpang(m, target)
            If v > skor + 0.003 Then skor = v: sudut = pilih + 2 * i
        End If
    Next i
End Sub

Private Function Normal(ByVal a As Double) As Double
    Do While a > 180: a = a - 360: Loop
    Do While a <= -180: a = a + 360: Loop
    Normal = a
End Function

Private Function BedaBentuk(ByRef a As PieceStats, ByRef b As PieceStats) As Double
    BedaBentuk = Abs(Log(b.Ecc / a.Ecc)) + Abs(Log(b.Compact / a.Compact)) * 2 _
               + Abs(b.SkewU - a.SkewU) * 0.5
    If Abs(a.SkewV) > 0.12 And Abs(b.SkewV) > 0.12 And Sgn(a.SkewV) <> Sgn(b.SkewV) Then
        BedaBentuk = BedaBentuk + 0.4
    End If
End Function

' ================= BANTUAN OBJEK =================

Private Sub AmbilDaun(ByVal s As Shape, ByVal daun As Collection)
    Dim c As Shape
    Select Case s.Type
        Case cdrGroupShape
            For Each c In s.Shapes
                AmbilDaun c, daun
            Next c
        Case cdrCurveShape, cdrRectangleShape, cdrEllipseShape, cdrPolygonShape
            daun.Add s
    End Select
End Sub

Private Function WarnaTarget(ByVal s As Shape) As Boolean
    Dim w As Color, r As Long, g As Long, b As Long
    On Error GoTo Keluar
    If s.Fill.Type = cdrUniformFill Then
        Set w = s.Fill.UniformColor.GetCopy
    ElseIf s.Fill.Type = cdrNoFill Then
        If s.Outline.Type <> cdrNoOutline Then Set w = s.Outline.Color.GetCopy
    End If
    If w Is Nothing Then Exit Function
    w.ConvertToRGB
    r = w.RGBRed: g = w.RGBGreen: b = w.RGBBlue
    WarnaTarget = (g > 110 And g > r + 40 And g > b + 40)
Keluar:
End Function

Private Function Membungkus(ByVal luar As Shape, ByVal isi As Shape) As Boolean
    Membungkus = luar.LeftX <= isi.LeftX + 0.01 And luar.RightX >= isi.RightX - 0.01 And _
                 luar.BottomY <= isi.BottomY + 0.01 And luar.TopY >= isi.TopY - 0.01
End Function

' ================= PENGUKURAN BENTUK =================

Private Sub TambahTepi(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, _
                       ByVal y2 As Double, ByVal idLeaf As Long)
    nE = nE + 1
    If nE > UBound(ex1) Then
        ReDim Preserve ex1(1 To nE * 2): ReDim Preserve ey1(1 To nE * 2)
        ReDim Preserve ex2(1 To nE * 2): ReDim Preserve ey2(1 To nE * 2)
        ReDim Preserve eLeaf(1 To nE * 2)
    End If
    ex1(nE) = x1: ey1(nE) = y1: ex2(nE) = x2: ey2(nE) = y2
    eLeaf(nE) = idLeaf
End Sub

Private Sub BacaKurva(ByVal lf As Shape, ByVal langkah As Double, ByVal idLeaf As Long)
    Dim cv As Object, sp As Object, sg As Object, tmp As Shape
    Dim n As Long, q As Long, awal As Boolean
    Dim x As Double, y As Double, px As Double, py As Double, x0 As Double, y0 As Double

    If lf.Type = cdrCurveShape Then
        Set cv = lf.Curve
    Else
        Set tmp = lf.Duplicate(0, 0)
        tmp.ConvertToCurves
        Set cv = tmp.Curve
    End If

    For Each sp In cv.SubPaths
        awal = True
        For Each sg In sp.Segments
            n = Int(sg.Length / langkah) + 1
            For q = 0 To n - 1
                sg.GetPointPositionAt x, y, q / n, cdrRelativeSegmentOffset
                If awal Then
                    x0 = x: y0 = y: awal = False
                Else
                    TambahTepi px, py, x, y, idLeaf
                End If
                px = x: py = y
            Next q
        Next sg
        If Not awal Then TambahTepi px, py, x0, y0, idLeaf
    Next sp

    If Not tmp Is Nothing Then tmp.Delete
End Sub

Private Sub Urutkan(ByRef a() As Double, ByRef b() As Double, ByVal n As Long)
    Dim i As Long, j As Long, t As Double, u As Double
    For i = 2 To n
        t = a(i): u = b(i): j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): b(j + 1) = b(j): j = j - 1
        Loop
        a(j + 1) = t: b(j + 1) = u
    Next i
End Sub

Private Sub Ukur(ByVal s As Shape, ByVal hanyaTarget As Boolean, ByRef st As PieceStats)
    Dim daun As New Collection, lf As Variant, id As Long
    Dim i As Long, r As Long, e As Long, m As Long, nx As Long, ns As Long, ni As Long
    Dim yMin As Double, yMax As Double, dy As Double, ym As Double
    Dim akhir As Boolean

    st.Ok = False
    On Error GoTo GagalUkur
    AmbilDaun s, daun
    nE = 0
    ReDim ex1(1 To 4096): ReDim ey1(1 To 4096)
    ReDim ex2(1 To 4096): ReDim ey2(1 To 4096)
    ReDim eLeaf(1 To 4096)
    For Each lf In daun
        id = id + 1
        If Not hanyaTarget Or WarnaTarget(lf) Then BacaKurva lf, (s.SizeWidth + s.SizeHeight) / 120#, id
    Next lf
    If nE < 3 Then Exit Sub

    yMin = ey1(1): yMax = ey1(1)
    For i = 2 To nE
        If ey1(i) < yMin Then yMin = ey1(i)
        If ey1(i) > yMax Then yMax = ey1(i)
    Next i
    dy = (yMax - yMin) / NSTRIP
    If dy <= 0 Then Exit Sub

    ' iris bentuk per garis horizontal, simpan rentang yang terisi
    Dim cr() As Double, dm() As Double, sa() As Double, sb() As Double
    Dim iy() As Double, ia() As Double, ib() As Double
    Dim awalX As Double, akhirX As Double
    ReDim cr(1 To nE): ReDim dm(1 To nE): ReDim sa(1 To nE): ReDim sb(1 To nE)
    ReDim iy(1 To 4096): ReDim ia(1 To 4096): ReDim ib(1 To 4096)

    For r = 1 To NSTRIP
        ym = yMin + (r - 0.5) * dy
        nx = 0: ns = 0
        For e = 1 To nE
            If (ey1(e) <= ym) <> (ey2(e) <= ym) Then
                nx = nx + 1
                cr(nx) = ex1(e) + (ym - ey1(e)) / (ey2(e) - ey1(e)) * (ex2(e) - ex1(e))
            End If
            akhir = (e = nE)
            If Not akhir Then akhir = (eLeaf(e + 1) <> eLeaf(e))
            If akhir Then
                Urutkan cr, dm, nx
                For m = 1 To nx - 1 Step 2
                    ns = ns + 1: sa(ns) = cr(m): sb(ns) = cr(m + 1)
                Next m
                nx = 0
            End If
        Next e

        ' gabungkan rentang yang saling tumpang tindih
        If ns > 0 Then
            Urutkan sa, sb, ns
            awalX = sa(1): akhirX = sb(1)
            For m = 2 To ns + 1
                akhir = (m > ns)
                If Not akhir Then akhir = (sa(m) > akhirX)
                If akhir Then
                    ni = ni + 1
                    If ni > UBound(iy) Then
                        ReDim Preserve iy(1 To ni * 2)
                        ReDim Preserve ia(1 To ni * 2)
                        ReDim Preserve ib(1 To ni * 2)
                    End If
                    iy(ni) = ym: ia(ni) = awalX: ib(ni) = akhirX
                    If m <= ns Then awalX = sa(m): akhirX = sb(m)
                ElseIf sb(m) > akhirX Then
                    akhirX = sb(m)
                End If
            Next m
        End If
    Next r

    ' luas dan titik berat
    Dim a As Double, mx As Double, my As Double, cx As Double, cy As Double
    For i = 1 To ni
        a = a + (ib(i) - ia(i)) * dy
        mx = mx + (ib(i) ^ 2 - ia(i) ^ 2) / 2 * dy
        my = my + iy(i) * (ib(i) - ia(i)) * dy
    Next i
    If a <= 0 Then Exit Sub
    cx = mx / a: cy = my / a

    ' momen bentuk
    Dim m20 As Double, m11 As Double, m02 As Double
    Dim m30 As Double, m21 As Double, m12 As Double, m03 As Double
    Dim xa As Double, xb As Double, t As Double, w As Double
    For i = 1 To ni
        xa = ia(i) - cx: xb = ib(i) - cx: t = iy(i) - cy: w = xb - xa
        m20 = m20 + (xb ^ 3 - xa ^ 3) / 3 * dy
        m11 = m11 + t * (xb ^ 2 - xa ^ 2) / 2 * dy
        m02 = m02 + w * (t ^ 2 * dy + dy ^ 3 / 12)
        m30 = m30 + (xb ^ 4 - xa ^ 4) / 4 * dy
        m21 = m21 + t * (xb ^ 3 - xa ^ 3) / 3 * dy
        m12 = m12 + t ^ 2 * (xb ^ 2 - xa ^ 2) / 2 * dy
        m03 = m03 + t ^ 3 * w * dy
    Next i

    Dim sxx As Double, syy As Double, sxy As Double
    Dim rr As Double, l1 As Double, l2 As Double, th As Double
    Dim co As Double, si As Double, u3 As Double, v3 As Double, u2 As Double, v2 As Double
    sxx = m20 / a: syy = m02 / a: sxy = m11 / a
    rr = Sqr(((sxx - syy) / 2) ^ 2 + sxy ^ 2)
    l1 = (sxx + syy) / 2 + rr
    l2 = (sxx + syy) / 2 - rr
    If l1 < 0.000000000001 Then l1 = 0.000000000001
    If l2 < 0.000000000001 Then l2 = 0.000000000001
    th = 0.5 * Atan2(2 * sxy, sxx - syy)

    co = Cos(th): si = Sin(th)
    u3 = (co ^ 3 * m30 + 3 * co ^ 2 * si * m21 + 3 * co * si ^ 2 * m12 + si ^ 3 * m03) / a
    If u3 < 0 Then
        th = th + PI: u3 = -u3
        co = Cos(th): si = Sin(th)
    End If
    v3 = (-si ^ 3 * m30 + 3 * si ^ 2 * co * m21 - 3 * si * co ^ 2 * m12 + co ^ 3 * m03) / a
    u2 = co ^ 2 * sxx + 2 * co * si * sxy + si ^ 2 * syy
    v2 = si ^ 2 * sxx - 2 * co * si * sxy + co ^ 2 * syy

    st.Area = a: st.cx = cx: st.cy = cy: st.Theta = th
    st.SkewU = 0: st.SkewV = 0
    If u2 > 0 Then st.SkewU = u3 / (u2 ^ 1.5)
    If v2 > 0 Then st.SkewV = v3 / (v2 ^ 1.5)
    st.Ecc = l1 / l2
    st.Compact = a / Sqr(l1 * l2)
    st.n = nE
    st.x1 = ex1: st.y1 = ey1: st.x2 = ex2: st.y2 = ey2: st.id = eLeaf
    st.Ok = True
GagalUkur:
End Sub

Private Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        Atan2 = Atn(y / x) + IIf(y >= 0, PI, -PI)
    Else
        Atan2 = Sgn(y) * PI / 2
    End If
End Function

