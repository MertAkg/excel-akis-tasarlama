Attribute VB_Name = "AkisCizim"
Option Explicit

' ==================================================================
'  Excel akis cizimi
'  AkisiCiz  : Adimlar + Baglantilar sayfalarini okuyup akisi Akis
'              sayfasina sekil ve oklarla cizer.
'  AdimDetay : Akistaki bir adima tiklandiginda detay penceresi acar.
'  Gorunum ayarlari (boyut, bosluk, yazi, renk) Ayarlar sayfasindadir.
' ==================================================================

Private Const BTN_NAME As String = "btnAkisCiz"
Private Const INFO_NAME As String = "lblBilgi"

Private nN As Long
Private nId() As String, nAd() As String, nSekil() As String
Private nSor() As String, nAc() As String, nLink() As String
Private nLvl() As Long, nCol() As Long, nDl() As Long, nState() As Long
Private nX() As Double, nY() As Double, nH() As Double

Private nE As Long
Private eFrom() As Long, eTo() As Long, eLbl() As String, eBack() As Boolean

Private occ() As Boolean

' ------------------------------------------------------------------
Public Sub AkisiCiz()
    Dim wsA As Worksheet, wsB As Worksheet, wsS As Worksheet, wsF As Worksheet
    Set wsA = Sh(("Ad" & ChrW(305) & "mlar"))
    Set wsB = Sh(("Ba" & ChrW(287) & "lant" & ChrW(305) & "lar"))
    Set wsS = Sh("Ayarlar")
    Set wsF = Sh(("Ak" & ChrW(305) & ChrW(351)))
    If wsA Is Nothing Or wsB Is Nothing Or wsS Is Nothing Or wsF Is Nothing Then
        MsgBox ("Ad" & ChrW(305) & "mlar, Ba" & ChrW(287) & "lant" & ChrW(305) & "lar, Ayarlar ve Ak" & ChrW(305) & ChrW(351) & " sayfalar" & ChrW(305) & "n" & ChrW(305) & "n hepsi bulunmal" & ChrW(305) & "."), vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
        Exit Sub
    End If

    ' --- Ayarlar
    Dim W As Double, H As Double, HD As Double, GX As Double, GY As Double
    Dim FS As Double, FN As String, showSor As Boolean, sv As String
    W = NumSet(wsS, 2, 170)
    H = NumSet(wsS, 3, 46)
    HD = NumSet(wsS, 4, 76)
    GX = NumSet(wsS, 5, 60)
    GY = NumSet(wsS, 6, 40)
    FS = NumSet(wsS, 7, 10)
    If FS < 6 Then FS = 6
    FN = Trim$(CStr(wsS.Cells(8, 2).Value))
    If FN = "" Then FN = "Arial"
    sv = LCase$(Trim$(CStr(wsS.Cells(9, 2).Value)))
    showSor = Not (sv = ("hay" & ChrW(305) & "r") Or sv = "hayir" Or sv = "h" Or sv = "no")
    ' Akis yonu (B10): Saga (varsayilan) veya Asagi
    Dim lr As Boolean
    sv = LCase$(Trim$(CStr(wsS.Cells(10, 2).Value)))
    lr = Not (sv = ("a" & ChrW(351) & "a" & ChrW(287) & ChrW(305)) Or sv = "asagi" Or sv = ("a" & ChrW(351) & "ag" & ChrW(305)) Or sv = "td")

    Dim cFill(1 To 3) As Long, cLine(1 To 3) As Long, cText(1 To 3) As Long
    Dim cArrow As Long, cLbl As Long, t As Long
    For t = 1 To 3
        cFill(t) = wsS.Cells(11 + t, 2).Interior.Color
        cLine(t) = wsS.Cells(11 + t, 3).Interior.Color
        cText(t) = wsS.Cells(11 + t, 4).Interior.Color
    Next t
    cArrow = wsS.Cells(15, 2).Interior.Color
    cLbl = wsS.Cells(15, 3).Interior.Color

    ' --- Adimlari oku
    Dim r As Long, lastA As Long, lastB As Long, i As Long, j As Long, k As Long
    lastA = wsA.Cells(wsA.Rows.Count, 1).End(xlUp).Row
    If lastA < 2 Then
        MsgBox ("Ad" & ChrW(305) & "mlar sayfas" & ChrW(305) & "nda hi" & ChrW(231) & " ad" & ChrW(305) & "m yok."), vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
        Exit Sub
    End If
    ReDim nId(1 To lastA): ReDim nAd(1 To lastA): ReDim nSekil(1 To lastA)
    ReDim nSor(1 To lastA): ReDim nAc(1 To lastA): ReDim nLink(1 To lastA)
    nN = 0
    For r = 2 To lastA
        If Trim$(CStr(wsA.Cells(r, 1).Value)) <> "" Then
            nN = nN + 1
            nId(nN) = Trim$(CStr(wsA.Cells(r, 1).Value))
            nAd(nN) = Trim$(CStr(wsA.Cells(r, 2).Value))
            nSekil(nN) = Trim$(CStr(wsA.Cells(r, 3).Value))
            nSor(nN) = Trim$(CStr(wsA.Cells(r, 4).Value))
            nAc(nN) = Trim$(CStr(wsA.Cells(r, 5).Value))
            nLink(nN) = Trim$(CStr(wsA.Cells(r, 6).Value))
            If FindNode(nId(nN), nN - 1) > 0 Then
                MsgBox "Tekrarlanan ID: " & nId(nN) & vbLf & ("Her ad" & ChrW(305) & "m" & ChrW(305) & "n ID'si benzersiz olmal" & ChrW(305) & "."), vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
                Exit Sub
            End If
        End If
    Next r
    If nN = 0 Then
        MsgBox ("Ad" & ChrW(305) & "mlar sayfas" & ChrW(305) & "nda hi" & ChrW(231) & " ad" & ChrW(305) & "m yok."), vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
        Exit Sub
    End If

    ' --- Baglantilari oku
    Dim a As Long, b As Long, sFrom As String, sTo As String, warn As String
    lastB = wsB.Cells(wsB.Rows.Count, 1).End(xlUp).Row
    If lastB < 2 Then lastB = 2
    ReDim eFrom(1 To lastB): ReDim eTo(1 To lastB): ReDim eLbl(1 To lastB): ReDim eBack(1 To lastB)
    nE = 0
    For r = 2 To lastB
        sFrom = Trim$(CStr(wsB.Cells(r, 1).Value))
        sTo = Trim$(CStr(wsB.Cells(r, 2).Value))
        If sFrom <> "" Or sTo <> "" Then
            a = FindNode(sFrom, nN)
            b = FindNode(sTo, nN)
            If a = 0 Or b = 0 Then
                warn = warn & vbLf & ("Sat" & ChrW(305) & "r ") & r & ": " & sFrom & " -> " & sTo
            Else
                nE = nE + 1
                eFrom(nE) = a
                eTo(nE) = b
                eLbl(nE) = Trim$(CStr(wsB.Cells(r, 3).Value))
            End If
        End If
    Next r

    On Error GoTo Hata

    ' --- Geri donen oklari bul (DFS)
    Dim indeg() As Long
    ReDim nState(1 To nN): ReDim indeg(1 To nN)
    For k = 1 To nE
        If eFrom(k) <> eTo(k) Then indeg(eTo(k)) = indeg(eTo(k)) + 1
    Next k
    For i = 1 To nN
        If indeg(i) = 0 And nState(i) = 0 Then Dfs i
    Next i
    For i = 1 To nN
        If nState(i) = 0 Then Dfs i
    Next i

    ' --- Seviye: ileri oklar uzerinden en uzun yol
    Dim changed As Boolean, it As Long
    ReDim nLvl(1 To nN)
    it = 0
    Do
        changed = False
        For k = 1 To nE
            If Not eBack(k) Then
                If nLvl(eTo(k)) < nLvl(eFrom(k)) + 1 Then nLvl(eTo(k)) = nLvl(eFrom(k)) + 1: changed = True
            End If
        Next k
        it = it + 1
    Loop While changed And it <= nN + 1

    ' --- Adimdan sonra kalan zincir uzunlugu (ana hatti belirlemek icin)
    ReDim nDl(1 To nN)
    For i = 1 To nN
        nDl(i) = 1
    Next i
    it = 0
    Do
        changed = False
        For k = 1 To nE
            If Not eBack(k) Then
                If nDl(eFrom(k)) < nDl(eTo(k)) + 1 Then nDl(eFrom(k)) = nDl(eTo(k)) + 1: changed = True
            End If
        Next k
        it = it + 1
    Loop While changed And it <= nN + 1

    ' --- Sutun yerlesimi: en uzun devam eden kol ebeveynin sutununda kalir
    Dim maxLvl As Long, maxCol As Long, L As Long
    Dim ch() As Long, nc As Long, tmp As Long, c As Long, startC As Long, isFirst As Boolean
    maxLvl = 0
    For i = 1 To nN
        If nLvl(i) > maxLvl Then maxLvl = nLvl(i)
    Next i
    ReDim occ(0 To maxLvl, 0 To 2 * nN + 2)
    ReDim nCol(1 To nN)
    For i = 1 To nN
        nCol(i) = -1
    Next i
    ReDim ch(1 To nE + 1)
    For L = 0 To maxLvl
        For i = 1 To nN
            If nLvl(i) = L Then
                If nCol(i) < 0 Then
                    nCol(i) = FreeCol(L, 0)
                    occ(L, nCol(i)) = True
                End If
                nc = 0
                For k = 1 To nE
                    If eFrom(k) = i And Not eBack(k) Then
                        nc = nc + 1
                        ch(nc) = eTo(k)
                    End If
                Next k
                For j = 2 To nc
                    tmp = ch(j)
                    c = j - 1
                    Do While c >= 1
                        If nDl(ch(c)) < nDl(tmp) Then
                            ch(c + 1) = ch(c)
                            c = c - 1
                        Else
                            Exit Do
                        End If
                    Loop
                    ch(c + 1) = tmp
                Next j
                isFirst = True
                For j = 1 To nc
                    If nCol(ch(j)) < 0 Then
                        If isFirst Then startC = nCol(i) Else startC = nCol(i) + 1
                        nCol(ch(j)) = FreeCol(nLvl(ch(j)), startC)
                        occ(nLvl(ch(j)), nCol(ch(j))) = True
                    End If
                    isFirst = False
                Next j
            End If
        Next i
    Next L
    maxCol = 0
    For i = 1 To nN
        If nCol(i) > maxCol Then maxCol = nCol(i)
    Next i

    ' --- Ok turleri: 1 = duz/dirsekli, 2 = geri donus (sag koridor), 3 = seviye atlayan (sol koridor)
    Dim eType() As Long, nSkip As Long
    ReDim eType(1 To nE + 1)
    nSkip = 0
    For k = 1 To nE
        a = eFrom(k): b = eTo(k)
        If eBack(k) Then
            eType(k) = 2
        ElseIf nLvl(b) = nLvl(a) + 1 Then
            eType(k) = 1
        ElseIf nCol(a) = nCol(b) And ColClear(nCol(a), nLvl(a), nLvl(b)) Then
            eType(k) = 1
        Else
            eType(k) = 3
            nSkip = nSkip + 1
        End If
    Next k

    ' --- Koordinatlar
    Dim rowH As Double, mT As Double, mL As Double, rightEdge As Double
    Dim gapL As Double, bottomEdge As Double, maxLbl As Long
    rowH = H
    If HD > rowH Then rowH = HD
    ReDim nX(1 To nN): ReDim nY(1 To nN): ReDim nH(1 To nN)
    For i = 1 To nN
        If ShapeType(nSekil(i)) = 2 Then nH(i) = HD Else nH(i) = H
    Next i
    If lr Then
        ' Soldan saga: seviye = sutun (x), kol = satir (y).
        ' Seviyeler arasi bosluk en uzun kosul etiketine sigacak kadar acilir.
        maxLbl = 0
        For k = 1 To nE
            If Len(eLbl(k)) > maxLbl Then maxLbl = Len(eLbl(k))
        Next k
        gapL = GX
        If maxLbl * (FS - 1) * 0.55 + 14 > gapL Then gapL = maxLbl * (FS - 1) * 0.55 + 14
        mT = 50 + nSkip * 10
        mL = 20
        For i = 1 To nN
            nX(i) = mL + nLvl(i) * (W + gapL)
            nY(i) = mT + nCol(i) * (rowH + GY) + (rowH - nH(i)) / 2
        Next i
        bottomEdge = mT + (maxCol + 1) * (rowH + GY) - GY
    Else
        mT = 50
        mL = 20 + nSkip * 10
        For i = 1 To nN
            nX(i) = mL + nCol(i) * (W + GX)
            nY(i) = mT + nLvl(i) * (rowH + GY) + (rowH - nH(i)) / 2
        Next i
        rightEdge = mL + (maxCol + 1) * (W + GX) - GX
    End If

    ' --- Sayfayi hazirla
    Application.ScreenUpdating = False
    wsF.Activate
    ActiveWindow.DisplayGridlines = False
    ' Onceki kaydirma isaretini ve notlari temizle, kullanilan alani sifirla
    wsF.Cells.Clear
    i = wsF.UsedRange.Rows.Count
    For i = wsF.Shapes.Count To 1 Step -1
        If wsF.Shapes(i).Name <> BTN_NAME And wsF.Shapes(i).Name <> INFO_NAME Then wsF.Shapes(i).Delete
    Next i
    EnsureButton wsF

    ' --- Adimlar
    Dim shp As Shape, st As Long, txt As String
    For i = 1 To nN
        st = ShapeType(nSekil(i))
        Set shp = wsF.Shapes.AddShape(MsoType(st), nX(i), nY(i), W, nH(i))
        shp.Name = "N_" & nId(i)
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = cFill(st)
        shp.Line.ForeColor.RGB = cLine(st)
        If nLink(i) <> "" Then shp.Line.Weight = 2.25 Else shp.Line.Weight = 1
        txt = nAd(i)
        If showSor And nSor(i) <> "" Then txt = txt & vbLf & nSor(i)
        With shp.TextFrame2
            .WordWrap = -1
            .AutoSize = 0
            .MarginLeft = 4: .MarginRight = 4: .MarginTop = 1: .MarginBottom = 1
            .VerticalAnchor = 3
            .TextRange.Text = txt
            .TextRange.ParagraphFormat.Alignment = 2
            .TextRange.Font.Name = FN
            .TextRange.Font.Bold = -1
            .TextRange.Font.Fill.ForeColor.RGB = cText(st)
            If st = 2 Then .TextRange.Font.Size = FS - 1 Else .TextRange.Font.Size = FS
            If showSor And nSor(i) <> "" Then
                With .TextRange.Characters(Len(nAd(i)) + 2, Len(nSor(i))).Font
                    .Bold = 0
                    .Size = FS - 2
                End With
            End If
        End With
        shp.OnAction = "AdimDetay"
    Next i

    ' --- Oklar
    Dim px(1 To 8) As Double, py(1 To 8) As Double, np As Long
    Dim sx As Double, sy As Double, tx As Double, ty As Double, midY As Double, laneX As Double
    Dim lx As Double, ly As Double, cyA As Double, cyB As Double, bi As Long, si As Long
    Dim cxA As Double, cxB As Double, gpX As Double, midX As Double, botOk As Boolean
    bi = 0: si = 0
    For k = 1 To nE
        a = eFrom(k): b = eTo(k)
        cyA = nY(a) + nH(a) / 2
        cyB = nY(b) + nH(b) / 2
        cxA = nX(a) + W / 2
        cxB = nX(b) + W / 2
        np = 0
        If lr Then
        ' ================= SOLDAN SAGA =================
        Select Case eType(k)
        Case 1
            sx = nX(a) + W: sy = cyA
            tx = nX(b): ty = cyB
            botOk = False
            If nCol(b) > nCol(a) Then
                botOk = True
                For c = nCol(a) + 1 To nCol(b)
                    If occ(nLvl(a), c) Then botOk = False
                Next c
            End If
            If Abs(sy - ty) <= 0.5 Then
                AddPt px, py, np, sx, sy
                AddPt px, py, np, tx, ty
                lx = sx + 3: ly = sy - 15
            ElseIf botOk Then
                ' Ikinci dal: seklin altindan cikip asagidaki adima gider
                AddPt px, py, np, cxA, nY(a) + nH(a)
                AddPt px, py, np, cxA, ty
                AddPt px, py, np, tx, ty
                lx = cxA + 4: ly = nY(a) + nH(a) + 2
            Else
                midX = nX(a) + W + gapL / 2
                AddPt px, py, np, sx, sy
                AddPt px, py, np, midX, sy
                AddPt px, py, np, midX, ty
                AddPt px, py, np, tx, ty
                lx = midX + 3: ly = ty - 15
            End If
        Case 2
            ' Geri donus: akisin altindaki koridordan
            bi = bi + 1
            laneX = bottomEdge + 14 + (bi - 1) * 10
            If a = b Then cxA = cxA - 8: cxB = cxB + 8
            If HasRight(a) Then
                If ShapeType(nSekil(a)) = 2 Then
                    sx = nX(a) + W * 0.75: sy = cyA + nH(a) / 4
                Else
                    sx = nX(a) + W: sy = nY(a) + nH(a) * 0.8
                End If
                gpX = nX(a) + W + gapL * 0.3
                AddPt px, py, np, sx, sy
                AddPt px, py, np, gpX, sy
                AddPt px, py, np, gpX, laneX
                lx = sx + 3: ly = sy + 2
            Else
                AddPt px, py, np, cxA, nY(a) + nH(a)
                AddPt px, py, np, cxA, laneX
                lx = cxA + 4: ly = nY(a) + nH(a) + 2
            End If
            If HasRight(b) Then
                If ShapeType(nSekil(b)) = 2 Then
                    tx = nX(b) + W * 0.25: ty = cyB + nH(b) / 4
                Else
                    tx = nX(b): ty = nY(b) + nH(b) * 0.8
                End If
                gpX = nX(b) - gapL * 0.3
                AddPt px, py, np, gpX, laneX
                AddPt px, py, np, gpX, ty
                AddPt px, py, np, tx, ty
            Else
                AddPt px, py, np, cxB, laneX
                AddPt px, py, np, cxB, nY(b) + nH(b)
            End If
        Case Else
            ' Seviye atlayan ok: akisin ustundeki koridordan
            si = si + 1
            laneX = mT - 10 - (si - 1) * 10
            AddPt px, py, np, cxA, nY(a)
            AddPt px, py, np, cxA, laneX
            AddPt px, py, np, cxB, laneX
            AddPt px, py, np, cxB, nY(b)
            lx = cxA + 4: ly = laneX + 2
        End Select
        Else
        ' ================= YUKARIDAN ASAGIYA =================
        Select Case eType(k)
        Case 1
            sx = nX(a) + W / 2: sy = nY(a) + nH(a)
            tx = nX(b) + W / 2: ty = nY(b)
            AddPt px, py, np, sx, sy
            If Abs(sx - tx) > 0.5 Then
                midY = mT + nLvl(a) * (rowH + GY) + rowH + GY / 2
                AddPt px, py, np, sx, midY
                AddPt px, py, np, tx, midY
            End If
            AddPt px, py, np, tx, ty
            lx = tx + 4: ly = ty - 16
        Case 2
            bi = bi + 1
            laneX = rightEdge + 14 + (bi - 1) * 10
            If a = b Then cyA = cyA - 8: cyB = cyB + 8
            If HasRight(a) Then
                If ShapeType(nSekil(a)) = 2 Then
                    sx = nX(a) + W * 0.75: sy = cyA + nH(a) / 4
                Else
                    sx = nX(a) + W * 0.8: sy = nY(a) + nH(a)
                End If
                midY = mT + nLvl(a) * (rowH + GY) + rowH + GY * 0.3
                AddPt px, py, np, sx, sy
                AddPt px, py, np, sx, midY
                AddPt px, py, np, laneX, midY
                lx = sx + 4: ly = sy + 1
            Else
                AddPt px, py, np, nX(a) + W, cyA
                AddPt px, py, np, laneX, cyA
                lx = nX(a) + W + 4: ly = cyA - 16
            End If
            If HasRight(b) Then
                If ShapeType(nSekil(b)) = 2 Then
                    tx = nX(b) + W * 0.75: ty = cyB - nH(b) / 4
                Else
                    tx = nX(b) + W * 0.8: ty = nY(b)
                End If
                midY = mT + nLvl(b) * (rowH + GY) - GY * 0.3
                AddPt px, py, np, laneX, midY
                AddPt px, py, np, tx, midY
                AddPt px, py, np, tx, ty
            Else
                AddPt px, py, np, laneX, cyB
                AddPt px, py, np, nX(b) + W, cyB
            End If
        Case Else
            si = si + 1
            laneX = mL - 10 - (si - 1) * 10
            AddPt px, py, np, nX(a), cyA
            AddPt px, py, np, laneX, cyA
            AddPt px, py, np, laneX, cyB
            AddPt px, py, np, nX(b), cyB
            lx = laneX + 3: ly = cyA - 16
        End Select
        End If
        DrawEdge wsF, k, px, py, np, cArrow, eLbl(k), lx, ly, FN, FS, cLbl
    Next k

    ' --- Kaydirma alanini cizimin sonuna kadar genislet.
    ' Excel kaydirma cubugunu dolu/bicimli hucrelere gore ayarlar, sekilleri saymaz.
    ' Cizimin sag alt kosesinin otesindeki bir hucreye beyaz dolgu verilir.
    Dim maxR As Double, maxB As Double, s2 As Shape, cc As Long, rr As Long
    maxR = 0: maxB = 0
    For Each s2 In wsF.Shapes
        If s2.Left + s2.Width > maxR Then maxR = s2.Left + s2.Width
        If s2.Top + s2.Height > maxB Then maxB = s2.Top + s2.Height
    Next s2
    cc = 1
    Do While wsF.Cells(1, cc).Left < maxR + 30 And cc < wsF.Columns.Count
        cc = cc + 1
    Loop
    rr = 1
    Do While wsF.Cells(rr, 1).Top < maxB + 30 And rr < wsF.Rows.Count
        rr = rr + 1
    Loop
    wsF.Cells(rr, cc).Interior.Color = RGB(255, 255, 255)
    ActiveWindow.ScrollColumn = 1
    ActiveWindow.ScrollRow = 1

    wsF.Range("A1").Select
    Application.ScreenUpdating = True
    If warn <> "" Then
        MsgBox (ChrW(350) & "u ba" & ChrW(287) & "lant" & ChrW(305) & "lar " & ChrW(231) & "izilmedi, ID bulunamad" & ChrW(305) & ":") & warn, vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
    End If
    Exit Sub

Hata:
    Application.ScreenUpdating = True
    MsgBox ("Ak" & ChrW(305) & ChrW(351) & " " & ChrW(231) & "izilirken hata olu" & ChrW(351) & "tu: ") & Err.Description, vbCritical, ("Ak" & ChrW(305) & ChrW(351))
End Sub

' ------------------------------------------------------------------
Public Sub AdimDetay()
    Dim nm As String, id As String, wsA As Worksheet, r As Long, lastA As Long
    Dim ad As String, sor As String, ac As String, lnk As String, msg As String
    On Error Resume Next
    nm = CStr(Application.Caller)
    On Error GoTo 0
    If Left$(nm, 2) <> "N_" Then Exit Sub
    id = Mid$(nm, 3)
    Set wsA = Sh(("Ad" & ChrW(305) & "mlar"))
    If wsA Is Nothing Then Exit Sub
    lastA = wsA.Cells(wsA.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastA
        If Trim$(CStr(wsA.Cells(r, 1).Value)) = id Then
            ad = Trim$(CStr(wsA.Cells(r, 2).Value))
            sor = Trim$(CStr(wsA.Cells(r, 4).Value))
            ac = Trim$(CStr(wsA.Cells(r, 5).Value))
            lnk = Trim$(CStr(wsA.Cells(r, 6).Value))
            msg = ad
            If sor <> "" Then msg = msg & vbLf & vbLf & "Sorumlu: " & sor
            If ac <> "" Then msg = msg & vbLf & vbLf & ("A" & ChrW(231) & ChrW(305) & "klama: ") & ac
            If lnk <> "" Then
                msg = msg & vbLf & vbLf & ("Ba" & ChrW(287) & "lant" & ChrW(305) & ": ") & lnk & vbLf & vbLf & ("Ba" & ChrW(287) & "lant" & ChrW(305) & "y" & ChrW(305) & " a" & ChrW(231) & "mak ister misiniz?")
                If MsgBox(msg, vbYesNo + vbInformation, id & " - " & ad) = vbYes Then
                    On Error Resume Next
                    ThisWorkbook.FollowHyperlink lnk
                    If Err.Number <> 0 Then MsgBox ("Ba" & ChrW(287) & "lant" & ChrW(305) & " a" & ChrW(231) & ChrW(305) & "lamad" & ChrW(305) & ": ") & lnk, vbExclamation, ("Ak" & ChrW(305) & ChrW(351))
                    On Error GoTo 0
                End If
            Else
                MsgBox msg, vbInformation, id & " - " & ad
            End If
            Exit Sub
        End If
    Next r
End Sub

' ------------------------------------------------------------------
Private Sub Dfs(ByVal u As Long)
    Dim k As Long, v As Long
    nState(u) = 1
    For k = 1 To nE
        If eFrom(k) = u Then
            v = eTo(k)
            If nState(v) = 1 Then
                eBack(k) = True
            ElseIf nState(v) = 0 Then
                Dfs v
            End If
        End If
    Next k
    nState(u) = 2
End Sub

Private Function FreeCol(ByVal L As Long, ByVal startC As Long) As Long
    Dim c As Long
    c = startC
    Do While occ(L, c)
        c = c + 1
    Loop
    FreeCol = c
End Function

Private Function HasRight(ByVal i As Long) As Boolean
    Dim j As Long
    For j = 1 To nN
        If j <> i Then
            If nLvl(j) = nLvl(i) And nCol(j) > nCol(i) Then
                HasRight = True
                Exit Function
            End If
        End If
    Next j
End Function

Private Function ColClear(ByVal c As Long, ByVal l1 As Long, ByVal l2 As Long) As Boolean
    Dim j As Long
    ColClear = True
    For j = 1 To nN
        If nCol(j) = c And nLvl(j) > l1 And nLvl(j) < l2 Then
            ColClear = False
            Exit Function
        End If
    Next j
End Function

Private Function FindNode(ByVal id As String, ByVal upto As Long) As Long
    Dim i As Long
    For i = 1 To upto
        If nId(i) = id Then
            FindNode = i
            Exit Function
        End If
    Next i
End Function

Private Function ShapeType(ByVal s As String) As Long
    s = LCase$(Trim$(s))
    If s = "karar" Then
        ShapeType = 2
    ElseIf s = ("ba" & ChrW(351) & "la/bitir") Or s = "basla/bitir" Then
        ShapeType = 3
    Else
        ShapeType = 1
    End If
End Function

Private Function MsoType(ByVal st As Long) As Long
    Select Case st
    Case 2
        MsoType = 63   ' msoShapeFlowchartDecision
    Case 3
        MsoType = 69   ' msoShapeFlowchartTerminator
    Case Else
        MsoType = 5    ' msoShapeRoundedRectangle
    End Select
End Function

Private Sub AddPt(px() As Double, py() As Double, np As Long, ByVal x As Double, ByVal y As Double)
    np = np + 1
    px(np) = x
    py(np) = y
End Sub

Private Sub DrawEdge(ws As Worksheet, ByVal k As Long, px() As Double, py() As Double, ByVal np As Long, _
                     ByVal col As Long, ByVal lbl As String, ByVal lx As Double, ByVal ly As Double, _
                     ByVal FN As String, ByVal FS As Double, ByVal cLbl As Long)
    Dim names() As String, cnt As Long, s As Long, ln As Shape, tb As Shape, arr() As Variant
    ReDim names(1 To np + 1)
    cnt = 0
    For s = 1 To np - 1
        If Abs(px(s) - px(s + 1)) > 0.01 Or Abs(py(s) - py(s + 1)) > 0.01 Then
            Set ln = ws.Shapes.AddLine(px(s), py(s), px(s + 1), py(s + 1))
            cnt = cnt + 1
            ln.Name = "E" & k & "_" & cnt
            ln.Line.ForeColor.RGB = col
            ln.Line.Weight = 1.25
            names(cnt) = ln.Name
        End If
    Next s
    If cnt > 0 Then ws.Shapes(names(cnt)).Line.EndArrowheadStyle = 2   ' msoArrowheadTriangle
    If lbl <> "" Then
        Set tb = ws.Shapes.AddTextbox(1, lx, ly, 20, 14)
        cnt = cnt + 1
        tb.Name = "E" & k & "_L"
        tb.Fill.Solid
        tb.Fill.ForeColor.RGB = RGB(255, 255, 255)
        tb.Line.Visible = 0
        With tb.TextFrame2
            .MarginLeft = 1: .MarginRight = 1: .MarginTop = 0: .MarginBottom = 0
            .WordWrap = 0
            .TextRange.Text = lbl
            .TextRange.Font.Name = FN
            .TextRange.Font.Size = FS - 1
            .TextRange.Font.Fill.ForeColor.RGB = cLbl
            .AutoSize = 1
        End With
        names(cnt) = tb.Name
    End If
    If cnt >= 2 Then
        ReDim arr(0 To cnt - 1)
        For s = 1 To cnt
            arr(s - 1) = names(s)
        Next s
        ws.Shapes.Range(arr).Group.Name = "E" & k
    End If
End Sub

Private Sub EnsureButton(ws As Worksheet)
    Dim s As Shape
    Set s = Nothing
    On Error Resume Next
    Set s = ws.Shapes(BTN_NAME)
    On Error GoTo 0
    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(5, 10, 10, 110, 26)
        s.Name = BTN_NAME
        s.Fill.Solid
        s.Fill.ForeColor.RGB = RGB(31, 78, 120)
        s.Line.Visible = 0
        With s.TextFrame2
            .VerticalAnchor = 3
            .TextRange.Text = ("Ak" & ChrW(305) & ChrW(351) & ChrW(305) & " yenile")
            .TextRange.ParagraphFormat.Alignment = 2
            .TextRange.Font.Name = "Arial"
            .TextRange.Font.Size = 10
            .TextRange.Font.Bold = -1
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
        s.OnAction = "AkisiCiz"
    End If
    Set s = Nothing
    On Error Resume Next
    Set s = ws.Shapes(INFO_NAME)
    On Error GoTo 0
    If s Is Nothing Then
        Set s = ws.Shapes.AddTextbox(1, 130, 14, 420, 18)
        s.Name = INFO_NAME
        s.Line.Visible = 0
        s.Fill.Visible = 0
        With s.TextFrame2.TextRange
            .Text = ("Detay i" & ChrW(231) & "in ad" & ChrW(305) & "mlara t" & ChrW(305) & "klay" & ChrW(305) & "n. Kal" & ChrW(305) & "n " & ChrW(231) & "er" & ChrW(231) & "eveli ad" & ChrW(305) & "mlarda ba" & ChrW(287) & "lant" & ChrW(305) & " var.")
            .Font.Name = "Arial"
            .Font.Size = 9
            .Font.Fill.ForeColor.RGB = RGB(110, 110, 110)
        End With
    End If
End Sub

Private Function NumSet(ws As Worksheet, ByVal r As Long, ByVal def As Double) As Double
    Dim v As Variant
    v = ws.Cells(r, 2).Value
    NumSet = def
    If Not IsEmpty(v) Then
        If IsNumeric(v) Then
            If CDbl(v) > 0 Then NumSet = CDbl(v)
        End If
    End If
End Function

Private Function Sh(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then
            Set Sh = ws
            Exit Function
        End If
    Next ws
End Function
