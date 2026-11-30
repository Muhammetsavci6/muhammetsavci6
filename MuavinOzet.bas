Attribute VB_Name = "MuavinOzet"
Option Explicit

'==================================================================================
'  MUAVIN OZET  (duzeltilmis surum)
'  "Muavin" sayfasindaki muavini, her ana hesabin hangi karsit hesapla ne tutarda
'  calistigini gosteren bir ozete cevirir ve "Ozet" sayfasina yazar.
'
'  - Belgenin tum satirlari muavinde varsa ve belge denkse (borc = alacak):
'      karsit hesap BELGE NUMARASINDAN turetilir (borc satirlari alacak satirlarina
'      tutar oraninda paylastirilir).
'  - Belge muavinde eksik / tek tarafli ise (sadece bazi hesaplar indirildiyse):
'      o belgenin satirlari icin SAP'nin "Karsit kayit hesabi" (F) sutunu kullanilir.
'
'  "Muavin" sayfasi, 1. satir baslik:
'     A Ana hesap | B Uzun metin | C Belge turu | D Tutar | E Donem
'     F Karsit kayit hesabi | G Para birimi | H Belge no | I Belge no
'==================================================================================

Private Const SHEET_DATA As String = "Muavin"
Private Const SHEET_OZET As String = "Ozet"

Private dRes As Object
Private resKey() As String
Private resB() As Double
Private resA() As Double
Private resCap As Long
Private resN As Long


Public Sub MuavinOzetOlustur()

    Dim wsD As Worksheet, wsO As Worksheet
    Dim n As Long, m As Long, i As Long, j As Long
    Dim t0 As Single

    Dim aHesap As Variant, aAd As Variant, aTur As Variant
    Dim aTut As Variant, aBelge As Variant, aKarsit As Variant
    Dim aH As Variant, aI As Variant

    Dim dolH As Long, dolI As Long, belgeKol As Long, pn As Long
    Dim dDoc As Object, dIsim As Object, dAcc As Object
    Dim nxt() As Long, headIdx() As Long
    Dim docCount As Long, id As Long, p As Long
    Dim s As String, hh As String, kk As String, tur As String
    Dim vv As Double

    Dim dHes() As String, dVal() As Double
    Dim cHes() As String, cVal() As Double
    Dim nd As Long, nc As Long
    Dim totD As Double, totC As Double, pay As Double
    Dim ks As Variant
    Dim belgeIle As Long, karsitIle As Long

    Dim o() As Variant, parca() As String
    Dim toplamNet As Double, bitti As Boolean
    Dim cevap As VbMsgBoxResult

    On Error GoTo Hata
    t0 = Timer
    resN = 0

    Set wsD = ThisWorkbook.Worksheets(SHEET_DATA)

    n = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    If n < 2 Then
        MsgBox "'" & SHEET_DATA & "' sayfasinda veri bulunamadi.", vbExclamation
        Exit Sub
    End If
    m = n - 1

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "1/5  Veri okunuyor (" & Format$(m, "#,##0") & " satir)..."

    '---------------------------------------------------------------- veri oku
    aHesap = Kolon(wsD, 1, n)
    aAd = Kolon(wsD, 2, n)
    aTur = Kolon(wsD, 3, n)
    aTut = Kolon(wsD, 4, n)
    aKarsit = Kolon(wsD, 6, n)
    aH = Kolon(wsD, 8, n)
    aI = Kolon(wsD, 9, n)

    ' belge numarasi H'de mi I'de mi (ilk 3000 satira bak)
    pn = m: If pn > 3000 Then pn = 3000
    For i = 1 To pn
        If Len(Metin(aH(i, 1))) > 0 Then dolH = dolH + 1
        If Len(Metin(aI(i, 1))) > 0 Then dolI = dolI + 1
    Next i
    If dolI = 0 And dolH = 0 Then
        MsgBox "H ve I sutunlarinin ikisi de bos. Belge numarasi bulunamadi.", vbExclamation
        GoTo Temizle
    End If
    If dolI >= dolH Then
        belgeKol = 9: aBelge = aI
    Else
        belgeKol = 8: aBelge = aH
    End If
    Erase aH: Erase aI

    '------------------------------------------------- belgeleri grupla (O(n))
    Application.StatusBar = "2/5  Belgeler gruplaniyor..."
    Set dDoc = CreateObject("Scripting.Dictionary")
    dDoc.CompareMode = 1
    Set dIsim = CreateObject("Scripting.Dictionary")
    dIsim.CompareMode = 1

    ReDim nxt(1 To m)
    ReDim headIdx(1 To m)

    For i = 1 To m
        s = Metin(aBelge(i, 1))
        If Len(s) = 0 Then s = "(belge no bos)"
        If dDoc.Exists(s) Then
            id = dDoc(s)
        Else
            docCount = docCount + 1
            id = docCount
            dDoc.Add s, id
        End If
        nxt(i) = headIdx(id)
        headIdx(id) = i

        hh = Metin(aHesap(i, 1))
        If Not dIsim.Exists(hh) Then dIsim.Add hh, Metin(aAd(i, 1))
    Next i
    Erase aBelge
    Set dDoc = Nothing

    '--------------------------------------------------- belge belge eslestir
    Application.StatusBar = "3/5  Karsit hesaplar turetiliyor (" & _
                            Format$(docCount, "#,##0") & " belge)..."

    Set dRes = CreateObject("Scripting.Dictionary")
    dRes.CompareMode = 1
    resCap = 65536
    ReDim resKey(1 To resCap)
    ReDim resB(1 To resCap)
    ReDim resA(1 To resCap)

    Set dAcc = CreateObject("Scripting.Dictionary")
    dAcc.CompareMode = 1

    For id = 1 To docCount

        If (id And 8191) = 0 Then
            Application.StatusBar = "3/5  Belge " & Format$(id, "#,##0") & " / " & _
                                    Format$(docCount, "#,##0")
            DoEvents
        End If

        ' belgedeki hesaplari netle
        dAcc.RemoveAll
        tur = ""
        p = headIdx(id)
        Do While p <> 0
            hh = Metin(aHesap(p, 1))
            vv = SayiyaCevir(aTut(p, 1))
            If Len(tur) = 0 Then tur = Metin(aTur(p, 1))
            If dAcc.Exists(hh) Then
                dAcc(hh) = dAcc(hh) + vv
            Else
                dAcc.Add hh, vv
            End If
            p = nxt(p)
        Loop

        nd = 0: nc = 0: totD = 0: totC = 0
        If dAcc.Count > 0 Then
            ReDim dHes(1 To dAcc.Count): ReDim dVal(1 To dAcc.Count)
            ReDim cHes(1 To dAcc.Count): ReDim cVal(1 To dAcc.Count)
            ks = dAcc.Keys
            For j = 0 To dAcc.Count - 1
                vv = dAcc(ks(j))
                If vv > 0.004 Then
                    nd = nd + 1
                    dHes(nd) = CStr(ks(j)): dVal(nd) = vv: totD = totD + vv
                ElseIf vv < -0.004 Then
                    nc = nc + 1
                    cHes(nc) = CStr(ks(j)): cVal(nc) = -vv: totC = totC + (-vv)
                End If
            Next j
        End If

        If nd > 0 And nc > 0 And Abs(totD - totC) <= 0.05 Then
            '--- belge tam ve denk: belge numarasindan esle
            belgeIle = belgeIle + 1
            For i = 1 To nd
                For j = 1 To nc
                    pay = dVal(i) * cVal(j) / totC
                    If pay > 0.0000001 Then
                        Ekle dHes(i) & "|" & cHes(j) & "|" & tur & "|Belge", pay, 0#
                        Ekle cHes(j) & "|" & dHes(i) & "|" & tur & "|Belge", 0#, pay
                    End If
                Next j
            Next i
        ElseIf nd > 0 Or nc > 0 Then
            '--- belge eksik / tek tarafli: SAP karsit hesap sutunu (F) ile
            karsitIle = karsitIle + 1
            p = headIdx(id)
            Do While p <> 0
                hh = Metin(aHesap(p, 1))
                kk = Metin(aKarsit(p, 1))
                If Len(kk) = 0 Then kk = "(karsit yok)"
                vv = SayiyaCevir(aTut(p, 1))
                If vv > 0 Then
                    Ekle hh & "|" & kk & "|" & Metin(aTur(p, 1)) & "|Karsit sutunu", vv, 0#
                ElseIf vv < 0 Then
                    Ekle hh & "|" & kk & "|" & Metin(aTur(p, 1)) & "|Karsit sutunu", 0#, -vv
                End If
                p = nxt(p)
            Loop
        End If
    Next id

    Erase aHesap: Erase aAd: Erase aTur: Erase aTut: Erase aKarsit
    Erase nxt: Erase headIdx

    If resN = 0 Then
        MsgBox "Ozet uretilemedi: tutar iceren belge bulunamadi.", vbExclamation
        GoTo Temizle
    End If

    '------------------------------------------------------------- Ozet dizisi
    Application.StatusBar = "4/5  Ozet hazirlaniyor (" & Format$(resN, "#,##0") & " satir)..."

    ReDim o(1 To resN, 1 To 9)
    For i = 1 To resN
        parca = Split(resKey(i), "|")
        o(i, 1) = parca(0)
        o(i, 2) = Isim(dIsim, parca(0))
        o(i, 3) = parca(1)
        o(i, 4) = Isim(dIsim, parca(1))
        o(i, 5) = parca(2)
        o(i, 6) = resB(i)
        o(i, 7) = resA(i)
        o(i, 8) = resB(i) - resA(i)
        o(i, 9) = parca(3)
        toplamNet = toplamNet + (resB(i) - resA(i))
    Next i

    '------------------------------------------------------------- Ozet sayfasi
    On Error Resume Next
    Set wsO = ThisWorkbook.Worksheets(SHEET_OZET)
    On Error GoTo Hata
    If wsO Is Nothing Then
        Set wsO = ThisWorkbook.Worksheets.Add(After:=wsD)
        wsO.Name = SHEET_OZET
    Else
        If Application.WorksheetFunction.CountA(wsO.Cells) > 0 Then
            Application.ScreenUpdating = True
            cevap = MsgBox("'" & SHEET_OZET & "' sayfasi dolu. Icerigi silinip yeniden " & _
                           "yazilsin mi?", vbYesNo + vbQuestion)
            Application.ScreenUpdating = False
            If cevap <> vbYes Then GoTo Temizle
        End If
        If wsO.AutoFilterMode Then wsO.AutoFilterMode = False
        wsO.Cells.Clear
    End If

    With wsO
        .Range("A1:I1").Value = Array("Ana hesap", "Ana hesap adi", "Karsit hesap", _
            "Karsit hesap adi", "Belge turu", "Borc", "Alacak", "Net", "Kaynak")
        .Range("A2").Resize(resN, 9).Value = o

        .Range("A1:I1").Font.Bold = True
        .Range("A1:I1").Interior.Color = RGB(221, 235, 247)
        .Range("F2").Resize(resN, 3).NumberFormat = "#,##0.00;[Red]-#,##0.00"

        Application.StatusBar = "5/5  Siralaniyor..."
        With .Sort
            .SortFields.Clear
            .SortFields.Add Key:=wsO.Range("A2").Resize(resN, 1), Order:=xlAscending
            .SortFields.Add Key:=wsO.Range("H2").Resize(resN, 1), Order:=xlDescending
            .SetRange wsO.Range("A1").Resize(resN + 1, 9)
            .Header = xlYes
            .Apply
        End With

        .Range("A1").Resize(resN + 1, 9).AutoFilter
        .Columns("A:I").AutoFit
        If .Columns("B").ColumnWidth > 38 Then .Columns("B").ColumnWidth = 38
        If .Columns("D").ColumnWidth > 38 Then .Columns("D").ColumnWidth = 38
    End With
    bitti = True

Temizle:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If bitti Then
        ' FreezePanes icin sayfa once aktif edilmeli
        wsO.Activate
        ActiveWindow.FreezePanes = False
        wsO.Range("A2").Select
        ActiveWindow.FreezePanes = True

        MsgBox "Ozet hazir." & vbCrLf & vbCrLf & _
               "Kaynak satir        : " & Format$(m, "#,##0") & vbCrLf & _
               "Belge               : " & Format$(docCount, "#,##0") & _
                    "   (belge no sutunu: " & IIf(belgeKol = 9, "I", "H") & ")" & vbCrLf & _
               "  belgeden eslesen  : " & Format$(belgeIle, "#,##0") & vbCrLf & _
               "  karsit sutunundan : " & Format$(karsitIle, "#,##0") & vbCrLf & _
               "Ozet satir          : " & Format$(resN, "#,##0") & vbCrLf & _
               "Net toplam          : " & Format$(toplamNet, "#,##0.00") & vbCrLf & _
               "Sure                : " & Format$(Timer - t0, "0.0") & " sn" & vbCrLf & vbCrLf & _
               "Bir hesabi secmek icin A1'deki filtreyi ya da HesapSec makrosunu kullanin.", _
               vbInformation, "Muavin Ozet"
    End If
    Exit Sub

Hata:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Hata " & Err.Number & ": " & Err.Description, vbCritical, "Muavin Ozet"
End Sub


'----------------------------------------------------------------------------------
'  Ozet sayfasinda tek bir ana hesabi suzer (bos birakilirsa filtre kalkar)
'----------------------------------------------------------------------------------
Public Sub HesapSec()
    Dim ws As Worksheet, h As String, rg As Range
    On Error GoTo Hata
    Set ws = ThisWorkbook.Worksheets(SHEET_OZET)
    Set rg = ws.Range("A1").CurrentRegion
    h = Trim$(InputBox("Ana hesap numarasini girin (bos = tum hesaplar):", "Hesap sec"))
    If Not ws.AutoFilterMode Then rg.AutoFilter
    If Len(h) = 0 Then
        rg.AutoFilter Field:=1
    Else
        rg.AutoFilter Field:=1, Criteria1:=h
    End If
    ws.Activate
    Exit Sub
Hata:
    MsgBox "Hata " & Err.Number & ": " & Err.Description, vbCritical, "Hesap sec"
End Sub


'---------------------------------------------------------------- yardimcilar

' Tek satir veri olsa bile her zaman (1..n, 1..1) dizi dondurur
Private Function Kolon(ByVal ws As Worksheet, ByVal kol As Long, ByVal sonSatir As Long) As Variant
    Dim v As Variant, r() As Variant
    v = ws.Range(ws.Cells(2, kol), ws.Cells(sonSatir, kol)).Value2
    If IsArray(v) Then
        Kolon = v
    Else
        ReDim r(1 To 1, 1 To 1)
        r(1, 1) = v
        Kolon = r
    End If
End Function

' #YOK, #DEGER! gibi hata hucrelerinde patlamadan metne cevirir
Private Function Metin(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Metin = Trim$(CStr(v))
End Function

Private Sub Ekle(ByVal anahtar As String, ByVal borc As Double, ByVal alacak As Double)
    Dim ix As Long
    If dRes.Exists(anahtar) Then
        ix = dRes(anahtar)
    Else
        resN = resN + 1
        If resN > resCap Then
            resCap = resCap * 2
            ReDim Preserve resKey(1 To resCap)
            ReDim Preserve resB(1 To resCap)
            ReDim Preserve resA(1 To resCap)
        End If
        ix = resN
        resKey(ix) = anahtar
        dRes.Add anahtar, ix
    End If
    resB(ix) = resB(ix) + borc
    resA(ix) = resA(ix) + alacak
End Sub

Private Function SayiyaCevir(ByVal v As Variant) As Double
    Dim s As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong _
       Or VarType(v) = vbInteger Or VarType(v) = vbSingle Then
        SayiyaCevir = CDbl(v)
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    ' SAP bazen eksiyi sona koyar: 1.234,56-
    If Right$(s, 1) = "-" Then s = "-" & Left$(s, Len(s) - 1)
    s = Replace$(s, " ", "")
    s = Replace$(s, Chr$(160), "")
    If IsNumeric(s) Then SayiyaCevir = CDbl(s)
End Function

Private Function Isim(ByVal d As Object, ByVal k As String) As String
    If d.Exists(k) Then Isim = CStr(d(k))
End Function
