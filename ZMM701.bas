Attribute VB_Name = "ZMM701"
Option Explicit

'==================================================================================
'  ZMM701 - Atil stok raporunu SAP'den ceker, duzenler, Raporlar klasorune kaydeder
'  Girdiler sayfasi: B1 plant (alt), B2 plant (ust), B4 dogru metni, B5 yanlis metni
'  Makro, uzerinde bulunulan sayfaya yazar (Girdiler sayfasindan calistirilamaz).
'==================================================================================

Sub ZMM701_CEK_DUZENLE_VE_FORMATLA_V3()
    Dim SapGuiAuto As Object, SAPApp As Object, conn As Object, session As Object
    Dim KayitYolu As String, DosyaAdi As String, TamYol As String
    Dim RaporKlasoru As String, RaporAdi As String
    Dim wsMain As Worksheet, wsGirdi As Worksheet, wbTemp As Workbook, wbRapor As Workbook
    Dim rKaynak As Range
    Dim lastRow As Long, lastCol As Long, i As Long, silinecek As Long
    Dim plantLow As String, plantHigh As String
    Dim degerTrue As String, degerFalse As String, v As String
    Dim g As Variant, flag() As Variant
    Dim bitis As Date, boyut As Long, oncekiBoyut As Long
    Dim kaydedildi As Boolean, sapActi As Boolean

    '--- 1. GIRDILER ---
    On Error Resume Next
    Set wsGirdi = ThisWorkbook.Worksheets("Girdiler")
    On Error GoTo 0
    If wsGirdi Is Nothing Then MsgBox "Girdiler sayfasi bulunamadi!", vbCritical: Exit Sub

    plantLow = Trim$(CStr(wsGirdi.Range("B1").Value))
    plantHigh = Trim$(CStr(wsGirdi.Range("B2").Value))
    degerTrue = Replace(CStr(wsGirdi.Range("B4").Value), """", "")
    degerFalse = Replace(CStr(wsGirdi.Range("B5").Value), """", "")
    If plantLow = "" Then MsgBox "Lutfen Girdiler!B1 hucresine deger giriniz!", vbCritical: Exit Sub

    ' hedef sayfa: aktif sayfa (Girdiler olamaz - yoksa Girdiler silinirdi)
    If TypeName(ActiveSheet) <> "Worksheet" Then MsgBox "Aktif sayfa bir calisma sayfasi degil.", vbCritical: Exit Sub
    If Not ActiveSheet.Parent Is ThisWorkbook Or ActiveSheet.Name = wsGirdi.Name Then
        MsgBox "Makroyu raporun yazilacagi sayfadayken calistirin (Girdiler sayfasi olamaz).", vbCritical
        Exit Sub
    End If
    Set wsMain = ActiveSheet

    If Len(ThisWorkbook.Path) = 0 Then MsgBox "Once bu calisma kitabini kaydedin (Raporlar klasoru onun yanina acilir).", vbCritical: Exit Sub

    KayitYolu = Environ$("USERPROFILE") & "\Downloads\"
    DosyaAdi = "ATIL_STOK_TEMP.XLSX"
    TamYol = KayitYolu & DosyaAdi

    '--- 2. SAP BAGLANTISI ---
    On Error Resume Next
    Set SapGuiAuto = GetObject("SAPGUI")
    Set SAPApp = SapGuiAuto.GetScriptingEngine
    Set conn = SAPApp.Children(0)
    Set session = conn.Children(0)
    On Error GoTo 0
    If session Is Nothing Then MsgBox "SAP oturumu bulunamadi!", vbCritical: Exit Sub

    ' eski temp dosyayi kapat/sil - yoksa SAP "uzerine yazilsin mi" diye sorar
    DosyayiKapatVeSil TamYol
    If Len(Dir$(TamYol)) > 0 Then
        MsgBox "Eski dosya silinemedi (baska bir Excel penceresinde acik olabilir):" & vbCrLf & TamYol, vbCritical
        Exit Sub
    End If

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    On Error GoTo Hata

    '--- 3. SAP ISLEMLERI (ZMM701) ---
    session.findById("wnd[0]").maximize
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/nZMM701"
    session.findById("wnd[0]").sendVKey 0
    SapBekle session

    session.findById("wnd[0]/usr/ctxtS_PLWRK-LOW").Text = plantLow
    session.findById("wnd[0]/usr/ctxtS_PLWRK-HIGH").Text = plantHigh
    session.findById("wnd[0]/tbar[1]/btn[8]").press
    SapBekle session

    session.findById("wnd[0]/usr/shell").contextMenu
    session.findById("wnd[0]/usr/shell").selectContextMenuItem "&XXL"
    SapBekle session
    session.findById("wnd[1]/tbar[0]/btn[0]").press
    SapBekle session

    session.findById("wnd[1]/usr/ctxtDY_PATH").Text = KayitYolu
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = DosyaAdi
    session.findById("wnd[1]/tbar[0]/btn[0]").press
    SapBekle session

    '--- 4. DOSYANIN YAZILMASINI BEKLE (en fazla 60 sn) ---
    bitis = Now + TimeSerial(0, 1, 0)
    oncekiBoyut = -1
    Do
        DoEvents
        SapPopupOnayla session
        boyut = DosyaBoyu(TamYol)
        If boyut > 0 And boyut = oncekiBoyut Then Exit Do      ' boyut sabitlendi = yazma bitti
        oncekiBoyut = boyut
        If Now > bitis Then
            Err.Raise vbObjectError + 1, , "SAP dosyayi 60 sn icinde kaydetmedi." & vbCrLf & _
                "SAP GUI guvenlik penceresi cikiyorsa bir kez 'Kararimi hatirla' isaretleyip Izin Ver deyin."
        End If
        Application.Wait Now + TimeSerial(0, 0, 1)
    Loop

    '--- 5. VERI AKTARIMI ---
    Set wbTemp = AcikKitap(DosyaAdi)          ' SAP dosyayi kendisi actiysa onu kullan
    If wbTemp Is Nothing Then
        Set wbTemp = Workbooks.Open(TamYol, ReadOnly:=True)
    Else
        sapActi = True
    End If

    wsMain.Cells.Clear
    Set rKaynak = wbTemp.Worksheets(1).UsedRange
    rKaynak.Copy Destination:=wsMain.Range(rKaynak.Address)
    Application.CutCopyMode = False
    wbTemp.Close SaveChanges:=False
    Set wbTemp = Nothing
    On Error Resume Next
    Kill TamYol
    On Error GoTo Hata

    With wsMain
        lastRow = .Cells(.Rows.Count, "C").End(xlUp).Row
        If lastRow < 2 Then Err.Raise vbObjectError + 2, , "SAP'den veri gelmedi."

        '--- 6. PLANT FILTRESI (1000/2000/3000 disindakileri sil) ---
        ' Sutun eklemelerinden sonra G olacak sutun su an D'dir. Satir satir silmek
        ' yerine isaretle + filtrele + toplu sil (cok daha hizli).
        lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column + 1
        g = .Range("D2:D" & lastRow).Value
        ReDim flag(1 To lastRow - 1, 1 To 1)
        For i = 1 To lastRow - 1
            v = ""
            If Not IsError(g(i, 1)) Then v = Trim$(CStr(g(i, 1)))
            If v = "1000" Or v = "2000" Or v = "3000" Then
                flag(i, 1) = 1
            Else
                flag(i, 1) = 0
                silinecek = silinecek + 1
            End If
        Next i

        If silinecek = lastRow - 1 Then Err.Raise vbObjectError + 3, , "1000/2000/3000 plant'ine ait kayit yok."
        If silinecek > 0 Then
            .Cells(1, lastCol).Value = "SIL"
            .Range(.Cells(2, lastCol), .Cells(lastRow, lastCol)).Value = flag
            .Range(.Cells(1, 1), .Cells(lastRow, lastCol)).AutoFilter Field:=lastCol, Criteria1:="0"
            .Range(.Cells(2, 1), .Cells(lastRow, lastCol)).SpecialCells(xlCellTypeVisible).EntireRow.Delete
            .AutoFilterMode = False
        End If
        .Columns(lastCol).Clear
        lastRow = .Cells(.Rows.Count, "C").End(xlUp).Row

        '--- 7. DUZENLEME VE FORMATLAMA ---
        .Columns("A:A").Insert Shift:=xlToRight
        .Columns("B:B").Copy
        .Columns("A:A").PasteSpecial Paste:=xlPasteFormats
        .Range("A1").Value = "Referans"
        .Range("A2:A" & lastRow).Formula = "=B2&""-""&C2"

        .Columns("D:E").Insert Shift:=xlToRight
        .Columns("F:F").Copy
        .Columns("D:E").PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        .Range("D1").Value = "Kontrol"
        .Range("E1").Value = "Not"
        .Range("D2:D" & lastRow).Formula = "=K2=V2"
        .Range("E2:E" & lastRow).Formula = "=IF(D2,""" & degerTrue & """,""" & degerFalse & """)"
        .Range("A1,D1,E1").Interior.Color = RGB(255, 165, 0)
        .Columns.AutoFit
    End With

    ' sayfa adi (31 karakter, gecersiz karakter yok); ayni adli sayfa varsa eski ad kalir
    On Error Resume Next
    wsMain.Name = GecerliAd(degerTrue & " Raporu")
    On Error GoTo Hata

    '--- 8. RAPORLAR KLASORUNE KAYDETME ---
    RaporKlasoru = ThisWorkbook.Path & "\Raporlar\"
    If Len(Dir$(RaporKlasoru, vbDirectory)) = 0 Then MkDir RaporKlasoru
    RaporAdi = GecerliAd(wsMain.Name) & ".xlsx"

    wsMain.Copy
    Set wbRapor = ActiveWorkbook
    wbRapor.SaveAs Filename:=RaporKlasoru & RaporAdi, FileFormat:=51
    wbRapor.Close SaveChanges:=False
    Set wbRapor = Nothing
    kaydedildi = True

Bitir:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If kaydedildi Then
        wsMain.Activate
        MsgBox "Atil stok raporu kaydedildi:" & vbCrLf & RaporKlasoru & RaporAdi, vbInformation
    End If
    Exit Sub

Hata:
    Dim hataMsj As String
    hataMsj = "Hata " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not wbTemp Is Nothing Then wbTemp.Close SaveChanges:=False
    If Not wbRapor Is Nothing Then wbRapor.Close SaveChanges:=False
    wsMain.AutoFilterMode = False
    On Error GoTo 0
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox hataMsj, vbCritical, "ZMM701"
End Sub


'---------------------------------------------------------------- yardimcilar

' SAP mesgul oldukca bekle (en fazla 5 dk)
Private Sub SapBekle(ByVal session As Object)
    Dim bitis As Date
    bitis = Now + TimeSerial(0, 5, 0)
    Do While session.Busy
        DoEvents
        If Now > bitis Then Exit Do
    Loop
End Sub

' SAP'nin kendi onay pencereleri (SendKeys yerine; Excel'e tus gondermez)
Private Sub SapPopupOnayla(ByVal session As Object)
    On Error Resume Next
    If session.Children.Count > 1 Then
        session.findById("wnd[2]/usr/btnSPOP-VARCPR").press
        session.findById("wnd[2]/usr/btnSPOP-OKAY").press
        session.findById("wnd[1]/usr/btnSPOP-VARCPR").press
        session.findById("wnd[1]/usr/btnSPOP-OKAY").press
    End If
End Sub

Private Function DosyaBoyu(ByVal yol As String) As Long
    On Error Resume Next
    If Len(Dir$(yol)) > 0 Then DosyaBoyu = FileLen(yol)
End Function

Private Function AcikKitap(ByVal ad As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, ad, vbTextCompare) = 0 Then Set AcikKitap = wb: Exit Function
    Next wb
End Function

Private Sub DosyayiKapatVeSil(ByVal yol As String)
    Dim wb As Workbook
    On Error Resume Next
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, yol, vbTextCompare) = 0 Then
            wb.Close SaveChanges:=False
            Exit For
        End If
    Next wb
    If Len(Dir$(yol)) > 0 Then Kill yol
End Sub

' sayfa/dosya adinda kullanilamayan karakterleri atar, 31 karaktere kirpar
Private Function GecerliAd(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "?", "*", "[", "]", """", "<", ">", "|")
        s = Replace(s, c, "")
    Next c
    s = Trim$(s)
    If Len(s) > 31 Then s = Trim$(Left$(s, 31))
    If Len(s) = 0 Then s = "Rapor"
    GecerliAd = s
End Function
