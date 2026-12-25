Attribute VB_Name = "SapReportToExcel"
Option Explicit

' SAP raporunu calistirir, Excel'e aktarir, iki sutunu karsilastirir,
' satirlari filtreler ve sonucu "Raporlar" klasorune kaydeder.
'
' NASIL KULLANILIR
' 1. VBA editorunde (Alt+F11) File > Import File ile bu dosyayi secin.
' 2. Asagidaki ayarlari kendi SAP raporunuza gore doldurun.
' 3. "Girdiler" adinda bir sayfa olusturun:
'      B1 = uretim yeri baslangic     B2 = uretim yeri bitis (istege bagli)
'      B4 = iki sutun esitse yazilacak metin (rapor adinda da kullanilir)
'      B5 = esit degilse yazilacak metin
' 4. SAP'ye giris yapin, BOS bir sayfa secin ve ExportSapReport makrosunu calistirin.
'    Secili sayfa silinir ve raporla doldurulur.
' Kendi bilgilerinizi yazdiktan sonra bu dosyayi paylasmayin.

Private Const TCODE As String = "ISLEM_KODUNUZ"
Private Const FIELD_PLANT_FROM As String = "wnd[0]/usr/ctxtS_WERKS-LOW"
Private Const FIELD_PLANT_TO As String = "wnd[0]/usr/ctxtS_WERKS-HIGH"

' Bitmis sayfadaki sutun harfleri (yeni sutunlar eklendikten sonraki hali)
Private Const COMPARE_COLUMN_1 As String = "K"
Private Const COMPARE_COLUMN_2 As String = "V"
Private Const FILTER_COLUMN As String = "G"
' Kalacak degerler, virgulle ayirin, ornek: "0001,0002". "" birakirsaniz tum satirlar kalir.
Private Const FILTER_VALUES As String = ""

Private Const INPUT_SHEET As String = "Girdiler"
Private Const TEMP_FILE As String = "SAP_REPORT_TEMP.XLSX"
Private Const TIMEOUT_SECONDS As Long = 60

Public Sub ExportSapReport()
    Dim session As Object
    Dim wsMain As Worksheet, wsInput As Worksheet
    Dim wbTemp As Workbook, wbReport As Workbook
    Dim plantFrom As String, plantTo As String
    Dim textMatch As String, textNoMatch As String
    Dim downloadFolder As String, tempPath As String, reportFolder As String
    Dim reportPath As String, errorText As String

    On Error GoTo Failed

    ' Girdiler
    Set wsInput = FindSheet(INPUT_SHEET)
    If wsInput Is Nothing Then Fail "'" & INPUT_SHEET & "' sayfasi bulunamadi."
    plantFrom = CStr(wsInput.Range("B1").Value)
    plantTo = CStr(wsInput.Range("B2").Value)
    textMatch = CStr(wsInput.Range("B4").Value)
    textNoMatch = CStr(wsInput.Range("B5").Value)
    If plantFrom = "" Then Fail "B1 hucresine uretim yeri girin."
    If textMatch = "" Then Fail "B4 hucresine metin girin."

    If Not ActiveWorkbook Is ThisWorkbook Then Fail "Once bu calisma kitabindan bir sayfa secin."
    If Not TypeOf ActiveSheet Is Worksheet Then Fail "Once bir calisma sayfasi secin."
    Set wsMain = ActiveSheet
    If wsMain.Name = wsInput.Name Then Fail "Girdi sayfasini degil, bos bir sayfa secin."
    If ThisWorkbook.Path = "" Or InStr(ThisWorkbook.Path, "://") > 0 Then
        Fail "Once bu dosyayi bilgisayarinizdaki bir klasore kaydedin."
    End If

    downloadFolder = Environ$("USERPROFILE") & "\Downloads\"
    tempPath = downloadFolder & TEMP_FILE
    If Dir(tempPath) <> "" Then Kill tempPath

    ' SAP
    Set session = GetSapSession()
    If session Is Nothing Then Fail "Acik SAP oturumu bulunamadi."
    RunSapExport session, plantFrom, plantTo, downloadFolder

    ' Excel
    WaitForFile tempPath
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbTemp = Workbooks.Open(tempPath)
    wsMain.Cells.Clear
    wbTemp.Worksheets(1).UsedRange.Copy Destination:=wsMain.Range("A1")
    wbTemp.Close SaveChanges:=False
    Set wbTemp = Nothing

    FormatReport wsMain, textMatch, textNoMatch
    wsMain.Name = Left$(textMatch & " Raporu", 31)

    ' Bitmis sayfanin kopyasini kaydet
    reportFolder = ThisWorkbook.Path & "\Raporlar\"
    If Dir(reportFolder, vbDirectory) = "" Then MkDir reportFolder
    reportPath = reportFolder & wsMain.Name & ".xlsx"
    wsMain.Copy
    Set wbReport = ActiveWorkbook
    wbReport.SaveAs Filename:=reportPath, FileFormat:=xlOpenXMLWorkbook
    wbReport.Close SaveChanges:=False
    Set wbReport = Nothing

    On Error Resume Next
    Kill tempPath
    On Error GoTo 0
    RestoreExcel
    MsgBox "Rapor kaydedildi:" & vbCrLf & reportPath, vbInformation
    Exit Sub

Failed:
    errorText = Err.Description
    On Error Resume Next
    If Not wbTemp Is Nothing Then wbTemp.Close SaveChanges:=False
    If Not wbReport Is Nothing Then wbReport.Close SaveChanges:=False
    RestoreExcel
    MsgBox "Rapor olusturulamadi." & vbCrLf & errorText, vbCritical
End Sub

Private Sub RunSapExport(ByVal session As Object, ByVal plantFrom As String, _
                         ByVal plantTo As String, ByVal folder As String)
    session.findById("wnd[0]").maximize
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/n" & TCODE
    session.findById("wnd[0]").sendVKey 0

    WaitForControl session, FIELD_PLANT_FROM
    session.findById(FIELD_PLANT_FROM).Text = plantFrom
    session.findById(FIELD_PLANT_TO).Text = plantTo
    session.findById("wnd[0]/tbar[1]/btn[8]").press

    WaitForControl session, "wnd[0]/usr/shell"
    session.findById("wnd[0]/usr/shell").contextMenu
    session.findById("wnd[0]/usr/shell").selectContextMenuItem "&XXL"

    WaitForControl session, "wnd[1]/tbar[0]/btn[0]"
    session.findById("wnd[1]/tbar[0]/btn[0]").press

    WaitForControl session, "wnd[1]/usr/ctxtDY_PATH"
    session.findById("wnd[1]/usr/ctxtDY_PATH").Text = folder
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = TEMP_FILE
    ' SAP GUI burada guvenlik uyarisi gosterirse uyariyi siz yanitlayin.
    session.findById("wnd[1]/tbar[0]/btn[0]").press
End Sub

Private Sub FormatReport(ByVal ws As Worksheet, ByVal textMatch As String, _
                         ByVal textNoMatch As String)
    Dim lastRow As Long, i As Long

    With ws
        lastRow = .Cells(.Rows.Count, "C").End(xlUp).Row
        If lastRow < 2 Then Fail "SAP raporu veri dondurmedi."

        .Columns("A:A").Insert Shift:=xlToRight
        .Columns("B:B").Copy
        .Columns("A:A").PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        .Range("A1").Value = "Referans"
        .Range("A2:A" & lastRow).Formula = "=B2&""-""&C2"

        .Columns("D:E").Insert Shift:=xlToRight
        .Columns("F:F").Copy
        .Columns("D:E").PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        .Range("D1").Value = "Kontrol"
        .Range("E1").Value = "Not"
        .Range("D2:D" & lastRow).Formula = "=" & COMPARE_COLUMN_1 & "2=" & COMPARE_COLUMN_2 & "2"
        .Range("E2:E" & lastRow).Formula = "=IF(D2," & Quoted(textMatch) & "," & Quoted(textNoMatch) & ")"
        .Range("A1,D1,E1").Interior.Color = RGB(255, 165, 0)

        If FILTER_VALUES <> "" Then
            For i = lastRow To 2 Step -1
                If InStr("," & FILTER_VALUES & ",", _
                         "," & Trim$(CStr(.Cells(i, FILTER_COLUMN).Value)) & ",") = 0 Then
                    .Rows(i).Delete
                End If
            Next i
        End If

        .Columns.AutoFit
    End With
End Sub

Private Function GetSapSession() As Object
    On Error Resume Next
    Set GetSapSession = GetObject("SAPGUI").GetScriptingEngine.Children(0).Children(0)
End Function

Private Function FindSheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set FindSheet = ThisWorkbook.Worksheets(sheetName)
End Function

Private Sub WaitForControl(ByVal session As Object, ByVal controlId As String)
    Dim deadline As Date

    Do While session.Busy
        DoEvents
    Loop
    deadline = Now + TIMEOUT_SECONDS / 86400
    Do While session.findById(controlId, False) Is Nothing
        If Now > deadline Then Fail "SAP ekran alani bulunamadi: " & controlId
        DoEvents
    Loop
End Sub

Private Sub WaitForFile(ByVal filePath As String)
    Dim deadline As Date

    deadline = Now + TIMEOUT_SECONDS / 86400
    Do While Dir(filePath) = ""
        If Now > deadline Then Fail "SAP disa aktarma dosyasini olusturmadi."
        DoEvents
    Loop
    Application.Wait Now + TimeSerial(0, 0, 2)
End Sub

Private Function Quoted(ByVal value As String) As String
    Quoted = """" & Replace(value, """", """""") & """"
End Function

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 513, "SapReportToExcel", message
End Sub

Private Sub RestoreExcel()
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub
