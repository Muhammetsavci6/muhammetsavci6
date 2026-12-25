Option Explicit

' NASIL KULLANILIR
' 1. CONNECTION_NAME: SAP Logon listenizdeki baglanti adinin birebir aynisi, ornek: "S4 - TEST [ABC]"
' 2. SAP_USER: SAP kullanici adiniz, ornek: "AYILMAZ"
' 3. SAP_PASSWORD: SAP sifreniz. "" birakirsaniz sifreyi giris ekraninda yazarsiniz (daha guvenli)
' 4. LOGON_LANGUAGE: "tr", "en", "de" ...
' 5. Dosyayi kaydedip cift tiklayin.
' Kendi bilgilerinizi yazdiktan sonra bu dosyayi paylasmayin.

Const CONNECTION_NAME = "SAP_BAGLANTI_ADINIZ"
Const SAP_USER = "SAP_KULLANICI_ADINIZ"
Const SAP_PASSWORD = ""
Const LOGON_LANGUAGE = "tr"

Dim WshShell, fso, sapPath, SapGuiAuto, application, connection, session, i
Dim loginReady

Set WshShell = CreateObject("WScript.Shell")

Set SapGuiAuto = Nothing
On Error Resume Next
Set SapGuiAuto = GetObject("SAPGUI")
On Error GoTo 0

If SapGuiAuto Is Nothing Then
    Set fso = CreateObject("Scripting.FileSystemObject")

    sapPath = "C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"
    If Not fso.FileExists(sapPath) Then
        sapPath = "C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe"
    End If

    If Not fso.FileExists(sapPath) Then
        MsgBox "saplogon.exe bulunamadi.", vbCritical
        WScript.Quit 1
    End If

    WshShell.Run """" & sapPath & """"

    For i = 1 To 30
        WScript.Sleep 500
        On Error Resume Next
        Set SapGuiAuto = GetObject("SAPGUI")
        On Error GoTo 0
        If Not SapGuiAuto Is Nothing Then Exit For
    Next
End If

If SapGuiAuto Is Nothing Then
    MsgBox "SAP Logon scripting motoruna baglanilamadi.", vbCritical
    WScript.Quit 1
End If

Set application = SapGuiAuto.GetScriptingEngine

Set connection = application.OpenConnection(CONNECTION_NAME, True)
Set session = connection.Children(0)

loginReady = False
For i = 1 To 20
    If Not session.findById("wnd[0]/usr/txtRSYST-BNAME", False) Is Nothing Then
        loginReady = True
        Exit For
    End If
    WScript.Sleep 500
Next

If Not loginReady Then
    MsgBox "SAP giris ekrani acilmadi.", vbCritical
    WScript.Quit 1
End If

session.findById("wnd[0]").maximize
session.findById("wnd[0]/usr/txtRSYST-BNAME").text = SAP_USER
session.findById("wnd[0]/usr/txtRSYST-LANGU").text = LOGON_LANGUAGE

If SAP_USER = "" Or SAP_PASSWORD = "" Then
    session.findById("wnd[0]/usr/pwdRSYST-BCODE").setFocus
    WScript.Quit 0
End If

session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = SAP_PASSWORD
session.findById("wnd[0]").sendVKey 0
