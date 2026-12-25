Option Explicit

' HOW TO USE
' 1. CONNECTION_NAME: the exact name in your SAP Logon list, e.g. "S4 - TEST [ABC]"
' 2. SAP_USER: your SAP username, e.g. "JDOE"
' 3. SAP_PASSWORD: your SAP password, or leave "" to type it on the login screen (safer)
' 4. LOGON_LANGUAGE: "en", "tr", "de", ...
' 5. Save the file and double-click it.
' Do not share or upload this file after adding your own details.

Const CONNECTION_NAME = "YOUR_SAP_CONNECTION_NAME"
Const SAP_USER = "YOUR_SAP_USERNAME"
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
        MsgBox "saplogon.exe was not found.", vbCritical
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
    MsgBox "Could not connect to the SAP Logon scripting engine.", vbCritical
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
    MsgBox "The SAP login screen did not appear.", vbCritical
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
