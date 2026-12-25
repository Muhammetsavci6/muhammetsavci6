Option Explicit

' Opens SAP Logon, connects to a system and logs in with SAP GUI Scripting.
'
' Setup:
'   1. Set CONNECTION_NAME to the entry name shown in your SAP Logon list.
'   2. Define the Windows user environment variables SAP_USER and SAP_PASSWORD.
'      SAP_PASSWORD is optional: without it, you type the password yourself.
' Never write real credentials or system names into a file you share.

Const CONNECTION_NAME = "YOUR_SAP_CONNECTION_NAME"
Const LOGON_LANGUAGE = "tr"

Dim WshShell, fso, sapPath, SapGuiAuto, application, connection, session, i
Dim sapUser, sapPassword, loginReady

Set WshShell = CreateObject("WScript.Shell")
sapUser = WshShell.Environment("PROCESS")("SAP_USER")
sapPassword = WshShell.Environment("PROCESS")("SAP_PASSWORD")

' 1. Start SAP Logon if it is not running and wait for the scripting engine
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

' 2. Open the connection
Set connection = application.OpenConnection(CONNECTION_NAME, True)
Set session = connection.Children(0)

' 3. Wait for the login screen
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

' 4. Log in
session.findById("wnd[0]").maximize
session.findById("wnd[0]/usr/txtRSYST-BNAME").text = sapUser
session.findById("wnd[0]/usr/txtRSYST-LANGU").text = LOGON_LANGUAGE

If sapUser = "" Or sapPassword = "" Then
    ' Leave the login screen open so the user can complete it
    session.findById("wnd[0]/usr/pwdRSYST-BCODE").setFocus
    WScript.Quit 0
End If

session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = sapPassword
session.findById("wnd[0]").sendVKey 0

' Optional: confirm the multiple logon warning (wnd[1])
' WScript.Sleep 800
' If Not session.findById("wnd[1]", False) Is Nothing Then
'     If Not session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2", False) Is Nothing Then
'         session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2").select
'     End If
'     session.findById("wnd[1]/tbar[0]/btn[0]").press
' End If

' Optional: open a transaction after login
' WScript.Sleep 800
' session.findById("wnd[0]/tbar[0]/okcd").text = "/nYOUR_TCODE"
' session.findById("wnd[0]").sendVKey 0
