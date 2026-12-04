'*************************************************
'* File:      Start Clouds.vbs                   *
'* Project:   Start Clouds                       *
'* Author:    Andrey Vazanov                     *
'* License:   MIT (see LICENSE)                  *
'* Notice:    For personal use only.             *
'*            Provided "AS IS", see DISCLAIMER.md*
'*                                               *
'* Скрипт для подключения облачных хранилищ:     *
'*   - Яндекс Диск                               *
'*   - Google Drive (Drive File Stream)          *
'*   - Microsoft OneDrive                        *
'*************************************************

Option Explicit

Dim WshShell, fso
Dim yandexBaseDir, folder, subFolder, latestDate, yandexExe
Dim googleBaseDir, googleExe, onedrivePath
Dim reportMsg
Dim yandexOk, googleOk, onedriveOk

Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

WScript.Sleep 1000

yandexOk   = False
googleOk   = False
onedriveOk = False
reportMsg  = ""

' --- 1. Яндекс Диск (автопоиск актуальной версии и скрытый запуск) ---
yandexBaseDir = "E:\Users\rkod-ob-zav\AppData\Roaming\Yandex\YandexDisk2"
yandexExe = ""

If fso.FolderExists(yandexBaseDir) Then
    Set folder = fso.GetFolder(yandexBaseDir)
    latestDate = CDate("1970-01-01")
    For Each subFolder In folder.SubFolders
        If fso.FileExists(subFolder.Path & "\YandexDisk2.exe") Then
            If subFolder.DateLastModified > latestDate Then
                latestDate = subFolder.DateLastModified
                yandexExe = subFolder.Path & "\YandexDisk2.exe"
            End If
        End If
    Next
End If

If IsProcessRunning("YandexDisk2.exe") Then
    yandexOk = True
ElseIf yandexExe <> "" Then
    On Error Resume Next
    WshShell.Run """" & yandexExe & """ --hidden", 0, False
    On Error GoTo 0
    WScript.Sleep 3000
    If IsProcessRunning("YandexDisk2.exe") Then yandexOk = True
End If

' --- 2. Google Диск (автопоиск версии, запуск с проверкой результата) ---
googleBaseDir = "C:\Program Files\Google\Drive File Stream"
googleExe = ""

If fso.FolderExists(googleBaseDir) Then
    Set folder = fso.GetFolder(googleBaseDir)
    latestDate = CDate("1970-01-01")
    For Each subFolder In folder.SubFolders
        If fso.FileExists(subFolder.Path & "\GoogleDriveFS.exe") Then
            If subFolder.DateLastModified > latestDate Then
                latestDate = subFolder.DateLastModified
                googleExe = subFolder.Path & "\GoogleDriveFS.exe"
            End If
        End If
    Next
    If googleExe = "" Then
        If fso.FileExists(googleBaseDir & "\GoogleDriveFS.exe") Then
            googleExe = googleBaseDir & "\GoogleDriveFS.exe"
        End If
    End If
End If

If IsProcessRunning("GoogleDriveFS.exe") Then
    googleOk = True
ElseIf googleExe <> "" Then
    ' Первая попытка — с --startup_mode (как было раньше)
    On Error Resume Next
    WshShell.Run """" & googleExe & """ --startup_mode", 0, False
    On Error GoTo 0
    WScript.Sleep 5000

    ' Если не запустился — пробуем без флага (новые версии 134.x)
    If Not IsProcessRunning("GoogleDriveFS.exe") Then
        On Error Resume Next
        WshShell.Run """" & googleExe & """", 0, False
        On Error GoTo 0
        WScript.Sleep 5000
    End If

    If IsProcessRunning("GoogleDriveFS.exe") Then googleOk = True
End If

' --- 3. Microsoft OneDrive ---
onedrivePath = "C:\Program Files\Microsoft OneDrive\OneDrive.exe"

If Not fso.FileExists(onedrivePath) Then
    onedrivePath = WshShell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Microsoft\OneDrive\OneDrive.exe"
End If

If IsProcessRunning("OneDrive.exe") Then
    onedriveOk = True
ElseIf fso.FileExists(onedrivePath) Then
    On Error Resume Next
    WshShell.Run """" & onedrivePath & """ /background", 0, False
    On Error GoTo 0
    WScript.Sleep 3000
    If IsProcessRunning("OneDrive.exe") Then onedriveOk = True
End If

' --- Итоговое сообщение (только фактический статус) ---
If yandexOk Then
    reportMsg = reportMsg & "YandexDisk подключено" & vbCrLf
Else
    reportMsg = reportMsg & "YandexDisk не подключено" & vbCrLf
End If

If googleOk Then
    reportMsg = reportMsg & "GoogleDrive подключено" & vbCrLf
Else
    reportMsg = reportMsg & "GoogleDrive не подключено" & vbCrLf
End If

If onedriveOk Then
    reportMsg = reportMsg & "OneDrive подключено" & vbCrLf
Else
    reportMsg = reportMsg & "OneDrive не подключено" & vbCrLf
End If

If yandexOk And googleOk And onedriveOk Then
    MsgBox reportMsg, vbInformation, "Результат подключения хранилищ"
Else
    MsgBox reportMsg, vbExclamation, "Результат подключения хранилищ"
End If

Set fso = Nothing
Set WshShell = Nothing

' --- Проверка, запущен ли процесс (через WMI) ---
Function IsProcessRunning(procName)
    Dim wmi, colProc
    IsProcessRunning = False
    On Error Resume Next
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set colProc = wmi.ExecQuery("SELECT Name FROM Win32_Process WHERE Name='" & procName & "'")
    If Err.Number = 0 Then
        If colProc.Count > 0 Then IsProcessRunning = True
    End If
    On Error GoTo 0
End Function

'**************** End *************************