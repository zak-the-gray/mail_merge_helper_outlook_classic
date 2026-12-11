Attribute VB_Name = "MailMergeHelperButton"
Option Explicit

' Opens "Mail Merge Helper for Outlook (classic)" from an Outlook ribbon button.
' Requires the tool to be installed first with Install.bat
' (it lives in %LOCALAPPDATA%\MailMergeHelper).

Public Sub MailMergeHelper()
    Dim p As String
    p = Environ$("LOCALAPPDATA") & "\MailMergeHelper\MailMergeHelper.ps1"
    If Dir(p) = "" Then
        MsgBox "Mail Merge Helper is not installed." & vbCrLf & vbCrLf & _
               "Run Install.bat from the Mail Merge Helper folder first.", vbExclamation, "Mail Merge Helper"
        Exit Sub
    End If
    Shell "powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File """ & p & """", vbHide
End Sub
