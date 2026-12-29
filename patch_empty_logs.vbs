' VBScript: Fill empty .bag files with default line
Option Explicit

Dim fso, folder, file, filePath
Dim folderPath, outputText

folderPath = "H:\kwrtscycle" ' Change if needed
outputText = "000000000;0ml;NA"

Set fso = CreateObject("Scripting.FileSystemObject")
Set folder = fso.GetFolder(folderPath)

For Each file In folder.Files
    If LCase(fso.GetExtensionName(file.Name)) = "bag" Then
        filePath = folderPath & "\" & file.Name

        If file.Size = 0 Then
            On Error Resume Next
            WriteFile filePath, outputText
            If Err.Number = 0 Then
                WScript.Echo "Виправлено: " & file.Name
            Else
                WScript.Echo "!!! Помилка під час виправлення: " & file.Name & " (Код помилки " & Err.Number & ")"
                Err.Clear
            End If
            On Error GoTo 0
        End If
    End If
Next

' --- Helper: Write content to file
Sub WriteFile(path,content)
    Dim ts
    Set ts = fso.CreateTextFile(path, True) ' Overwrite = True
    ts.Write content
    ts.Close
End Sub

' pause
Dim shell
Set shell = CreateObject("Wscript.Shell")
shell.Run "cmd /c pause", 1, True