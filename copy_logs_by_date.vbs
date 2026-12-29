' Prompt-based log copy tool for Windows XP
Option Explicit

Dim fso
Dim sourceDir, destDir
Dim year, month, day, datePrefix
Dim file, fileName

Set fso = CreateObject("Scripting.FileSystemObject")

sourceDir = "H:\kwrtscycle"
destDir = "C:\Documents and Settings\Usor\Мои документы\KW"

' Prompt user for date
WScript.StdOut.Write "Введіть рік (напр., 2022): "
year = WScript.StdIn.ReadLine
WScript.StdOut.Write "Введіть місяць (напр., 02): "
month = WScript.StdIn.ReadLine
WScript.StdOut.Write "Введіть день (напр., 20): "
day = WScript.StdIn.ReadLine

If Len(year) <> 4 Or Len(month) <> 2 Or Len(day) <> 2 Then
    WScript.Echo "Неправильний формат дати. Спробуйте знову."
    WScript.Quit
End If

datePrefix = year & month & day

' Ensure destination folder exists (recreate it)
If fso.FolderExists(destDir) Then
    fso.DeleteFolder destDir, True
End If
fso.CreateFolder destDir

' Copy matching files
For Each file In fso.GetFolder(sourceDir).Files
    fileName = fso.GetFileName(file)
    If (LCase(Right(fileName, 4)) = ".bag" Or LCase(Right(fileName, 4)) = ".csv") Then
        If Left(fileName, 8) = datePrefix Then
            fso.CopyFile file.Path, destDir & "\" & fileName, True
            matched = True
        End If
    End If
Next

If Not matched Then
    WScript.Echo "За вибраний період відсутні записи."
End If

WScript.StdOut.Write "Файли за " & day & "." & month & "." & year & " скопійовано до KW! Продовжуйте роботу."
