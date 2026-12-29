' VBScript: Trim last 2 digits of the ID (first field) in each line of every .bag file
Dim fso, folder, file
Dim folderPath, filePath
Dim inputText, outputText
Dim lines, line, parts, fixedLine
Dim i

folderPath = "C:\drivers\K114\kwrtscycle" ' Set your folder path

Set fso = CreateObject("Scripting.FileSystemObject")
Set folder = fso.GetFolder(folderPath)

For Each file In folder.Files
    If LCase(fso.GetExtensionName(file.Name)) = "bag" Then
        filePath = folderPath & "\" & file.Name
	If file.Size > 0 Then
	    ' Read the file content
	    inputText = ReadFile(filePath)
	    If Len(inputText) > 0 Then
	        lines = Split(inputText, vbLf) ' Lf - Unix line ending, CrLf - Windows
	        outputText = ""

	        For i = 0 To UBound(lines)
	            line = lines(i)
	            If Trim(line) <> "" Then
	                parts = Split(line, ";")
	                If UBound(parts) >= 0 Then
	                    If Len(parts(0)) > 9 Then
	                        parts(0) = Left(parts(0), Len(parts(0)) - 2)
	                    End If
	                    fixedLine = Join(parts, ";")
	                    outputText = outputText & fixedLine & vbLf
	                Else
	                    outputText = outputText & Line & vbLf ' Preserve the line if unexpected
	                End If
	            End If
	        Next

	        ' Overwrite file with modified content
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
    End If
Next

' --- Helper: Read file content
Function ReadFile(path)
    Dim f
    Set f = fso.OpenTextFile(path, 1)
    ReadFile = f.ReadAll
    f.Close
End Function

' --- Helper: Write content to file
Sub WriteFile(path, content)
    Dim f
    Set f = fso.CreateTextFile(path, True) ' Overwrite = True
    f.Write content
    f.Close
End Sub
