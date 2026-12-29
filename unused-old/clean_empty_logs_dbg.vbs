' VBScript: Remove empty .bag and matching .csv
Dim fso, folder, file, bagName, csvName
Dim folderPath

folderPath = "C:\drivers\K114\kwrtscycle" ' Change if needed

Set fso = CreateObject("Scripting.FileSystemObject")
Set folder = fso.GetFolder(folderPath)

For Each file In folder.Files
    If LCase(fso.GetExtensionName(file.Name)) = "bag" Then
        If file.Size = 0 Then
            bagName = file.Name
            csvName = fso.GetBaseName(bagName) & ".csv"

            ' Delete .bag file
            On Error Resume Next
            fso.DeleteFile folderPath & "\" & bagName, True
            If Err.Number = 0 Then
                WScript.Echo "Deleted: " & bagName
            Else
                WScript.Echo "Failed to delete: " & bagName & " (Error " & Err.Number & ")"
                Err.Clear
            End If
            On Error GoTo 0

            ' Delete matching .csv file if exists
            If fso.FileExists(folderPath & "\" & csvName) Then
                On Error Resume Next
                fso.DeleteFile folderPath & "\" & csvName, True
                If Err.Number = 0 Then
                    WScript.Echo "Deleted: " & csvName
                Else
                    WScript.Echo "Failed to delete: " & csvName & " (Error " & Err.Number & ")"
                    Err.Clear
                End If
                On Error GoTo 0
            Else
                WScript.Echo "No matching CSV for: " & bagName
            End If
        End If
    End If
Next
