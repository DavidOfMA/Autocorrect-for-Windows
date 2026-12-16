Sub ExportAutoCorrectForAHK()
    Dim e As AutoCorrectEntry, s As String, v As String
    Dim n As Long, skipped As Long, path As String, st As Object
    For Each e In Application.AutoCorrect.Entries
        If e.RichText Or InStr(e.Name, vbTab) > 0 Then
            skipped = skipped + 1
        Else
            v = Replace(Replace(Replace(e.Value, vbCrLf, "`n"), vbCr, "`n"), vbLf, "`n")
            s = s & e.Name & vbTab & v & vbLf
            n = n + 1
        End If
    Next e
    path = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\WordAutoCorrect.txt"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText s
    st.SaveToFile path, 2
    st.Close
    MsgBox n & " entries exported to " & path & vbCr & skipped & " formatted entries skipped."
End Sub
