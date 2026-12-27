Option Explicit
On Error Resume Next

Dim word, doc, docx, pdf
docx = WScript.Arguments(0)
pdf = WScript.Arguments(1)

Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
    WScript.Echo "CREATE_ERR: " & Err.Description
    WScript.Quit 1
End If

word.Visible = False
If Err.Number <> 0 Then
    WScript.Echo "VISIBLE_ERR: " & Err.Description
    Err.Clear
End If

Set doc = word.Documents.Open(docx)
If Err.Number <> 0 Then
    WScript.Echo "OPEN_ERR: " & Err.Description
    word.Quit
    WScript.Quit 2
End If

doc.ExportAsFixedFormat pdf, 17
If Err.Number <> 0 Then
    WScript.Echo "EXPORT_ERR: " & Err.Description
    Err.Clear
    doc.SaveAs2 pdf, 17
    If Err.Number <> 0 Then
        WScript.Echo "SAVEAS_ERR: " & Err.Description
    End If
End If

doc.Close False
word.Quit
WScript.Echo "DONE"
