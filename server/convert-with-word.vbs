Option Explicit

Dim inputPath, outputPath, word, document, message, index
If WScript.Arguments.Count < 2 Or (WScript.Arguments.Count Mod 2) <> 0 Then
  WScript.Echo "Expected one or more input DOCX and output PDF path pairs."
  WScript.Quit 1
End If

Set word = Nothing
Set document = Nothing

On Error Resume Next
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

word.Visible = False
word.DisplayAlerts = 0
For index = 0 To WScript.Arguments.Count - 1 Step 2
  inputPath = WScript.Arguments(index)
  outputPath = WScript.Arguments(index + 1)
  Set document = word.Documents.Open(inputPath, False, True, False)
  If Err.Number <> 0 Then
    message = Err.Description
    Err.Clear
    Fail message
  End If

  document.ExportAsFixedFormat outputPath, 17
  If Err.Number <> 0 Then
    message = Err.Description
    Err.Clear
    Fail message
  End If

  document.Close False
  Set document = Nothing
Next

word.Quit False
Set word = Nothing
WScript.Quit 0

Sub Fail(reason)
  On Error Resume Next
  If Not (document Is Nothing) Then
    document.Close False
    Set document = Nothing
  End If
  If Not (word Is Nothing) Then
    word.Quit False
    Set word = Nothing
  End If
  WScript.Echo "Word PDF export failed: " & reason
  WScript.Quit 1
End Sub
