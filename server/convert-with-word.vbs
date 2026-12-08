Option Explicit

Dim inputPath, outputPath, word, document, message, index
Dim fileSystem, manifestFile, manifestLine, pathPair

If WScript.Arguments.Count < 1 Then
  WScript.Echo "Expected a conversion manifest or DOCX/PDF path pairs."
  WScript.Quit 1
End If

Set word = Nothing
Set document = Nothing
Set fileSystem = Nothing
Set manifestFile = Nothing

On Error Resume Next
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

word.Visible = False
word.DisplayAlerts = 0
word.ScreenUpdating = False

If WScript.Arguments.Count = 1 Then
  Set fileSystem = CreateObject("Scripting.FileSystemObject")
  Set manifestFile = fileSystem.OpenTextFile(WScript.Arguments(0), 1, False, -1)
  If Err.Number <> 0 Then
    message = Err.Description
    Err.Clear
    Fail message
  End If

  Do Until manifestFile.AtEndOfStream
    manifestLine = manifestFile.ReadLine
    If Len(manifestLine) > 0 Then
      pathPair = Split(manifestLine, vbTab)
      If UBound(pathPair) <> 1 Then Fail "The conversion manifest contains an invalid path pair."
      ExportDocument pathPair(0), pathPair(1)
    End If
  Loop
  manifestFile.Close
Else
  If (WScript.Arguments.Count Mod 2) <> 0 Then
    Fail "Expected one or more input DOCX and output PDF path pairs."
  End If
  For index = 0 To WScript.Arguments.Count - 1 Step 2
    ExportDocument WScript.Arguments(index), WScript.Arguments(index + 1)
  Next
End If

word.Quit False
Set word = Nothing
WScript.Quit 0

Sub ExportDocument(sourcePath, pdfPath)
  On Error Resume Next
  Set document = word.Documents.Open(sourcePath, False, True, False)
  If Err.Number <> 0 Then
    message = Err.Description
    Err.Clear
    Fail message
  End If

  document.ExportAsFixedFormat pdfPath, 17
  If Err.Number <> 0 Then
    message = Err.Description
    Err.Clear
    Fail message
  End If

  document.Close False
  Set document = Nothing
End Sub

Sub Fail(reason)
  On Error Resume Next
  If Not (document Is Nothing) Then
    document.Close False
    Set document = Nothing
  End If
  If Not (manifestFile Is Nothing) Then
    manifestFile.Close
    Set manifestFile = Nothing
  End If
  If Not (word Is Nothing) Then
    word.Quit False
    Set word = Nothing
  End If
  WScript.Echo "Word PDF export failed: " & reason
  WScript.Quit 1
End Sub
