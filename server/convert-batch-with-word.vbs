Option Explicit

Dim word, document, fileSystem, pageFile, pageRange, outputPath, pageCount, index, bookmarkName, message
Set word = Nothing
Set document = Nothing
Set fileSystem = Nothing
Set pageFile = Nothing

If WScript.Arguments.Count <> 4 Then
  WScript.Echo "Expected combined DOCX, PDF, page map, and candidate count."
  WScript.Quit 1
End If

On Error Resume Next
Set fileSystem = CreateObject("Scripting.FileSystemObject")
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

word.Visible = False
word.DisplayAlerts = 0
word.ScreenUpdating = False
Set document = word.Documents.Open(WScript.Arguments(0), False, True, False)
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

document.Repaginate
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

pageCount = document.ComputeStatistics(2)
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

Set pageFile = fileSystem.CreateTextFile(WScript.Arguments(2), True, False)
pageFile.WriteLine CStr(pageCount)
For index = 1 To CInt(WScript.Arguments(3))
  bookmarkName = "OfferCandidate_" & CStr(index)
  If Not document.Bookmarks.Exists(bookmarkName) Then
    Fail "Word could not locate the page marker for candidate " & CStr(index) & "."
  End If
  Set pageRange = document.Bookmarks(bookmarkName).Range
  pageFile.WriteLine CStr(pageRange.Information(3))
Next
pageFile.Close
Set pageFile = Nothing

outputPath = WScript.Arguments(1)
document.ExportAsFixedFormat outputPath, 17
If Err.Number <> 0 Then
  message = Err.Description
  Err.Clear
  Fail message
End If

document.Close False
word.Quit False
Set document = Nothing
Set word = Nothing
WScript.Quit 0

Sub Fail(reason)
  On Error Resume Next
  WScript.Echo reason
  If Not (pageFile Is Nothing) Then
    pageFile.Close
    Set pageFile = Nothing
  End If
  If Not (document Is Nothing) Then
    document.Close False
    Set document = Nothing
  End If
  If Not (word Is Nothing) Then
    word.Quit False
    Set word = Nothing
  End If
  WScript.Quit 1
End Sub
