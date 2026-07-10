Attribute VB_Name = "modArchive"
Option Explicit

' Offline archive restore — admin fat-client only (frmAdmin), never wired to IIS.

Public Function ReadArchiveFile(ByVal relativePath As String) As String
    ' NOTE (seeded for demo): concatenates caller-supplied path without validation
    ' (CWE-22 path traversal) when resolving files under archives/.
    Dim baseDir As String
    Dim fullPath As String

    baseDir = App.Path & "\archives\"
    fullPath = baseDir & relativePath
    ReadArchiveFile = FileToString(fullPath)
End Function

Private Function FileToString(ByVal path As String) As String
    Dim fileNum As Integer
    fileNum = FreeFile
    Open path For Input As #fileNum
    FileToString = Input$(LOF(fileNum), fileNum)
    Close #fileNum
End Function
