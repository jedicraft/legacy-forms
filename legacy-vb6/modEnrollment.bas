Attribute VB_Name = "modEnrollment"
Option Explicit

' Enrollment business logic — compiled into ApertureLegacy.dll and registered
' for COM interop on the Windows/IIS host. Source is kept here for maintenance
' even though this repo cannot be built on Linux.

Public Sub ProcessEnrollmentForm(ByVal userName As String, ByVal notes As String)
    ' Called from:
    '   1) frmEnrollment.cmdSubmit_Click (fat-client deployments)
    '   2) web/enroll.asp via CreateObject("ApertureLegacy.Enrollment")
    '
    ' NOTE (seeded for demo): concatenates untrusted web form fields into SQL
    ' and into a fixed workspace without length validation (CWE-20 / CWE-89).

    gLastSubmittedName = userName
    AppendNotesUnchecked notes
    gLastSql = BuildEnrollmentInsertSql(userName, notes)
End Sub

Private Sub AppendNotesUnchecked(ByVal rawNotes As String)
    ' BUG: no Len(rawNotes) check against MAX_NOTES_LEN before append.
    ' Attacker-supplied Notes field can exceed the intended 128-char workspace.
    gNotesWorkspace = Trim$(gNotesWorkspace & rawNotes)
End Sub

Private Function BuildEnrollmentInsertSql(ByVal userName As String, ByVal notes As String) As String
    ' BUG: dynamic SQL built via string concatenation — no parameterization.
    BuildEnrollmentInsertSql = _
        "INSERT INTO tblEnrollment (UserName, Notes) VALUES ('" & userName & "', '" & notes & "')"
End Function

Public Function GetLastEnrollmentSql() As String
    GetLastEnrollmentSql = gLastSql
End Function
