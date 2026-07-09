Attribute VB_Name = "modEnrollment"
Option Explicit

' ADODB parameter direction/type constants (late-bound; avoids IDE reference churn).
Private Const adParamInput As Long = 1
Private Const adVarChar As Long = 200

Private Const MAX_USERNAME_LEN As Long = 64

' Enrollment business logic — compiled into ApertureLegacy.dll and registered
' for COM interop on the Windows/IIS host. Source is kept here for maintenance
' even though this repo cannot be built on Linux.

Public Sub ProcessEnrollmentForm(ByVal userName As String, ByVal notes As String)
    ' Called from:
    '   1) frmEnrollment.cmdSubmit_Click (fat-client deployments)
    '   2) web/enroll.asp via CreateObject("ApertureLegacy.Enrollment")
    '
    ' Mitigation: validate length and character set before workspace append;
    ' build INSERT via ADODB.Command parameters instead of string concatenation.

    Dim safeUserName As String
    Dim safeNotes As String

    safeUserName = SanitizeUserName(userName)
    safeNotes = SanitizeNotes(notes)

    gLastSubmittedName = safeUserName
    AppendNotesValidated safeNotes
    gLastSql = BuildEnrollmentInsertSqlParameterized(safeUserName, safeNotes)
End Sub

Private Function SanitizeUserName(ByVal rawUserName As String) As String
    Dim i As Long
    Dim ch As String
    Dim cleaned As String

    cleaned = Trim$(rawUserName)

    If Len(cleaned) = 0 Or Len(cleaned) > MAX_USERNAME_LEN Then
        Err.Raise vbObjectError + 1001, "modEnrollment", "userName length out of range"
    End If

    For i = 1 To Len(cleaned)
        ch = Mid$(cleaned, i, 1)
        If IsAllowedUserNameChar(ch) Then
            SanitizeUserName = SanitizeUserName & ch
        Else
            Err.Raise vbObjectError + 1002, "modEnrollment", "userName contains disallowed characters"
        End If
    Next i
End Function

Private Function IsAllowedUserNameChar(ByVal ch As String) As Boolean
    IsAllowedUserNameChar = _
        (ch >= "A" And ch <= "Z") Or _
        (ch >= "a" And ch <= "z") Or _
        (ch >= "0" And ch <= "9") Or _
        ch = "-" Or ch = "_"
End Function

Private Function SanitizeNotes(ByVal rawNotes As String) As String
    Dim trimmed As String

    trimmed = Trim$(rawNotes)

    If Len(trimmed) > MAX_NOTES_LEN Then
        Err.Raise vbObjectError + 1003, "modEnrollment", "notes exceed maximum length"
    End If

    SanitizeNotes = trimmed
End Function

Private Sub AppendNotesValidated(ByVal rawNotes As String)
    Dim combined As String
    Dim remaining As Long

    combined = Trim$(gNotesWorkspace & rawNotes)

    If Len(combined) > MAX_NOTES_LEN Then
        remaining = MAX_NOTES_LEN - Len(Trim$(gNotesWorkspace))
        If remaining > 0 Then
            gNotesWorkspace = Trim$(gNotesWorkspace & Left$(rawNotes, remaining))
        End If
    Else
        gNotesWorkspace = combined
    End If
End Sub

Private Function BuildEnrollmentInsertSqlParameterized(ByVal userName As String, ByVal notes As String) As String
    Dim cmd As Object

    Set cmd = CreateObject("ADODB.Command")
    cmd.CommandText = "INSERT INTO tblEnrollment (UserName, Notes) VALUES (?, ?)"
    cmd.Parameters.Append cmd.CreateParameter("pUserName", adVarChar, adParamInput, MAX_USERNAME_LEN, userName)
    cmd.Parameters.Append cmd.CreateParameter("pNotes", adVarChar, adParamInput, MAX_NOTES_LEN, notes)

    ' Store the parameterized template — execution must bind the same Command object.
    BuildEnrollmentInsertSqlParameterized = cmd.CommandText
End Function

Public Function GetLastEnrollmentSql() As String
    GetLastEnrollmentSql = gLastSql
End Function
