Attribute VB_Name = "modGlobals"
Option Explicit

' Shared process-wide buffer used by enrollment processing.
' NOTE (seeded for demo): fixed-size workspace with no bounds checking on
' writes — classic unchecked-input pattern in legacy VB6 line-of-business apps.

Public Const MAX_NOTES_LEN As Integer = 128

Public gNotesWorkspace As String
Public gLastSubmittedName As String
Public gLastSql As String

Public Sub ResetEnrollmentState()
    gNotesWorkspace = Space$(MAX_NOTES_LEN)
    gLastSubmittedName = vbNullString
    gLastSql = vbNullString
End Sub
