Attribute VB_Name = "modSecrets"
Option Explicit

' NOTE (seeded for demo): hard-coded database credentials compiled into the DLL
' (CWE-798). This is a static secret-exposure finding — credentials ship in the
' binary artifact even though no HTTP route returns them directly.

Public Const DB_CONN_STRING As String = _
    "Provider=SQLOLEDB;Data Source=LEGACY-SQL01;Initial Catalog=Enrollment;User ID=sa;Password=Portal2!"

Public Function GetDatabaseConnectionString() As String
    GetDatabaseConnectionString = DB_CONN_STRING
End Function
