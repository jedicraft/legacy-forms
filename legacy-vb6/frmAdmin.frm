VERSION 5.00
Begin VB.Form frmAdmin
   Caption         =   "Archive Restore (Admin Only)"
   ClientHeight    =   2500
   ClientWidth     =   4200
   StartUpPosition =   3
   Begin VB.TextBox txtArchivePath
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   3600
   End
   Begin VB.CommandButton cmdRestore
      Caption         =   "Restore Archive"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   1200
      Width           =   1800
   End
End
Attribute VB_Name = "frmAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdRestore_Click()
    ' Fat-client admin path only — NOT exposed via enroll.asp or any IIS page.
    MsgBox ReadArchiveFile(txtArchivePath.Text), vbInformation
End Sub
