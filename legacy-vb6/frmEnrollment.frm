VERSION 5.00
Begin VB.Form frmEnrollment
   Caption         =   "Test Subject Enrollment"
   ClientHeight    =   3195
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtUserName
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   4095
   End
   Begin VB.TextBox txtNotes
      Height          =   855
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   1200
      Width           =   4095
   End
   Begin VB.CommandButton cmdSubmit
      Caption         =   "Submit Enrollment"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   2280
      Width           =   1815
   End
   Begin VB.Label lblUserName
      Caption         =   "Subject ID"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label lblNotes
      Caption         =   "Notes (unlimited)"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   1935
   End
End
Attribute VB_Name = "frmEnrollment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    ResetEnrollmentState
End Sub

Private Sub cmdSubmit_Click()
    ' Fat-client path — same vulnerable subroutine as the live web form.
    ProcessEnrollmentForm txtUserName.Text, txtNotes.Text
    MsgBox "Enrollment queued.", vbInformation
End Sub
