VERSION 5.00
Begin VB.Form FormLogin 
   BackColor       =   &H0080C0FF&
   Caption         =   "Sistema GCR - Ingresar"
   ClientHeight    =   6735
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5700
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   5700
   StartUpPosition =   3  'Windows Default
   Begin VB.Data DataUsuario 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   3600
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   5160
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Ver contraseña"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   960
      TabIndex        =   6
      Top             =   5160
      Width           =   3855
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Ingresar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      TabIndex        =   4
      Top             =   5640
      Width           =   3855
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      IMEMode         =   3  'DISABLE
      Left            =   960
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   4560
      Width           =   3855
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   0
      Top             =   3720
      Width           =   3855
   End
   Begin VB.Image Image1 
      Height          =   3030
      Left            =   1440
      Picture         =   "Form0.frx":0000
      Top             =   240
      Width           =   2940
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Desarrollado por Guillermo Daniel Bouix ®"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   255
      Left            =   960
      TabIndex        =   5
      Top             =   6360
      Width           =   3855
   End
   Begin VB.Label Label3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Contraseña:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   960
      TabIndex        =   2
      Top             =   4320
      Width           =   3855
   End
   Begin VB.Label Label2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   960
      TabIndex        =   1
      Top             =   3480
      Width           =   3855
   End
End
Attribute VB_Name = "FormLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_Click()

If Check1.Value = 1 Then
    Text2.PasswordChar = ""
ElseIf Check1.Value = 0 Then
    Text2.PasswordChar = "*"
End If

End Sub
Private Sub Command1_Click()
Dim usuario As String
Dim contrasena As String
Dim encontrado As Boolean

usuario = Trim(Text1.Text)
contrasena = Trim(Text2.Text)
encontrado = False

DataUsuario.Recordset.MoveFirst

Do While Not DataUsuario.Recordset.EOF
    If Trim(DataUsuario.Recordset!usuario) = usuario And _
       Trim(DataUsuario.Recordset!contrasena) = contrasena Then

        MDIForm1.rol_usuario = DataUsuario.Recordset!rol
        MDIForm1.Show
        FormLogin.Hide
        encontrado = True
        Exit Do
    End If

    DataUsuario.Recordset.MoveNext
Loop

If Not encontrado Then
    MsgBox "Usuario o contraseña incorrectos", vbExclamation, "Usuario Incorrecto"
End If

End Sub


Private Sub Form_Activate()

DataUsuario.RecordSource = "SELECT * FROM usuarios"
DataUsuario.Refresh

End Sub

Private Sub Form_Load()

DataUsuario.DatabaseName = App.Path & "\database.mdb"

End Sub
