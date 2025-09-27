VERSION 5.00
Begin VB.MDIForm MDIForm1 
   Appearance      =   0  'Flat
   BackColor       =   &H0080C0FF&
   Caption         =   "Sistema GCR"
   ClientHeight    =   6975
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   14775
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   3  'Align Left
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6975
      Left            =   0
      ScaleHeight     =   465
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   113
      TabIndex        =   0
      Top             =   0
      Width           =   1695
      Begin VB.TextBox TextHora 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   5160
         Width           =   1455
      End
      Begin VB.Timer Timer1 
         Enabled         =   0   'False
         Left            =   0
         Top             =   0
      End
      Begin VB.TextBox TextFecha 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   4680
         Width           =   1455
      End
      Begin VB.CommandButton Command4 
         Height          =   615
         Left            =   120
         Picture         =   "MDIForm1.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   3960
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         Height          =   615
         Left            =   120
         Picture         =   "MDIForm1.frx":2D00
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   3240
         Width           =   1455
      End
      Begin VB.CommandButton Command2 
         Height          =   615
         Left            =   120
         Picture         =   "MDIForm1.frx":78BF
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   2520
         Width           =   1455
      End
      Begin VB.CommandButton Command1 
         Height          =   615
         Left            =   120
         Picture         =   "MDIForm1.frx":BFE4
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label1 
         BackColor       =   &H000080FF&
         Height          =   15000
         Left            =   1680
         TabIndex        =   1
         Top             =   0
         Width           =   135
      End
      Begin VB.Image Image1 
         Height          =   1455
         Left            =   150
         Picture         =   "MDIForm1.frx":10851
         Stretch         =   -1  'True
         Top             =   120
         Width           =   1455
      End
   End
   Begin VB.Menu categorias 
      Caption         =   "Categorias"
   End
   Begin VB.Menu menu 
      Caption         =   "Menu"
      Begin VB.Menu crear_menu 
         Caption         =   "Crear Menu"
      End
      Begin VB.Menu gestionar_menu 
         Caption         =   "Gestionar Menu"
      End
      Begin VB.Menu combos 
         Caption         =   "Combos"
      End
   End
   Begin VB.Menu movimientos 
      Caption         =   "Movimientos"
   End
   Begin VB.Menu opciones 
      Caption         =   "Opciones"
      Begin VB.Menu manual 
         Caption         =   "Manual de Usuario"
      End
      Begin VB.Menu politicas_privacidad 
         Caption         =   "Politicas de Privacidad"
      End
      Begin VB.Menu terminos_condiciones 
         Caption         =   "Terminos y Condiciones"
      End
   End
   Begin VB.Menu proveedores 
      Caption         =   "Proveedores"
   End
   Begin VB.Menu usuarios 
      Caption         =   "Usuarios"
   End
   Begin VB.Menu ver_menu 
      Caption         =   "Ver Menu"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public rol_usuario As String
Private Sub categorias_Click()

FormCategorias.Show

End Sub

Private Sub combos_Click()

FormCombos.Show

End Sub

Private Sub Command1_Click()

FormVentas.Show

End Sub

Private Sub Command2_Click()

FormInventario.Show

End Sub

Private Sub Command3_Click()

FormReportes.Show

End Sub

Private Sub Command4_Click()

' MDIForm1.Hide
Unload MDIForm1
FormLogin.Show

End Sub

Private Sub crear_menu_Click()

FormNuevoMenu.Show

End Sub

Private Sub gestionar_menu_Click()

FormGestionarMenus.Show

End Sub



Private Sub manual_Click()
Dim ruta As String
ruta = App.Path & "\manual\Sistema GCR - Manual de Usuario.pdf" 'O la ruta completa si está en otro lado

Call Shell("cmd /c start """" """ & ruta & """", vbHide)

End Sub

Private Sub MDIForm_Load()

Timer1.Interval = 1000 ' Cada 1 segundo
Timer1.Enabled = True

' MsgBox "Rol del usuario actual: " & rol_usuario, vbInformation, "Rol activo"

If rol_usuario <> "administrador" Then
    usuarios.Visible = False
    ver_menu.Visible = True
    categorias.Visible = False
    proveedores.Visible = False
    menu.Visible = False
    Command2.Enabled = False
End If

End Sub

Private Sub movimientos_Click()

FormMovimientos.Show

End Sub

Private Sub politicas_privacidad_Click()

FormPoliticas.Show

End Sub

Private Sub proveedores_Click()

FormProveedores.Show

End Sub
Private Sub reportes_Click()

FormReportes.Show

End Sub

Private Sub salir_Click()

' MDIForm1.Hide
Unload MDIForm1
FormLogin.Show

End Sub

Private Sub stock_Click()

FormInventario.Show

End Sub

Private Sub unidad_medida_Click()

FormUnidadMedida.Show

End Sub

Private Sub terminos_condiciones_Click()

FormTerms.Show

End Sub

Private Sub Timer1_Timer()

TextFecha.Text = Format(Date, "dd/mm/yyyy")
TextHora.Text = Format(Time, "hh:nn:ss")

End Sub

Private Sub usuarios_Click()

FormUsuarios.Show

End Sub

Private Sub ventas_Click()

FormVentas.Show

End Sub

Private Sub ver_menu_Click()

FormVerMenu.Show

End Sub
