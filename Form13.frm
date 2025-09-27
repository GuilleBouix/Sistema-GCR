VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormVerMenu 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Menu"
   ClientHeight    =   6990
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   10695
   Begin VB.Data DataVerMenu 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6480
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form13.frx":0000
      Height          =   5415
      Left            =   120
      OleObjectBlob   =   "Form13.frx":001A
      TabIndex        =   5
      Top             =   1440
      Width           =   10455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Filtrar Por"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   10455
      Begin VB.OptionButton Option3 
         BackColor       =   &H0080C0FF&
         Caption         =   "Bebidas"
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
         Left            =   2280
         TabIndex        =   4
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Combos"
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
         Left            =   1080
         TabIndex        =   3
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H0080C0FF&
         Caption         =   "Menu"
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
         Left            =   120
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Menu Actual"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10455
   End
End
Attribute VB_Name = "FormVerMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()

DataVerMenu.RecordSource = "SELECT descripcion, precio FROM menu"
DataVerMenu.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "Descripcion"
DBGrid1.Columns(1).Caption = "Precio"

DBGrid1.Columns(0).Width = 4000
DBGrid1.Columns(1).Width = 3000

End Sub

Private Sub Form_Load()

DataVerMenu.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Option1_Click()

DataVerMenu.RecordSource = "SELECT descripcion, precio FROM menu"
DataVerMenu.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "Descripcion"
DBGrid1.Columns(1).Caption = "Precio"

DBGrid1.Columns(0).Width = 4000
DBGrid1.Columns(1).Width = 3000

End Sub

Private Sub Option2_Click()

DataVerMenu.RecordSource = "SELECT descripcion, precio FROM combos"
DataVerMenu.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "Descripcion"
DBGrid1.Columns(1).Caption = "Precio"

DBGrid1.Columns(0).Width = 4000
DBGrid1.Columns(1).Width = 3000

End Sub

Private Sub Option3_Click()

DataVerMenu.RecordSource = "SELECT stock.descripcion, precio_unitario FROM c_stock WHERE categoria = 'Bebidas'"
DataVerMenu.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "Descripcion"
DBGrid1.Columns(1).Caption = "Precio"

DBGrid1.Columns(0).Width = 4000
DBGrid1.Columns(1).Width = 3000

End Sub
