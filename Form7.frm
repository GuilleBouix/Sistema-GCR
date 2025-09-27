VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form FormInventario 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Inventario"
   ClientHeight    =   7335
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   16335
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7335
   ScaleWidth      =   16335
   Begin VB.Data DataVerificar 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   1440
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6840
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.OptionButton Option5 
      BackColor       =   &H0080C0FF&
      Caption         =   "Sin Stock"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   15000
      TabIndex        =   47
      Top             =   195
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Motivo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   4080
      TabIndex        =   43
      Top             =   6840
      Visible         =   0   'False
      Width           =   7935
      Begin VB.CommandButton Command7 
         Caption         =   "Finalizar"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   5640
         TabIndex        =   46
         Top             =   1080
         Width           =   2175
      End
      Begin VB.TextBox Text5 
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
         TabIndex        =   45
         Top             =   600
         Width           =   7695
      End
      Begin VB.Label Label11 
         Caption         =   "Indica el motivo de esta actualizacion en el stock."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   44
         Top             =   360
         Width           =   7575
      End
   End
   Begin VB.Data DataMovStock 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "stock"
      Top             =   7320
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataMovimientoDetalle 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14040
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "movimiento_detalle"
      Top             =   8640
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataMovimiento 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14040
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "movimientos"
      Top             =   8160
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CheckBox CheckActualizacion 
      Caption         =   "Actualizacion"
      Height          =   315
      Left            =   14040
      TabIndex        =   42
      Top             =   7680
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CheckBox CheckEntrada 
      Caption         =   "Entrada"
      Height          =   315
      Left            =   14040
      TabIndex        =   41
      Top             =   7320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6840
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.OptionButton Option4 
      BackColor       =   &H0080C0FF&
      Caption         =   "Cantidad"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   13800
      TabIndex        =   39
      Top             =   195
      Width           =   1095
   End
   Begin VB.TextBox TextBuscador 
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
      Left            =   2400
      TabIndex        =   38
      Text            =   "Buscar stock"
      Top             =   120
      Width           =   6135
   End
   Begin VB.Data DataCategoria 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   16320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "categorias"
      Top             =   960
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataUnidadMedida 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   16320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "unidades_medida"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Continuar"
      Enabled         =   0   'False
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
      Left            =   14040
      TabIndex        =   8
      Top             =   6840
      Width           =   2175
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Actualizar Stock"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6135
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Visible         =   0   'False
      Width           =   16095
      Begin MSDBGrid.DBGrid DBGridProveedor 
         Bindings        =   "Form7.frx":0000
         Height          =   5655
         Left            =   120
         OleObjectBlob   =   "Form7.frx":001C
         TabIndex        =   31
         Top             =   6000
         Visible         =   0   'False
         Width           =   15855
      End
      Begin MSDBGrid.DBGrid DBGrid2 
         Bindings        =   "Form7.frx":09E7
         Height          =   5175
         Left            =   5280
         OleObjectBlob   =   "Form7.frx":09FB
         TabIndex        =   40
         Top             =   840
         Width           =   10695
      End
      Begin VB.CommandButton CommandLast 
         Caption         =   ">>"
         Enabled         =   0   'False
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
         Left            =   3120
         TabIndex        =   29
         Top             =   4920
         Width           =   495
      End
      Begin VB.CommandButton CommandNext 
         Caption         =   ">"
         Enabled         =   0   'False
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
         Left            =   2640
         TabIndex        =   28
         Top             =   4920
         Width           =   495
      End
      Begin VB.CommandButton CommandPrevious 
         Caption         =   "<"
         Enabled         =   0   'False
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
         Left            =   2160
         TabIndex        =   27
         Top             =   4920
         Width           =   495
      End
      Begin VB.Data Data1 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   13560
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "c_stock"
         Top             =   5640
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Data DataStock 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   14760
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "stock"
         Top             =   5640
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Eliminar"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3720
         TabIndex        =   37
         Top             =   5400
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Bindings        =   "Form7.frx":13BE
         Height          =   5175
         Left            =   15960
         OleObjectBlob   =   "Form7.frx":13D6
         TabIndex        =   36
         Top             =   840
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.TextBox TextID_Stock 
         DataField       =   "id_stock"
         DataSource      =   "Data1"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   8.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   35
         Top             =   4920
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton CommandFirst 
         Caption         =   "<<"
         Enabled         =   0   'False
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
         Left            =   1680
         TabIndex        =   30
         Top             =   4920
         Width           =   495
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Modificar"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1920
         TabIndex        =   26
         Top             =   5400
         Width           =   1455
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Nuevo"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   25
         Top             =   5400
         Width           =   1455
      End
      Begin VB.TextBox Text4 
         DataField       =   "precio_unitario"
         DataSource      =   "Data1"
         Enabled         =   0   'False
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
         TabIndex        =   24
         Top             =   4440
         Width           =   5055
      End
      Begin VB.TextBox Text3 
         DataField       =   "cantidad"
         DataSource      =   "Data1"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   120
         TabIndex        =   22
         Top             =   3720
         Width           =   5055
      End
      Begin MSDBCtls.DBCombo DBCombo2 
         Bindings        =   "Form7.frx":1DA9
         DataSource      =   "DataUnidadMedida"
         Height          =   360
         Left            =   120
         TabIndex        =   20
         Top             =   3000
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   635
         _Version        =   393216
         Enabled         =   0   'False
         ListField       =   "descripcion"
         BoundColumn     =   "id_unidad_medida"
         Text            =   "Unidad de Medida"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox Text2 
         DataField       =   "stock_minimo"
         DataSource      =   "Data1"
         Enabled         =   0   'False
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
         TabIndex        =   18
         Top             =   2280
         Width           =   5055
      End
      Begin MSDBCtls.DBCombo DBCombo1 
         Bindings        =   "Form7.frx":1DC8
         DataSource      =   "DataCategoria"
         Height          =   360
         Left            =   120
         TabIndex        =   16
         Top             =   1560
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   635
         _Version        =   393216
         Enabled         =   0   'False
         ListField       =   "categoria"
         BoundColumn     =   "id_categoria"
         Text            =   "Categoria"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox Text1 
         DataField       =   "stock.descripcion"
         DataSource      =   "Data1"
         Enabled         =   0   'False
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
         TabIndex        =   15
         Top             =   1080
         Width           =   5055
      End
      Begin VB.TextBox Text_Cuit 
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
         Left            =   12480
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   360
         Width           =   3500
      End
      Begin VB.TextBox Text_Direccion 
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
         Left            =   8880
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   360
         Width           =   3500
      End
      Begin VB.TextBox Text_Telefono 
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
         Left            =   5280
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   360
         Width           =   3500
      End
      Begin VB.TextBox Text_Proveedor 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   360
         Width           =   3500
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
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
         TabIndex        =   7
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox TextID_Proveedor 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   14760
         TabIndex        =   13
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label8 
         BackColor       =   &H0080C0FF&
         Caption         =   "Precio Unitario:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   4200
         Width           =   3975
      End
      Begin VB.Label Label7 
         BackColor       =   &H0080C0FF&
         Caption         =   "Cantidad:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   3480
         Width           =   3975
      End
      Begin VB.Label Label6 
         BackColor       =   &H0080C0FF&
         Caption         =   "Unidad de Medida:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   2760
         Width           =   3975
      End
      Begin VB.Label Label5 
         BackColor       =   &H0080C0FF&
         Caption         =   "Stock Minimo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   2040
         Width           =   3975
      End
      Begin VB.Label Label4 
         BackColor       =   &H0080C0FF&
         Caption         =   "Descripcion:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Width           =   3975
      End
      Begin VB.Label Label2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Proveedor:"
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
         TabIndex        =   6
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Proveedor"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   12480
      TabIndex        =   4
      Top             =   195
      Width           =   1215
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Categoria"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11280
      TabIndex        =   3
      Top             =   195
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Descripcion"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   9840
      TabIndex        =   1
      Top             =   195
      Value           =   -1  'True
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Actualizar Stock"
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
      TabIndex        =   0
      Top             =   120
      Width           =   2175
   End
   Begin MSDBGrid.DBGrid GrillaInventario 
      Bindings        =   "Form7.frx":1DE4
      Height          =   6135
      Left            =   120
      OleObjectBlob   =   "Form7.frx":1E01
      TabIndex        =   34
      Top             =   600
      Width           =   16095
   End
   Begin VB.Data DataInventario 
      Caption         =   "DataInventario"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   15120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "c_stock"
      Top             =   0
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataProveedor 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   18960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedores"
      Top             =   120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Label LabelCAT 
      Caption         =   "Categoria"
      Height          =   255
      Left            =   16320
      TabIndex        =   33
      Top             =   720
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label LabelUM 
      Caption         =   "Unid. Medida"
      Height          =   255
      Left            =   16320
      TabIndex        =   32
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Ordenar por:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8640
      TabIndex        =   2
      Top             =   195
      Width           =   1215
   End
End
Attribute VB_Name = "FormInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Function ObtenerDescripcionCategoria(idCategoria As Integer) As String
    ' Cambia el RecordSource para buscar la descripción correspondiente en DataCategoria
    DataCategoria.RecordSource = "SELECT * FROM Categoria WHERE id_categoria = " & idCategoria
    DataCategoria.Refresh
    
    If Not DataCategoria.Recordset.EOF Then
        ObtenerDescripcionCategoria = DataCategoria.Recordset.Fields("descripcion").Value
    Else
        ObtenerDescripcionCategoria = ""
    End If
End Function
Private Sub CargarDatosStock()
    ' Verifica que hay registros disponibles
    If Not DataStock.Recordset.EOF And Not DataStock.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID_Stock.Text = DataStock.Recordset.Fields("id_stock").Value
        Text1.Text = DataStock.Recordset.Fields("descripcion").Value
        DBCombo1.BoundText = ObtenerDescripcionCategoria(DataStock.Recordset.Fields("id_categoria").Value)
        Text2.Text = DataStock.Recordset.Fields("stock_minimo").Value
        DBCombo2.BoundText = DataStock.Recordset.Fields("id_unidad_medida").Value
        Text3.Text = DataStock.Recordset.Fields("cantidad").Value
        Text4.Text = DataStock.Recordset.Fields("precio_unitario").Value
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID.Text = ""
        Text1.Text = ""
    End If
End Sub
Private Sub Command1_Click()

If Command1.Caption = "Actualizar Stock" Then
    Command1.Caption = "Cancelar"
    Dim id_ultimo_movimiento As Integer
    Dim fecha As Date

    GrillaInventario.Visible = False
    Frame1.Visible = True
    Frame1.Enabled = True
    
    ' Crear un nuevo registro en "movimientos"
    DataMovimiento.Recordset.AddNew
    DataMovimiento.Recordset.Fields("fecha").Value = fecha
    DataMovimiento.Recordset.Fields("tipo_movimiento").Value = "-"
    DataMovimiento.Recordset.Fields("motivo").Value = "-"
    DataMovimiento.Recordset.Fields("id_usuario").Value = 1
    DataMovimiento.Recordset.Update
    DataMovimiento.Refresh

    ' Obtener el ID del movimiento recién creado para vincularlo con "movimiento_detalle"
    DataMovimiento.Recordset.MoveLast
    id_ultimo_movimiento = DataMovimiento.Recordset.Fields("id_movimiento").Value

    ' Crear un nuevo registro en "movimiento_detalle" con todos los campos inicializados a "-"
    DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle"
    DataMovimientoDetalle.Refresh
    DataMovimientoDetalle.Recordset.AddNew
    DataMovimientoDetalle.Recordset.Fields("id_movimiento").Value = id_ultimo_movimiento
    DataMovimientoDetalle.Recordset.Fields("nueva_descripcion").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("nueva_categoria").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("nuevo_stock_minimo").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("nueva_unidad_medida").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("nueva_cantidad").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("nuevo_precio_unitario").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_descripcion").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_categoria").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_stock_minimo").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_unidad_medida").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_cantidad").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("antes_precio_unitario").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_descripcion").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_categoria").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_stock_minimo").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_unidad_medida").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_cantidad").Value = "-"
    DataMovimientoDetalle.Recordset.Fields("despues_precio_unitario").Value = "-"
    DataMovimientoDetalle.Recordset.Update

    ' Cambia los nombres de las columnas para hacerlos más cortos
    DBGrid2.Columns(0).Caption = "ID"
    DBGrid2.Columns(1).Caption = "Descripcion"
    DBGrid2.Columns(2).Caption = "Categoria"
    DBGrid2.Columns(3).Caption = "U. Medida"
    DBGrid2.Columns(4).Caption = "Stock Min."
    DBGrid2.Columns(5).Caption = "Proveedor"
    DBGrid2.Columns(6).Caption = "Precio Unit."
    DBGrid2.Columns(7).Caption = "Cantidad"
    
    DBGrid2.Columns(0).Visible = False
    DBGrid2.Columns(1).Width = 2000
    DBGrid2.Columns(2).Width = 1000
    DBGrid2.Columns(3).Width = 1000

    ' Cambiar nombres de las columnas
    DBGridProveedor.Columns(0).Caption = "ID"
    DBGridProveedor.Columns(1).Caption = "Proveedor"
    DBGridProveedor.Columns(2).Caption = "Nro. Telefono"
    DBGridProveedor.Columns(3).Caption = "Correo"
    DBGridProveedor.Columns(4).Caption = "Direccion"
    DBGridProveedor.Columns(5).Caption = "Nro. CUIT"
    
    DBGridProveedor.Columns(0).Visible = False
    DBGridProveedor.Columns(1).Width = 3000
    DBGridProveedor.Columns(2).Width = 3000
    DBGridProveedor.Columns(3).Width = 3000
    DBGridProveedor.Columns(4).Width = 3000
    DBGridProveedor.Columns(5).Width = 3000

ElseIf Command1.Caption = "Cancelar" Then
    Dim id_movimiento_eliminar As Integer

    ' Eliminar el último registro en "movimientos" y "movimiento_detalle"
    DataMovimiento.Recordset.MoveLast
    id_movimiento_eliminar = DataMovimiento.Recordset.Fields("id_movimiento").Value

    ' Eliminar el registro en "movimiento_detalle" correspondiente al último "movimiento"
    DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & id_movimiento_eliminar
    DataMovimientoDetalle.Refresh
    If Not DataMovimientoDetalle.Recordset.EOF Then
        DataMovimientoDetalle.Recordset.MoveLast
        DataMovimientoDetalle.Recordset.Delete
    End If
    
    ' Eliminar el registro en "movimientos"
    DataMovimiento.Recordset.MoveLast
    DataMovimiento.Recordset.Delete

    Frame1.Visible = False
    Command2.Enabled = False
    
    GrillaInventario.Visible = True
    
    Text_Proveedor.Text = ""
    Text_Telefono.Text = ""
    Text_Direccion.Text = ""
    Text_Cuit.Text = ""
    TextID_Proveedor.Text = ""
    
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    DBCombo1.Text = "Categoria"
    DBCombo2.Text = "Unidad de Medida"
    
    Command1.Caption = "Actualizar Stock"
    
    ' Cambia los nombres de las columnas para hacerlos más cortos
    DBGrid2.Columns(0).Caption = "ID"
    DBGrid2.Columns(1).Caption = "Descripcion"
    DBGrid2.Columns(2).Caption = "Categoria"
    DBGrid2.Columns(3).Caption = "U. Medida"
    DBGrid2.Columns(4).Caption = "Stock Min."
    DBGrid2.Columns(5).Caption = "Proveedor"
    DBGrid2.Columns(6).Caption = "Precio Unit."
    DBGrid2.Columns(7).Caption = "Cantidad"
    
    DBGrid2.Columns(0).Visible = False
    DBGrid2.Columns(1).Width = 2000
    DBGrid2.Columns(2).Width = 1000
    DBGrid2.Columns(3).Width = 1000
End If

End Sub

Private Sub Command2_Click()

GrillaInventario.Visible = True
Frame1.Enabled = False
Command1.Caption = "Actualizar Stock"
Command1.Enabled = False
Command2.Enabled = False

Frame2.Top = 2520
Frame2.Visible = True

Text5.SetFocus

End Sub

Private Sub Command3_Click()

DBGridProveedor.Visible = True
DBGridProveedor.Top = 360

End Sub

Private Sub Command4_Click()

If Command4.Caption = "Nuevo" Then
    Command4.Caption = "Cancelar"
    Command5.Enabled = False
    Command6.Enabled = False
    
    Text1.Enabled = True
    Text1.Text = ""
    Text1.SetFocus
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    DBCombo1.Text = "Categoria"
    DBCombo2.Text = "Unidad de Medida"
    TextID_Stock.Text = ""
    
    CommandFirst.Enabled = False
    CommandPrevious.Enabled = False
    CommandNext.Enabled = False
    CommandLast.Enabled = False
    
    ' Cambia los nombres de las columnas para hacerlos más cortos
    DBGrid2.Columns(0).Caption = "ID"
    DBGrid2.Columns(1).Caption = "Descripcion"
    DBGrid2.Columns(2).Caption = "Categoria"
    DBGrid2.Columns(3).Caption = "U. Medida"
    DBGrid2.Columns(4).Caption = "Stock Min."
    DBGrid2.Columns(5).Caption = "Proveedor"
    DBGrid2.Columns(6).Caption = "Precio Unit."
    DBGrid2.Columns(7).Caption = "Cantidad"
    
    DBGrid2.Columns(0).Visible = False
    DBGrid2.Columns(1).Width = 2000
    DBGrid2.Columns(2).Width = 1000
    DBGrid2.Columns(3).Width = 1000
ElseIf Command4.Caption = "Cancelar" Then
    Text1.Enabled = False
    DBCombo1.Enabled = False
    DBCombo1.Text = "Categoria"
    Text2.Enabled = False
    DBCombo2.Enabled = False
    DBCombo2.Text = "Unidad de Medida"
    Text3.Enabled = False
    Text4.Enabled = False
    
    Command5.Caption = "Modificar"
    
    Command4.Caption = "Nuevo"
    Command5.Enabled = True
    Command6.Enabled = True

    CommandFirst.Enabled = True
    CommandPrevious.Enabled = True
    CommandNext.Enabled = True
    CommandLast.Enabled = True
    
    DataStock.Refresh
    Data1.Refresh
    
    If Not Data1.Recordset.EOF And Not Data1.Recordset.BOF Then
        Data1.Recordset.MoveFirst
    End If
    If Not DataStock.Recordset.EOF And Not DataStock.Recordset.BOF Then
        DataStock.Recordset.MoveFirst
    End If

    
    ' Refrescar el DBGrid
    DBGrid2.Refresh
    
    ' Cambia los nombres de las columnas para hacerlos más cortos
    DBGrid2.Columns(0).Caption = "ID"
    DBGrid2.Columns(1).Caption = "Descripcion"
    DBGrid2.Columns(2).Caption = "Categoria"
    DBGrid2.Columns(3).Caption = "U. Medida"
    DBGrid2.Columns(4).Caption = "Stock Min."
    DBGrid2.Columns(5).Caption = "Proveedor"
    DBGrid2.Columns(6).Caption = "Precio Unit."
    DBGrid2.Columns(7).Caption = "Cantidad"
    
    DBGrid2.Columns(0).Visible = False
    DBGrid2.Columns(1).Width = 2000
    DBGrid2.Columns(2).Width = 1000
    DBGrid2.Columns(3).Width = 1000
ElseIf Command4.Caption = "Registrar" Then
    If DBCombo1.Text <> "Categoria" And DBCombo2.Text <> "Unidad de Medida" Then
        
        ' Captura de datos de los TextBox
        descripcion = Text1.Text
        categoria = Val(DBCombo1.BoundText)
        stock_minimo = CDbl(Text2.Text)
        unidad_medida = Val(DBCombo2.BoundText)
        cantidad = CDbl(Text3.Text)
        precio_unitario = CDbl(Text4.Text)
        id_proveedor = Val(TextID_Proveedor.Text)
        
        ' Verificar que los cinco campos no estén vacíos
        If Trim(descripcion) = "" Or Trim(categoria) = "" Or Trim(stock_minimo) = "" Or Trim(unidad_medida) = "" Or Trim(cantidad) = "" Or Trim(precio_unitario) = "" Then
            MsgBox "Completa todos los campos.", vbExclamation
            Exit Sub
        End If

        ' Verificar si ya existe un stock con la misma descripción
        Dim existeDuplicado As Boolean
        existeDuplicado = False
        
        Data2.RecordSource = "SELECT * FROM stock WHERE descripcion = '" & descripcion & "'"
        Data2.Refresh
        
        If Not Data2.Recordset.EOF Then
            existeDuplicado = True
        End If
        
        If existeDuplicado Then
            MsgBox "Ya existe un producto con esa descripción.", vbExclamation, "Duplicado"
            Exit Sub
        End If

        ' Agregar el nuevo ingrediente a la tabla
        DataStock.Recordset.AddNew ' Comienza un nuevo registro
        DataStock.Recordset.Fields("descripcion").Value = descripcion ' Asigna la descripcion
        DataStock.Recordset.Fields("id_categoria").Value = categoria ' Asigna la categoria
        DataStock.Recordset.Fields("stock_minimo").Value = stock_minimo ' Asigna el stock minimo
        DataStock.Recordset.Fields("id_unidad_medida").Value = unidad_medida ' Asigna la unidad de medida
        DataStock.Recordset.Fields("cantidad").Value = cantidad ' Asigna la cantidad
        DataStock.Recordset.Fields("precio_unitario").Value = precio_unitario ' Asigna precio unitario
        DataStock.Recordset.Fields("id_proveedor").Value = id_proveedor ' Asigna proveedor
        DataStock.Recordset.Update ' Guarda el nuevo registro
    
    
    
        ' ----------- MOVIMIENTO -------------------------------------------------------------------------------------
        Dim id_movimiento_eliminar As Integer
        Dim id_ultimo_movimiento As Integer
    
        ' Eliminar el último registro en "movimientos" y "movimiento_detalle"
        DataMovimiento.Recordset.MoveLast
        id_movimiento_eliminar = DataMovimiento.Recordset.Fields("id_movimiento").Value
        
        ' Eliminar el registro en "movimiento_detalle" correspondiente al último "movimiento"
        DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & id_movimiento_eliminar
        DataMovimientoDetalle.Refresh
        
        ' Verificar si el Recordset no está vacío
        If Not DataMovimientoDetalle.Recordset.EOF Then
            ' Mover al último registro del detalle de movimiento
            DataMovimientoDetalle.Recordset.MoveLast
        
            ' Comprobar los valores de los campos "nuevo_", "antes_" y "despues_"
            If DataMovimientoDetalle.Recordset.Fields("nueva_descripcion").Value = "-" And _
               DataMovimientoDetalle.Recordset.Fields("antes_descripcion").Value = "-" And _
               DataMovimientoDetalle.Recordset.Fields("despues_descripcion").Value = "-" Then
               
                ' Si todos los campos tienen "-", eliminar el registro
                DataMovimientoDetalle.Recordset.Delete
            End If
        End If
        
        ' Obtener el último ID de movimiento
        DataMovimiento.Recordset.MoveLast
        id_ultimo_movimiento = DataMovimiento.Recordset.Fields("id_movimiento").Value
        
        ' Insertar los datos del nuevo movimiento en movimiento_detalle
        DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_detalle_movimiento = " & id_ultimo_movimiento
        DataMovimientoDetalle.Refresh
        DataMovimientoDetalle.Recordset.AddNew
        
        ' Asignar los valores de los TextBox y ComboBox al registro de movimiento
        DataMovimientoDetalle.Recordset.Fields("id_movimiento").Value = id_ultimo_movimiento
        DataMovimientoDetalle.Recordset.Fields("nueva_descripcion").Value = Text1.Text
        DataMovimientoDetalle.Recordset.Fields("nueva_categoria").Value = DBCombo1.Text
        DataMovimientoDetalle.Recordset.Fields("nuevo_stock_minimo").Value = Text2.Text
        DataMovimientoDetalle.Recordset.Fields("nueva_unidad_medida").Value = DBCombo2.Text
        DataMovimientoDetalle.Recordset.Fields("nueva_cantidad").Value = Text3.Text
        DataMovimientoDetalle.Recordset.Fields("nuevo_precio_unitario").Value = Text4.Text
        
        ' Estos campos de "antes_" y "despues_" puedes asignarlos según las necesidades de tu lógica.
        ' Por ejemplo, puedes dejar valores en blanco o asignar el mismo valor de "nuevo_" o "nueva_" si aún no hay datos anteriores.
        DataMovimientoDetalle.Recordset.Fields("antes_descripcion").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("antes_categoria").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("antes_stock_minimo").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("antes_unidad_medida").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("antes_cantidad").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("antes_precio_unitario").Value = "-"
        
        ' Los valores después del movimiento pueden dejarse en blanco si aún no han cambiado
        DataMovimientoDetalle.Recordset.Fields("despues_descripcion").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("despues_categoria").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("despues_stock_minimo").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("despues_unidad_medida").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("despues_cantidad").Value = "-"
        DataMovimientoDetalle.Recordset.Fields("despues_precio_unitario").Value = "-"
        
        DataMovimientoDetalle.Recordset.Update
        ' ------------------------------------------------------------------------------------------------------------
    
    
    
        ' Establecer la consulta para obtener el último id_stock registrado
        Data2.RecordSource = "SELECT TOP 1 descripcion, cantidad, id_proveedor, precio_unitario FROM stock ORDER BY id_stock DESC"
    
        Data2.Refresh
        
        ' Limpiar los TextBox después de guardar
        Text1.Text = ""
        Text1.Enabled = False
        Text2.Text = ""
        Text2.Enabled = False
        Text3.Enabled = False
        Text3.Text = ""
        Text4.Enabled = False
        Text4.Text = ""
        DBCombo1.Enabled = False
        DBCombo1.Text = "Categoria"
        DBCombo2.Enabled = False
        DBCombo2.Text = "Unidad de Medida"
        
        Command2.Enabled = True
        Command4.Caption = "Nuevo"
        Command5.Enabled = True
        Command6.Enabled = True
        CommandFirst.Enabled = True
        CommandPrevious.Enabled = True
        CommandNext.Enabled = True
        CommandLast.Enabled = True
        
        ' Actualizar las grilla
        DataStock.Refresh
        ' DataStock.Recordset.MoveLast
        Data1.Refresh
        DataInventario.Refresh
    
        CheckEntrada.Value = 1
    
        ' Cambia los nombres de las columnas para hacerlos más cortos
        DBGrid2.Columns(0).Caption = "ID"
        DBGrid2.Columns(1).Caption = "Descripcion"
        DBGrid2.Columns(2).Caption = "Categoria"
        DBGrid2.Columns(3).Caption = "U. Medida"
        DBGrid2.Columns(4).Caption = "Stock Min."
        DBGrid2.Columns(5).Caption = "Proveedor"
        DBGrid2.Columns(6).Caption = "Precio Unit."
        DBGrid2.Columns(7).Caption = "Cantidad"
        
        DBGrid2.Columns(0).Visible = False
        DBGrid2.Columns(1).Width = 2000
        DBGrid2.Columns(2).Width = 1000
        DBGrid2.Columns(3).Width = 1000
        
        Command1.Caption = "Actualizar Stock"
        Command1.Enabled = False
    
        MsgBox "Stock registrado exitosamente.", vbInformation, "Exito"
    Else
        MsgBox "Selecciona una Categoria o Unidad de Medida.", vbInformation, "Error"
    End If
End If

End Sub

Private Sub Command5_Click()

If Command5.Caption = "Modificar" Then
    ' Cambiar el texto del botón y habilitar los TextBox
    Command4.Caption = "Cancelar"
    Command5.Caption = "Guardar"

    Command6.Enabled = False

    Text1.Enabled = True
    Text2.Enabled = True
    Text3.Enabled = True
    Text4.Enabled = True
    DBCombo1.Enabled = True
    DBCombo2.Enabled = True
    
    CommandFirst.Enabled = False
    CommandPrevious.Enabled = False
    CommandNext.Enabled = False
    CommandLast.Enabled = False
Else
    ' Preguntar al usuario si desea guardar los cambios
    Dim respuesta As Integer
    Dim codigo_stock As Integer
    Dim id_movimiento_eliminar As Integer
    Dim id_ultimo_movimiento As Integer
    Dim descripcion_antes As String
    Dim categoria_antes As String
    Dim stock_minimo_antes As String
    Dim unidad_medida_antes As String
    Dim cantidad_antes As String
    Dim precio_unitario_antes As String
    
    codigo_stock = CInt(TextID_Stock)
    
    respuesta = MsgBox("¿Deseas guardar los cambios?", vbYesNo + vbQuestion, "Guardar Cambios")

    If respuesta = vbYes Then
        If DBCombo1.Text <> "Categoria" And DBCombo2.Text <> "Unidad de Medida" Then
            
            DataMovStock.RecordSource = "SELECT * FROM stock WHERE id_stock = " & codigo_stock
            DataMovStock.Refresh
            
            ' ----------- MOVIMIENTO -------------------------------------------------------------------------------------
    
            ' Eliminar el último registro en "movimientos" y "movimiento_detalle"
            DataMovimiento.Recordset.MoveLast
            id_movimiento_eliminar = DataMovimiento.Recordset.Fields("id_movimiento").Value
            
            ' Eliminar el registro en "movimiento_detalle" correspondiente al último "movimiento"
            DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & id_movimiento_eliminar
            DataMovimientoDetalle.Refresh
            
            ' Verificar si el Recordset no está vacío
            If Not DataMovimientoDetalle.Recordset.EOF Then
                ' Mover al último registro del detalle de movimiento
                DataMovimientoDetalle.Recordset.MoveLast
            
                ' Comprobar los valores de los campos "nuevo_", "antes_" y "despues_"
                If DataMovimientoDetalle.Recordset.Fields("nueva_descripcion").Value = "-" And _
                   DataMovimientoDetalle.Recordset.Fields("antes_descripcion").Value = "-" And _
                   DataMovimientoDetalle.Recordset.Fields("despues_descripcion").Value = "-" Then
                   
                    ' Si todos los campos tienen "-", eliminar el registro
                    DataMovimientoDetalle.Recordset.Delete
                End If
            End If
        
            descripcion_antes = DataMovStock.Recordset.Fields("descripcion").Value
            categoria_antes = DataMovStock.Recordset.Fields("id_categoria").Value
            stock_minimo_antes = DataMovStock.Recordset.Fields("stock_minimo").Value
            unidad_medida_antes = DataMovStock.Recordset.Fields("id_unidad_medida").Value
            cantidad_antes = DataMovStock.Recordset.Fields("cantidad").Value
            precio_unitario_antes = DataMovStock.Recordset.Fields("precio_unitario").Value
        
            ' Obtener el último ID de movimiento
            DataMovimiento.Recordset.MoveLast
            id_ultimo_movimiento = DataMovimiento.Recordset.Fields("id_movimiento").Value
            
            ' Insertar los datos del nuevo movimiento en movimiento_detalle
            DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_detalle_movimiento = " & id_ultimo_movimiento
            DataMovimientoDetalle.Refresh
            DataMovimientoDetalle.Recordset.AddNew
            
            ' Asignar los valores de los TextBox y ComboBox al registro de movimiento Antes
            DataMovimientoDetalle.Recordset.Fields("id_movimiento").Value = id_ultimo_movimiento
            DataMovimientoDetalle.Recordset.Fields("antes_descripcion").Value = descripcion_antes
            DataMovimientoDetalle.Recordset.Fields("antes_categoria").Value = categoria_antes
            DataMovimientoDetalle.Recordset.Fields("antes_stock_minimo").Value = stock_minimo_antes
            DataMovimientoDetalle.Recordset.Fields("antes_unidad_medida").Value = unidad_medida_antes
            DataMovimientoDetalle.Recordset.Fields("antes_cantidad").Value = cantidad_antes
            DataMovimientoDetalle.Recordset.Fields("antes_precio_unitario").Value = precio_unitario_antes
            DataMovimientoDetalle.Recordset.Fields("despues_descripcion").Value = Text1.Text
            DataMovimientoDetalle.Recordset.Fields("despues_categoria").Value = DBCombo1.BoundText
            DataMovimientoDetalle.Recordset.Fields("despues_stock_minimo").Value = Text2.Text
            DataMovimientoDetalle.Recordset.Fields("despues_unidad_medida").Value = DBCombo2.BoundText
            DataMovimientoDetalle.Recordset.Fields("despues_cantidad").Value = Text3.Text
            DataMovimientoDetalle.Recordset.Fields("despues_precio_unitario").Value = Text4.Text
        
            DataMovimientoDetalle.Recordset.Update
            ' -----------------------------------------------------------------------------------------------------------
            
            ' Guardar cambios en la base de datos
            If Not DataStock.Recordset.EOF Then
                ' Establecer el cursor en el registro correspondiente
                DataStock.Recordset.Edit  ' Iniciar la edición del registro
    
                ' Reemplazar los valores de los campos
                DataStock.Recordset.Fields("descripcion").Value = Text1.Text
                DataStock.Recordset.Fields("id_categoria").Value = Val(DBCombo1.BoundText)
                DataStock.Recordset.Fields("stock_minimo").Value = CDbl(Text2.Text)
                DataStock.Recordset.Fields("id_unidad_medida").Value = Val(DBCombo2.BoundText)
                DataStock.Recordset.Fields("cantidad").Value = CDbl(Text3.Text)
                DataStock.Recordset.Fields("precio_unitario").Value = CDbl(Text4.Text)
                
                ' Guardar los cambios en la base de datos
                DataStock.Recordset.Update
                DataStock.Refresh
    
                ' Restablecer el texto del botón y deshabilitar los TextBox
                Command5.Caption = "Modificar"
                Command4.Enabled = True
                Command6.Enabled = True
                Text1.Enabled = False
                Text2.Enabled = False
                Text3.Enabled = False
                Text4.Enabled = False
                DBCombo1.Enabled = False
                DBCombo2.Enabled = False
                
                CommandFirst.Enabled = True
                CommandPrevious.Enabled = True
                CommandNext.Enabled = True
                CommandLast.Enabled = True
                
                ' Recargar los datos para reflejar los cambios
                CargarDatos
                
                ' Actualizar las grilla
                DataStock.Refresh
                Data1.Refresh
                DataInventario.Refresh
                
                ' Cambia los nombres de las columnas para hacerlos más cortos
                DBGrid2.Columns(0).Caption = "ID"
                DBGrid2.Columns(1).Caption = "Descripcion"
                DBGrid2.Columns(2).Caption = "Categoria"
                DBGrid2.Columns(3).Caption = "U. Medida"
                DBGrid2.Columns(4).Caption = "Stock Min."
                DBGrid2.Columns(5).Caption = "Proveedor"
                DBGrid2.Columns(6).Caption = "Precio Unit."
                DBGrid2.Columns(7).Caption = "Cantidad"
                
                DBGrid2.Columns(0).Visible = False
                DBGrid2.Columns(1).Width = 2000
                DBGrid2.Columns(2).Width = 1000
                DBGrid2.Columns(3).Width = 1000
                
                Command1.Caption = "Actualizar Stock"
                Command1.Enabled = False
                Command2.Enabled = True
                
                CheckActualizacion.Value = 1
                Command3.Enabled = False
                
                DBCombo1.Refresh
                DBCombo2.Refresh
                
                MsgBox "Registro actualizado exitosamente", vbInformation, "Exito"
                
                ' Refrescar el DBGrid
                DBGrid2.Refresh
                
                Command4.Caption = "Nuevo"
            End If
        Else
            MsgBox "Selecciona una Categoria o Unidad de Medida.", vbInformation, "Error"
        End If
    Else
        DataStock.Refresh
        Data1.Refresh
        DataStock.Recordset.MoveFirst
        
        Command5.Caption = "Modificar"
        Command4.Enabled = True
        Command6.Enabled = True
        
        Text1.Enabled = False
        Text2.Enabled = False
        Text3.Enabled = False
        Text4.Enabled = False
        DBCombo1.Enabled = False
        DBCombo2.Enabled = False
        
        CommandFirst.Enabled = True
        CommandPrevious.Enabled = True
        CommandNext.Enabled = True
        CommandLast.Enabled = True
        
        ' Cambia los nombres de las columnas para hacerlos más cortos
        DBGrid2.Columns(0).Caption = "ID"
        DBGrid2.Columns(1).Caption = "Descripcion"
        DBGrid2.Columns(2).Caption = "Categoria"
        DBGrid2.Columns(3).Caption = "U. Medida"
        DBGrid2.Columns(4).Caption = "Stock Min."
        DBGrid2.Columns(5).Caption = "Proveedor"
        DBGrid2.Columns(6).Caption = "Precio Unit."
        DBGrid2.Columns(7).Caption = "Cantidad"
        
        DBGrid2.Columns(0).Visible = False
        DBGrid2.Columns(1).Width = 2000
        DBGrid2.Columns(2).Width = 1000
        DBGrid2.Columns(3).Width = 1000
        
        ' Refrescar el DBGrid
        DBGrid2.Refresh
    End If
End If

End Sub
Private Sub Command6_Click()
    Dim respuesta As Integer
    Dim id_ultimo_movimiento As Integer
    Dim id_stock As Integer
    Dim desc As String
    Dim id_cat As Integer
    Dim stock_min As Double
    Dim id_um As Integer
    Dim cantidad As Double
    Dim precio_unitario As Double
    
    On Error GoTo ErrorHandler
    
    ' Validar que haya registro seleccionado
    If DataStock.Recordset.EOF And DataStock.Recordset.BOF Then
        MsgBox "No hay registro seleccionado.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Guardar datos del producto antes de eliminar
    With DataStock.Recordset
        id_stock = !id_stock
        desc = !descripcion
        id_cat = !id_categoria
        stock_min = !stock_minimo
        id_um = !id_unidad_medida
        cantidad = !cantidad
        precio_unitario = !precio_unitario
    End With
    
    ' ================= VERIFICAR RELACIONES =================
    ' Verificar en descripcion_menu
    DataVerificar.RecordSource = "SELECT * FROM descripcion_menu WHERE id_stock = " & id_stock
    DataVerificar.Refresh
    If Not (DataVerificar.Recordset.EOF And DataVerificar.Recordset.BOF) Then
        MsgBox "No se puede eliminar este producto porque está vinculado a uno o más menús.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Verificar en detalle_combo
    DataVerificar.RecordSource = "SELECT * FROM detalle_combo WHERE id_stock = " & id_stock
    DataVerificar.Refresh
    If Not (DataVerificar.Recordset.EOF And DataVerificar.Recordset.BOF) Then
        MsgBox "No se puede eliminar este producto porque forma parte de uno o más combos", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Confirmar eliminación
    respuesta = MsgBox("¿Estás seguro de que deseas eliminar el producto: " & desc & "?", vbYesNo + vbQuestion, "Confirmar Eliminación")
    
    If respuesta = vbYes Then
        ' ================= REGISTRAR MOVIMIENTO =================
        ' Configurar DataMovimiento
        DataMovimiento.RecordSource = "SELECT * FROM movimientos"
        DataMovimiento.Refresh
        
        ' Asegurarse de que no hay operaciones pendientes
        If DataMovimiento.Recordset.EditMode <> dbEditNone Then
            DataMovimiento.Recordset.CancelUpdate
        End If
        
        ' Agregar nuevo movimiento
        DataMovimiento.Recordset.AddNew
        DataMovimiento.Recordset!fecha = Date
        DataMovimiento.Recordset!tipo_movimiento = "Salida"
        DataMovimiento.Recordset!motivo = "Eliminación de producto (" & desc & ")"
        DataMovimiento.Recordset!id_usuario = 1
        DataMovimiento.Recordset.Update
        
        ' Obtener el ID del movimiento recién creado
        DataMovimiento.RecordSource = "SELECT TOP 1 * FROM movimientos ORDER BY id_movimiento DESC"
        DataMovimiento.Refresh
        id_ultimo_movimiento = DataMovimiento.Recordset!id_movimiento
        
        ' ================= REGISTRAR DETALLE =================
        ' Configurar DataMovimientoDetalle
        DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle"
        DataMovimientoDetalle.Refresh
        
        ' Asegurarse de que no hay operaciones pendientes
        If DataMovimientoDetalle.Recordset.EditMode <> dbEditNone Then
            DataMovimientoDetalle.Recordset.CancelUpdate
        End If
        
        ' Agregar nuevo detalle
        DataMovimientoDetalle.Recordset.AddNew
        DataMovimientoDetalle.Recordset!id_movimiento = id_ultimo_movimiento
        
        ' Campos "antes" (valores del producto eliminado)
        DataMovimientoDetalle.Recordset!antes_descripcion = desc
        DataMovimientoDetalle.Recordset!antes_categoria = id_cat
        DataMovimientoDetalle.Recordset!antes_stock_minimo = stock_min
        DataMovimientoDetalle.Recordset!antes_unidad_medida = id_um
        DataMovimientoDetalle.Recordset!antes_cantidad = cantidad
        DataMovimientoDetalle.Recordset!antes_precio_unitario = precio_unitario
        
        ' Campos "nuevos" y "después" como nulos (para eliminación)
        DataMovimientoDetalle.Recordset!nueva_descripcion = Null
        DataMovimientoDetalle.Recordset!nueva_categoria = Null
        DataMovimientoDetalle.Recordset!nuevo_stock_minimo = Null
        DataMovimientoDetalle.Recordset!nueva_unidad_medida = Null
        DataMovimientoDetalle.Recordset!nueva_cantidad = Null
        DataMovimientoDetalle.Recordset!nuevo_precio_unitario = Null
        
        DataMovimientoDetalle.Recordset!despues_descripcion = Null
        DataMovimientoDetalle.Recordset!despues_categoria = Null
        DataMovimientoDetalle.Recordset!despues_stock_minimo = Null
        DataMovimientoDetalle.Recordset!despues_unidad_medida = Null
        DataMovimientoDetalle.Recordset!despues_cantidad = Null
        DataMovimientoDetalle.Recordset!despues_precio_unitario = Null
        
        DataMovimientoDetalle.Recordset.Update
        
        ' ================= ELIMINAR PRODUCTO =================
        DataStock.Recordset.Delete
        DataStock.Refresh
        
        MsgBox "Producto eliminado exitosamente.", vbInformation, "Éxito"
        
        Frame1.Visible = False
        Command1.Caption = "Actualizar Stock"
        GrillaInventario.Visible = True
        Command2.Enabled = False
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error al eliminar producto: " & Err.Description, vbCritical, "Error"
    ' Intentar cancelar cualquier operación pendiente
    If Not DataMovimiento.Recordset Is Nothing Then
        If DataMovimiento.Recordset.EditMode <> dbEditNone Then
            DataMovimiento.Recordset.CancelUpdate
        End If
    End If
    If Not DataMovimientoDetalle.Recordset Is Nothing Then
        If DataMovimientoDetalle.Recordset.EditMode <> dbEditNone Then
            DataMovimientoDetalle.Recordset.CancelUpdate
        End If
    End If
End Sub
Private Sub Command7_Click()
Dim tipoMovimiento As String

' Determinar el tipo de movimiento según los valores de los checks
If CheckEntrada.Value = 1 And CheckActualizacion.Value = 1 Then
    tipoMovimiento = "Entrada/Actualizacion"
ElseIf CheckEntrada.Value = 1 And CheckActualizacion.Value = 0 Then
    tipoMovimiento = "Entrada"
ElseIf CheckEntrada.Value = 0 And CheckActualizacion.Value = 1 Then
    tipoMovimiento = "Actualizacion"
End If

' Moverse al último registro en DataMovimiento (tabla de movimientos)
DataMovimiento.Recordset.MoveLast

' Editar el último registro en lugar de agregar uno nuevo
DataMovimiento.Recordset.Edit
DataMovimiento.Recordset.Fields("fecha").Value = Date          ' Asigna la fecha actual
DataMovimiento.Recordset.Fields("tipo_movimiento").Value = tipoMovimiento  ' Asigna el tipo de movimiento
DataMovimiento.Recordset.Fields("motivo").Value = Text5.Text    ' Asigna el motivo desde el Text5
DataMovimiento.Recordset.Fields("id_usuario").Value = 1  ' Asigna el usuario

' Guardar los cambios en el registro
DataMovimiento.Recordset.Update

Frame2.Top = 9240
Frame2.Visible = False

Frame1.Visible = False
Command1.Enabled = True
Command2.Enabled = False

Text_Proveedor.Text = ""
Text_Telefono.Text = ""
Text_Direccion.Text = ""
Text_Cuit.Text = ""
TextID_Proveedor.Text = ""

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
DBCombo1.Text = "Categoria"
DBCombo2.Text = "Unidad de Medida"

CheckEntrada.Value = 0
CheckActualizacion.Value = 0

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

' Confirmación
MsgBox "Actualizacion de stock realizada exitosamente.", vbInformation, "Exito"
Command3.Enabled = True

End Sub

Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    DataStock.Recordset.MoveFirst
    ' CargarDatos
End If

If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveFirst
End If

End Sub

Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    DataStock.Recordset.MoveLast
    ' CargarDatos
End If

If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveLast
End If

End Sub

Private Sub CommandNext_Click()

' Moverse al siguiente registro
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not DataStock.Recordset.EOF Then
        DataStock.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If DataStock.Recordset.EOF Then
        DataStock.Recordset.MoveFirst
    End If
    'CargarDatos
End If

' CargarDatos

' Moverse al siguiente registro
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not Data1.Recordset.EOF Then
        Data1.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If Data1.Recordset.EOF Then
        Data1.Recordset.MoveFirst
    End If
End If

End Sub

Private Sub CommandPrevious_Click()

' Verifica si el Recordset está vacío antes de retroceder
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not DataStock.Recordset.BOF Then
        DataStock.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If DataStock.Recordset.BOF Then
        DataStock.Recordset.MoveLast
    End If
    ' CargarDatos
End If

If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not Data1.Recordset.BOF Then
        Data1.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If Data1.Recordset.BOF Then
        Data1.Recordset.MoveLast
    End If
End If

End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And DBCombo1.Text <> Empty And DBCombo1.Text <> "Categoria" And DBCombo1.Text <> "" Then
    Text2.SetFocus
End If

End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And DBCombo2.Text <> Empty And DBCombo2.Text <> "Unidad de Medida" And DBCombo2.Text <> "" Then
    Text3.SetFocus
End If

End Sub

Private Sub DBGridProveedor_DblClick()

TextID_Proveedor = DataProveedor.Recordset("id_proveedor").Value
Text_Proveedor = DataProveedor.Recordset("proveedor").Value
Text_Telefono = DataProveedor.Recordset("telefono").Value
Text_Direccion = DataProveedor.Recordset("direccion").Value
Text_Cuit = DataProveedor.Recordset("cuit").Value

' Establece la consulta con el filtro de id_proveedor
DataStock.RecordSource = "SELECT * FROM stock WHERE id_proveedor = " & Val(TextID_Proveedor.Text)
DataStock.Refresh
Data1.RecordSource = "SELECT * FROM c_stock WHERE proveedor = '" & Text_Proveedor.Text & "'"
Data1.Refresh

'Verifica si el Recordset tiene registros
'If DataStock.Recordset.EOF Then
'    MsgBox "No se encontraron registros para este proveedor.", vbExclamation
'    Exit Sub
'End If

DBGridProveedor.Visible = False
DBGridProveedor.Top = 6000

Frame1.Enabled = True

CommandFirst.Enabled = True
CommandPrevious.Enabled = True
CommandNext.Enabled = True
CommandLast.Enabled = True
Command4.Enabled = True
Command4.SetFocus
Command5.Enabled = True
Command6.Enabled = True

' Cambia los nombres de las columnas para hacerlos más cortos
DBGrid2.Columns(0).Caption = "ID"
DBGrid2.Columns(1).Caption = "Descripcion"
DBGrid2.Columns(2).Caption = "Categoria"
DBGrid2.Columns(3).Caption = "U. Medida"
DBGrid2.Columns(4).Caption = "Stock Min."
DBGrid2.Columns(5).Caption = "Proveedor"
DBGrid2.Columns(6).Caption = "Precio Unit."
DBGrid2.Columns(7).Caption = "Cantidad"

DBGrid2.Columns(0).Visible = False
DBGrid2.Columns(1).Width = 2000
DBGrid2.Columns(2).Width = 1000
DBGrid2.Columns(3).Width = 1000

End Sub

Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not DataStock.Recordset.EOF And Not DataStock.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID_Stock.Text = DataStock.Recordset.Fields("id_stock").Value
        Text1.Text = DataStock.Recordset.Fields("descripcion").Value
        DBCombo1.BoundText = DataStock.Recordset.Fields("id_categoria").Value
        Text2.Text = DataStock.Recordset.Fields("stock_minimo").Value
        DBCombo2.BoundText = DataStock.Recordset.Fields("id_unidad_medida").Value
        Text3.Text = DataStock.Recordset.Fields("cantidad").Value
        Text4.Text = DataStock.Recordset.Fields("precio_unitario").Value
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID_Stock.Text = ""
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
    End If
End Sub
Private Sub Form_Activate()
    ' Configuración de los Data controls
    DataInventario.RecordSource = "SELECT * FROM c_stock ORDER BY stock.descripcion ASC"
    DataInventario.Refresh

    DataStock.RecordSource = "SELECT * FROM stock"
    DataStock.Refresh

    DataMovimiento.RecordSource = "SELECT * FROM movimientos"
    DataMovimiento.Refresh

    DataMovimientoDetalle.RecordSource = "SELECT * FROM movimiento_detalle"
    DataMovimientoDetalle.Refresh

    DataCategoria.RecordSource = "SELECT * FROM categorias"
    DataCategoria.Refresh

    DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
    DataUnidadMedida.Refresh

    ' Configuración de la grilla
    GrillaInventario.Columns(0).Caption = "ID"
    GrillaInventario.Columns(1).Caption = "Descripcion"
    GrillaInventario.Columns(2).Caption = "Categoria"
    GrillaInventario.Columns(3).Caption = "Unidad Medida"
    GrillaInventario.Columns(4).Caption = "Stock Minimo"
    GrillaInventario.Columns(5).Caption = "Proveedor"
    GrillaInventario.Columns(6).Caption = "Precio Unitario"
    GrillaInventario.Columns(7).Caption = "Cantidad"

    GrillaInventario.Columns(0).Visible = False
    GrillaInventario.Columns(1).Width = 3000
    GrillaInventario.Columns(2).Width = 2000
    GrillaInventario.Columns(3).Width = 2000
    GrillaInventario.Columns(4).Width = 1500
    GrillaInventario.Columns(5).Width = 2000
    GrillaInventario.Columns(6).Width = 2000
    GrillaInventario.Columns(7).Width = 2000

    ' ========== VALIDACIONES DE STOCK ==========
    Dim alerta_poco As Boolean
    Dim alerta_vacio As Boolean
    
    ' Verificar primero si hay registros en el Recordset
    If Not (DataStock.Recordset.EOF And DataStock.Recordset.BOF) Then
        DataStock.Recordset.MoveFirst
        Do While Not DataStock.Recordset.EOF
            If DataStock.Recordset!cantidad <= DataStock.Recordset!stock_minimo Then
                alerta_poco = True
            End If
            If DataStock.Recordset!cantidad = 0 Then
                alerta_vacio = True
            End If
            DataStock.Recordset.MoveNext
        Loop
    End If

    ' Mostrar alertas solo si corresponden
    If alerta_poco Then
        MsgBox "Atención: Hay productos con poco stock.", vbExclamation, "Stock Bajo"
    End If

    If alerta_vacio Then
        MsgBox "Atención: Hay productos sin stock disponible.", vbExclamation, "Stock Agotado"
    End If
End Sub

Private Sub Form_Load()

On Error GoTo ErrorHandler
    DataInventario.DatabaseName = App.Path & "\database.mdb"
    DataStock.DatabaseName = App.Path & "\database.mdb"
    DataCategoria.DatabaseName = App.Path & "\database.mdb"
    DataUnidadMedida.DatabaseName = App.Path & "\database.mdb"
    Data1.DatabaseName = App.Path & "\database.mdb"
    Data2.DatabaseName = App.Path & "\database.mdb"
    DataMovimiento.DatabaseName = App.Path & "\database.mdb"
    DataMovimientoDetalle.DatabaseName = App.Path & "\database.mdb"
    DataMovStock.DatabaseName = App.Path & "\database.mdb"
    DataProveedor.DatabaseName = App.Path & "\database.mdb"
    DataVerificar.DatabaseName = App.Path & "\database.mdb"
    
    Exit Sub
ErrorHandler:
    MsgBox "No se pudo cargar la base de datos. Verifica la ruta y el archivo.", vbCritical
    End

End Sub

Private Sub Option1_Click()

' Opción 1
DataInventario.RecordSource = "SELECT * FROM c_stock ORDER BY stock.descripcion ASC"
DataInventario.Refresh

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

End Sub

Private Sub Option2_Click()

' Opción 2: Ordenar por Categoría
DataInventario.RecordSource = "SELECT * FROM c_stock ORDER BY categorias.categoria"
DataInventario.Refresh

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

End Sub

Private Sub Option3_Click()

' Opción 3: Ordenar por Proveedor
DataInventario.RecordSource = "SELECT * FROM c_stock ORDER BY proveedor"
DataInventario.Refresh

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

End Sub

Private Sub Option4_Click()

' Opción 4: Ordenar por Stock
DataInventario.RecordSource = "SELECT * FROM c_stock ORDER BY cantidad ASC"
DataInventario.Refresh

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

End Sub

Private Sub Option5_Click()

' Opción 5: Ordenar por productos sin stock
DataInventario.RecordSource = "SELECT * FROM c_stock WHERE cantidad = 0 ORDER BY cantidad ASC"
DataInventario.Refresh

' Cambiar nombres de las columnas
GrillaInventario.Columns(0).Caption = "ID"
GrillaInventario.Columns(1).Caption = "Descripcion"
GrillaInventario.Columns(2).Caption = "Categoria"
GrillaInventario.Columns(3).Caption = "Unidad Medida"
GrillaInventario.Columns(4).Caption = "Stock Minimo"
GrillaInventario.Columns(5).Caption = "Proveedor"
GrillaInventario.Columns(6).Caption = "Precio Unitario"
GrillaInventario.Columns(7).Caption = "Cantidad"

GrillaInventario.Columns(0).Visible = False
GrillaInventario.Columns(1).Width = 3000
GrillaInventario.Columns(2).Width = 2000
GrillaInventario.Columns(3).Width = 2000
GrillaInventario.Columns(4).Width = 1500
GrillaInventario.Columns(5).Width = 2000
GrillaInventario.Columns(6).Width = 2000
GrillaInventario.Columns(7).Width = 2000

End Sub

Private Sub Text_Proveedor_Change()

' Establece la consulta con el filtro de id_proveedor
Data1.RecordSource = "SELECT * FROM c_stock WHERE proveedor = '" & Text_Proveedor.Text & "'"

' Refresca el DataControl para cargar los datos
Data1.Refresh

' Cambia los nombres de las columnas para hacerlos más cortos
DBGrid2.Columns(0).Caption = "ID"
DBGrid2.Columns(1).Caption = "Descripcion"
DBGrid2.Columns(2).Caption = "Categoria"
DBGrid2.Columns(3).Caption = "U. Medida"
DBGrid2.Columns(4).Caption = "Stock Min."
DBGrid2.Columns(5).Caption = "Proveedor"
DBGrid2.Columns(6).Caption = "Precio Unit."
DBGrid2.Columns(7).Caption = "Cantidad"

DBGrid2.Columns(0).Width = 0
DBGrid2.Columns(1).Width = 2000
DBGrid2.Columns(2).Width = 1000
DBGrid2.Columns(3).Width = 1000

' Refrescar el DBGrid
DBGrid2.Refresh

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    DBCombo1.Enabled = True
    DBCombo1.SetFocus
    Text2.Enabled = True
    Text2.Text = ""
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text2.Text <> Empty Then
    DBCombo2.Enabled = True
    DBCombo2.SetFocus
    Text3.Enabled = True
    Text3.Text = ""
End If

End Sub
Private Sub Text3_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text3.Text <> Empty And IsNumeric(Text3.Text) Then
    Text4.Enabled = True
    Text4.SetFocus
End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text4.Text <> Empty And IsNumeric(Text4.Text) Then
    If Command5.Caption = "Guardar" Then
        Command5.SetFocus
    Else
        Command4.Caption = "Registrar"
        Command4.SetFocus
    End If
End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text5.Text <> Empty Then
    Command7.Enabled = True
    Command7.SetFocus
End If

End Sub
Private Sub TextBuscador_Click()

TextBuscador.Text = ""

End Sub

Private Sub TextBuscador_KeyPress(KeyAscii As Integer)

' Verifica si la tecla presionada es Enter (KeyCode = 13)
If KeyAscii = 13 And TextBuscador <> Empty And TextBuscador <> "Buscar stock" Then
    ' Guardar lo que se escribió en el TextBuscador en una variable
    Dim valorBuscado As String
    valorBuscado = TextBuscador.Text

    ' Verificar que DataInventario tenga un Recordset válido
    If DataInventario.Recordset Is Nothing Then
        MsgBox "No se pudo acceder al Recordset de DataInventario."
        Exit Sub
    End If

    ' Usar FindFirst para buscar el primer registro que coincida con la descripcion
    DataInventario.Recordset.FindFirst "stock.descripcion = '" & valorBuscado & "'"

    ' Verificar si se encontró el registro
    If Not DataInventario.Recordset.NoMatch Then
    Else
        ' Si no se encuentra, mostrar un mensaje
        MsgBox "No se encontraron resultados.", vbInformation, "Busqueda"
    End If
End If

End Sub

Private Sub TextBuscador_LostFocus()

TextBuscador.Text = "Buscar stock"

End Sub
