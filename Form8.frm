VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormMovimientos 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Movimientos"
   ClientHeight    =   7665
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13065
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   13065
   Begin VB.Data DataAuxiliar 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   9120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataCategoria2 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   2280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "categorias"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataCategoria 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   840
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "categorias"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H0080C0FF&
      Caption         =   "Lista de Movimientos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6855
      Left            =   120
      TabIndex        =   61
      Top             =   7680
      Visible         =   0   'False
      Width           =   12855
      Begin VB.CommandButton Command5 
         Caption         =   "Cerrar"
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
         Left            =   11160
         TabIndex        =   63
         Top             =   6360
         Width           =   1575
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Bindings        =   "Form8.frx":0000
         Height          =   5895
         Left            =   120
         OleObjectBlob   =   "Form8.frx":0014
         TabIndex        =   62
         Top             =   360
         Width           =   12615
      End
   End
   Begin MSDBGrid.DBGrid DBGrid2 
      Bindings        =   "Form8.frx":09D7
      Height          =   4335
      Left            =   13080
      OleObjectBlob   =   "Form8.frx":09EB
      TabIndex        =   67
      Top             =   120
      Visible         =   0   'False
      Width           =   5295
   End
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
      Height          =   375
      Left            =   9840
      TabIndex        =   65
      Top             =   7200
      Width           =   3135
   End
   Begin VB.TextBox TextID_MovimientoDetalle2 
      DataField       =   "id_movimiento"
      DataSource      =   "Data2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   840
      Locked          =   -1  'True
      TabIndex        =   60
      Top             =   7080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox TextID_MovimientoDetalle 
      DataField       =   "id_detalle_movimiento"
      DataSource      =   "Data2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   59
      Top             =   7080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   1560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "movimiento_detalle"
      Top             =   7200
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command1 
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
      Left            =   5400
      TabIndex        =   58
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton Command2 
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
      Left            =   6000
      TabIndex        =   57
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton Command3 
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
      Left            =   6600
      TabIndex        =   56
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton Command4 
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
      Left            =   7200
      TabIndex        =   55
      Top             =   7200
      Width           =   495
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H0080C0FF&
      Caption         =   "Stock Modificado"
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
      Height          =   2655
      Left            =   6600
      TabIndex        =   42
      Top             =   4440
      Width           =   6375
      Begin VB.TextBox Text17 
         DataField       =   "despues_descripcion"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   48
         Top             =   600
         Width           =   3015
      End
      Begin VB.TextBox Text18 
         DataField       =   "despues_categoria"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   47
         Top             =   600
         Width           =   3015
      End
      Begin VB.TextBox Text19 
         DataField       =   "despues_stock_minimo"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   46
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox Text20 
         DataField       =   "despues_unidad_medida"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   45
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox Text21 
         DataField       =   "despues_precio_unitario"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   44
         Top             =   2040
         Width           =   3015
      End
      Begin VB.TextBox Text22 
         DataField       =   "despues_cantidad"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   43
         Top             =   2040
         Width           =   3015
      End
      Begin VB.Label Labe18 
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
         TabIndex        =   54
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label19 
         BackColor       =   &H0080C0FF&
         Caption         =   "Categoria:"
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
         Left            =   3240
         TabIndex        =   53
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label20 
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
         TabIndex        =   52
         Top             =   1080
         Width           =   2895
      End
      Begin VB.Label Label21 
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
         Left            =   3240
         TabIndex        =   51
         Top             =   1080
         Width           =   2895
      End
      Begin VB.Label Label22 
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
         TabIndex        =   50
         Top             =   1800
         Width           =   2895
      End
      Begin VB.Label Label23 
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
         Left            =   3240
         TabIndex        =   49
         Top             =   1800
         Width           =   2895
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Stock Original"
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
      Height          =   2655
      Left            =   120
      TabIndex        =   29
      Top             =   4440
      Width           =   6375
      Begin VB.TextBox Text16 
         DataField       =   "antes_cantidad"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   41
         Top             =   2040
         Width           =   3015
      End
      Begin VB.TextBox Text15 
         DataField       =   "antes_precio_unitario"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   40
         Top             =   2040
         Width           =   3015
      End
      Begin VB.TextBox Text14 
         DataField       =   "antes_unidad_medida"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox Text13 
         DataField       =   "antes_stock_minimo"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox TextID_Categoria 
         DataField       =   "antes_categoria"
         DataSource      =   "Data2"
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
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   600
         Width           =   3015
      End
      Begin VB.TextBox Text11 
         DataField       =   "antes_descripcion"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   31
         Top             =   600
         Width           =   3015
      End
      Begin VB.Label Label17 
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
         Left            =   3240
         TabIndex        =   39
         Top             =   1800
         Width           =   2895
      End
      Begin VB.Label Label16 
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
         TabIndex        =   38
         Top             =   1800
         Width           =   2895
      End
      Begin VB.Label Label15 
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
         Left            =   3240
         TabIndex        =   36
         Top             =   1080
         Width           =   2895
      End
      Begin VB.Label Label14 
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
         TabIndex        =   35
         Top             =   1080
         Width           =   2895
      End
      Begin VB.Label Label13 
         BackColor       =   &H0080C0FF&
         Caption         =   "Categoria:"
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
         Left            =   3240
         TabIndex        =   33
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label12 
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
         TabIndex        =   30
         Top             =   360
         Width           =   2895
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Stock Agregado"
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
      Height          =   1935
      Left            =   120
      TabIndex        =   16
      Top             =   2400
      Width           =   12855
      Begin VB.TextBox Text10 
         DataField       =   "nueva_cantidad"
         DataSource      =   "Data2"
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
         Left            =   8520
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   1320
         Width           =   4150
      End
      Begin VB.TextBox Text9 
         DataField       =   "nuevo_precio_unitario"
         DataSource      =   "Data2"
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
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1320
         Width           =   4150
      End
      Begin VB.TextBox Text8 
         DataField       =   "nueva_unidad_medida"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   1320
         Width           =   4150
      End
      Begin VB.TextBox Text7 
         DataField       =   "nuevo_stock_minimo"
         DataSource      =   "Data2"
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
         Left            =   8520
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   600
         Width           =   4150
      End
      Begin VB.TextBox Text6 
         DataField       =   "nueva_categoria"
         DataSource      =   "Data2"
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
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   600
         Width           =   4150
      End
      Begin VB.TextBox Text5 
         DataField       =   "nueva_descripcion"
         DataSource      =   "Data2"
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
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   600
         Width           =   4150
      End
      Begin VB.Label Label11 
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
         Left            =   8520
         TabIndex        =   28
         Top             =   1080
         Width           =   4095
      End
      Begin VB.Label Label10 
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
         Left            =   4320
         TabIndex        =   27
         Top             =   1080
         Width           =   4095
      End
      Begin VB.Label Label9 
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
         TabIndex        =   26
         Top             =   1080
         Width           =   4095
      End
      Begin VB.Label Label8 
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
         Left            =   8520
         TabIndex        =   25
         Top             =   360
         Width           =   4215
      End
      Begin VB.Label Label7 
         BackColor       =   &H0080C0FF&
         Caption         =   "Categoria:"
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
         Left            =   4320
         TabIndex        =   24
         Top             =   360
         Width           =   4095
      End
      Begin VB.Label Label6 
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
         TabIndex        =   17
         Top             =   360
         Width           =   4095
      End
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   11760
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "movimientos"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox TextID_Movimiento 
      DataField       =   "id_movimiento"
      DataSource      =   "Data1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Movimientos de Stock"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   12855
      Begin VB.TextBox Text2 
         DataField       =   "tipo_movimiento"
         DataSource      =   "Data1"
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
         Left            =   4440
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   600
         Width           =   3960
      End
      Begin VB.CommandButton Command8 
         Caption         =   "Eliminar"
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
         Left            =   11040
         TabIndex        =   66
         Top             =   1080
         Width           =   1575
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Ver"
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
         Left            =   9360
         TabIndex        =   64
         Top             =   1080
         Width           =   1575
      End
      Begin VB.CommandButton CommandBuscar 
         Caption         =   "..."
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
         Left            =   8640
         TabIndex        =   15
         Top             =   1080
         Width           =   615
      End
      Begin VB.CommandButton CommandLast 
         Caption         =   ">>"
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
         Left            =   7080
         TabIndex        =   14
         Top             =   1080
         Width           =   495
      End
      Begin VB.CommandButton CommandNext 
         Caption         =   ">"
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
         Left            =   6480
         TabIndex        =   13
         Top             =   1080
         Width           =   495
      End
      Begin VB.CommandButton CommandPrevious 
         Caption         =   "<"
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
         Left            =   5880
         TabIndex        =   12
         Top             =   1080
         Width           =   495
      End
      Begin VB.CommandButton CommandFirst 
         Caption         =   "<<"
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
         TabIndex        =   11
         Top             =   1080
         Width           =   495
      End
      Begin VB.TextBox Text3 
         DataField       =   "motivo"
         DataSource      =   "Data1"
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
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   600
         Width           =   3960
      End
      Begin VB.TextBox Text1 
         DataField       =   "fecha"
         DataSource      =   "Data1"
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
         Left            =   240
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   600
         Width           =   3960
      End
      Begin VB.TextBox Text4 
         DataField       =   "id_usuario"
         DataSource      =   "Data1"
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
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   1080
         Visible         =   0   'False
         Width           =   3120
      End
      Begin VB.Label Label5 
         BackColor       =   &H0080C0FF&
         Caption         =   "Usuario:"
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
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         BackColor       =   &H0080C0FF&
         Caption         =   "Motivo:"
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
         TabIndex        =   6
         Top             =   360
         Width           =   3015
      End
      Begin VB.Label Label3 
         BackColor       =   &H0080C0FF&
         Caption         =   "Tipo de Movimiento:"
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
         Left            =   4440
         TabIndex        =   4
         Top             =   360
         Width           =   3015
      End
      Begin VB.Label Label2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Fecha:"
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
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   3015
      End
   End
   Begin VB.Data DataUnidadMedida 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   7920
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "unidades_medida"
      Top             =   7200
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Movimientos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12855
   End
End
Attribute VB_Name = "FormMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command5_Click()

Frame5.Visible = False
Frame5.Top = 7680

End Sub

Private Sub Command6_Click()

Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & CInt(TextID_Movimiento.Text)
Data2.Refresh

Frame1.Enabled = False
Frame2.Enabled = True
Frame3.Enabled = True
Frame4.Enabled = True

Command1.Enabled = True
Command2.Enabled = True
Command3.Enabled = True
Command4.Enabled = True
Command7.Enabled = True

End Sub

Private Sub Command7_Click()

Frame1.Enabled = True
Frame2.Enabled = False
Frame3.Enabled = False
Frame4.Enabled = False

Command1.Enabled = False
Command2.Enabled = False
Command3.Enabled = False
Command4.Enabled = False
Command7.Enabled = False

End Sub

Private Sub Command8_Click()

' Preguntar al usuario si realmente desea eliminar este movimiento
respuesta = MsgBox("¿Estás seguro de que deseas eliminar este movimiento?", vbYesNo + vbQuestion, "Confirmar Eliminación")

If respuesta = vbYes Then
    ' Si el usuario eligió "Sí", obtener el ID del movimiento desde TextID_Movimiento
    Dim idMovimiento As Integer
    idMovimiento = CInt(TextID_Movimiento.Text) ' Asegúrate de que TextID_Movimiento tenga el valor correcto

    ' Aplicar un filtro a Data2 para seleccionar solo los registros que coincidan con el ID de movimiento
    Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & idMovimiento
    Data2.Refresh ' Actualizar Data2 con la nueva consulta

    ' Verificar si hay registros filtrados en Data2 y eliminarlos
    If Not Data2.Recordset.EOF Then
        Data2.Recordset.MoveFirst ' Mover al primer registro del filtro

        ' Eliminar todos los registros que coinciden con el filtro
        Do While Not Data2.Recordset.EOF
            Data2.Recordset.Delete
            Data2.Recordset.MoveNext
        Loop
    End If

    ' Restablecer el RecordSource de Data2 para mostrar todos los registros
    Data2.RecordSource = "SELECT * FROM movimiento_detalle"
    Data2.Refresh

    ' Mover a Data1 y eliminar el registro correspondiente en la tabla movimientos
    If Not Data1.Recordset.EOF Then
        ' Mover al primer registro si es necesario
        Data1.Recordset.MoveFirst
        Do While Not Data1.Recordset.EOF
            If Data1.Recordset!id_movimiento = idMovimiento Then
                Data1.Recordset.Delete
                Exit Do
            End If
            Data1.Recordset.MoveNext
        Loop
    End If
End If

If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) And Not (Data2.Recordset.BOF And Data2.Recordset.EOF) Then
    Data1.Recordset.MoveLast
    Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & CInt(TextID_Movimiento.Text)
    Data2.Refresh
Else
End If

End Sub
Private Sub CommandBuscar_Click()

Frame5.Visible = True
Frame5.Top = 720

End Sub

Private Sub Form_Activate()

DataCategoria2.RecordSource = "SELECT * FROM categorias"
DataCategoria.Refresh

DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
DataUnidadMedida.Refresh

' Cambia los nombres de las columnas para hacerlos más cortos
DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Fecha"
DBGrid1.Columns(2).Caption = "Tipo de Movimiento"
DBGrid1.Columns(3).Caption = "Motivo"
DBGrid1.Columns(4).Caption = "Usuario"

DBGrid1.Columns(0).Visible = False
DBGrid1.Columns(1).Width = 1500
DBGrid1.Columns(2).Width = 2000
DBGrid1.Columns(3).Width = 7000
DBGrid1.Columns(4).Visible = False


Dim idMovimiento As Integer

' Cargar todos los movimientos con "-" en tipo_movimiento y motivo
DataAuxiliar.RecordSource = "SELECT * FROM movimientos WHERE tipo_movimiento = '-' AND motivo = '-'"
DataAuxiliar.Refresh

If DataAuxiliar.Recordset.EOF Then
    ' MsgBox "No hay movimientos vacíos para eliminar.", vbInformation
End If

' Recorremos los movimientos encontrados
Do Until DataAuxiliar.Recordset.EOF
    idMovimiento = DataAuxiliar.Recordset!id_movimiento

    ' Borrar los detalles asociados a ese movimiento
    DataAuxiliar.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & idMovimiento
    DataAuxiliar.Refresh

    Do Until DataAuxiliar.Recordset.EOF
        DataAuxiliar.Recordset.Delete
        DataAuxiliar.Recordset.MoveNext
    Loop

    ' Volver al movimiento para eliminarlo
    DataAuxiliar.RecordSource = "SELECT * FROM movimientos WHERE id_movimiento = " & idMovimiento
    DataAuxiliar.Refresh

    If Not DataAuxiliar.Recordset.EOF Then
        DataAuxiliar.Recordset.Delete
    End If

    ' Volver a la lista de movimientos con "-" para seguir
    DataAuxiliar.RecordSource = "SELECT * FROM movimientos WHERE tipo_movimiento = '-' AND motivo = '-'"
    DataAuxiliar.Refresh
Loop

' MsgBox "Movimientos vacíos eliminados correctamente.", vbInformation
End Sub

Private Sub Form_Load()

Data1.DatabaseName = App.Path & "\database.mdb"
Data2.DatabaseName = App.Path & "\database.mdb"
DataCategoria.DatabaseName = App.Path & "\database.mdb"
DataCategoria2.DatabaseName = App.Path & "\database.mdb"
DataUnidadMedida.DatabaseName = App.Path & "\database.mdb"
DataAuxiliar.DatabaseName = App.Path & "\database.mdb"
'DataCategoria3.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveFirst
    Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & CInt(TextID_Movimiento.Text)
    Data2.Refresh
End If

End Sub

Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveLast
    Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & CInt(TextID_Movimiento.Text)
    Data2.Refresh
End If

End Sub

Private Sub CommandNext_Click()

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
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not Data1.Recordset.BOF Then
        Data1.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If Data1.Recordset.BOF Then
        Data1.Recordset.MoveLast
    End If
    Data2.RecordSource = "SELECT * FROM movimiento_detalle WHERE id_movimiento = " & CInt(TextID_Movimiento.Text)
    Data2.Refresh
End If

End Sub

Private Sub Command1_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data2.Recordset.BOF And Data2.Recordset.EOF) Then
    Data2.Recordset.MoveFirst
End If

End Sub

Private Sub Command2_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data2.Recordset.BOF And Data2.Recordset.EOF) Then
    Data2.Recordset.MoveLast
End If

End Sub

Private Sub Command3_Click()

' Moverse al siguiente registro
If Not (Data2.Recordset.BOF And Data2.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not Data2.Recordset.EOF Then
        Data2.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If Data2.Recordset.EOF Then
        Data2.Recordset.MoveFirst
    End If
End If

End Sub

Private Sub Command4_Click()

' Verifica si el Recordset está vacío antes de retroceder
If Not (Data2.Recordset.BOF And Data2.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not Data2.Recordset.BOF Then
        Data2.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If Data2.Recordset.BOF Then
        Data2.Recordset.MoveLast
    End If
End If

End Sub

Private Sub Text12_Change()

End Sub

Private Sub Text5_Change()

If Text5.Text = "-" Then
    Text5.Text = ""
End If

End Sub

Private Sub Text6_Change()
' Variable temporal para almacenar el valor actual del TextBox
Dim valorActual As String
valorActual = Text6.Text

' Si el valor actual es vacío o es "-", no hacer nada
If valorActual = "" Or valorActual = "-" Then
    Exit Sub
End If

' Verifica que DataCategoria tiene un Recordset válido y abierto
If DataCategoria.Recordset Is Nothing Then
    Exit Sub
End If

' Asegúrate de que el Recordset no esté vacío
If DataCategoria.Recordset.BOF And DataCategoria.Recordset.EOF Then
    Exit Sub
End If

' Mueve el puntero al inicio del Recordset
DataCategoria.Recordset.MoveFirst

' Recorre el Recordset hasta encontrar un id_categoria que coincida con el valor del TextBox
Do Until DataCategoria.Recordset.EOF
    If DataCategoria.Recordset("id_categoria") = valorActual Then
        ' Si coincide, actualiza el TextBox con la descripcion y sale del bucle
        Text6.Text = DataCategoria.Recordset("descripcion")
        Exit Do
    End If
    DataCategoria.Recordset.MoveNext
Loop

End Sub

Private Sub TextID_Categoria_Change()
    ' Variable temporal para almacenar el valor actual del TextBox
    Dim valorActual As String
    valorActual = TextID_Categoria.Text

    ' Si el valor actual es vacío o es "-", no hacer nada
    If valorActual = "" Or valorActual = "-" Then
        Exit Sub
    End If

    ' Define la consulta SQL para buscar la descripción correspondiente al id_categoria
    DataCategoria2.RecordSource = "SELECT categoria FROM categorias WHERE id_categoria = " & CInt(valorActual)

    ' Refresca el Recordset para cargar los nuevos resultados
    DataCategoria2.Refresh

    ' Verifica si el Recordset es Nothing o no tiene registros
    If DataCategoria2.Recordset Is Nothing Then
        MsgBox "Error: Recordset no está inicializado. Verifique la conexión a la base de datos."
        Exit Sub
    End If

    ' Asegúrate de que el Recordset no esté vacío antes de intentar asignar la descripción
    If Not (DataCategoria2.Recordset.BOF And DataCategoria2.Recordset.EOF) Then
        ' Asigna el campo "descripcion" del registro encontrado a Text12
        'Text12.Text = DataCategoria2.Recordset("categoria")
    Else
        ' Si no se encuentra un registro, deja el campo Text12 vacío
        'Text12.Text = ""
    End If
End Sub


