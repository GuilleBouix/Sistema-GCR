VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form FormInventario 
   BackColor       =   &H000080FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Inventario"
   ClientHeight    =   8175
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   18270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   18270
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
      Left            =   15000
      TabIndex        =   39
      Top             =   315
      Width           =   1215
   End
   Begin VB.TextBox TextBuscar 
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
      Top             =   240
      Width           =   7815
   End
   Begin VB.Data DataCategoria 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   16560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "categorias"
      Top             =   1200
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataUnidadMedida 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   16560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "unidades_medida"
      Top             =   480
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Guardar Cambios"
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
      Left            =   14040
      TabIndex        =   8
      Top             =   7560
      Width           =   2175
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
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
      Top             =   840
      Visible         =   0   'False
      Width           =   16095
      Begin MSDBGrid.DBGrid DBGridProveedor 
         Bindings        =   "FormUntitled.frx":0000
         Height          =   5655
         Left            =   120
         OleObjectBlob   =   "FormUntitled.frx":001C
         TabIndex        =   31
         Top             =   6000
         Visible         =   0   'False
         Width           =   15855
      End
      Begin VB.CommandButton Command6 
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
         Height          =   615
         Left            =   3480
         TabIndex        =   37
         Top             =   5400
         Width           =   1575
      End
      Begin VB.Data DataStock 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   14760
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "stock"
         Top             =   5520
         Visible         =   0   'False
         Width           =   1140
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Bindings        =   "FormUntitled.frx":09E7
         Height          =   5175
         Left            =   5160
         OleObjectBlob   =   "FormUntitled.frx":09FF
         TabIndex        =   36
         Top             =   840
         Width           =   10815
      End
      Begin VB.TextBox TextID_Stock 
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
         Width           =   375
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
         Width           =   375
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
         Width           =   375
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
         Width           =   375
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
         Left            =   1800
         TabIndex        =   26
         Top             =   5400
         Width           =   1575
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
         Width           =   1575
      End
      Begin VB.TextBox Text4 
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
         Width           =   4935
      End
      Begin VB.TextBox Text3 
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
         Width           =   4935
      End
      Begin MSDBCtls.DBCombo DBCombo2 
         Bindings        =   "FormUntitled.frx":13D2
         DataSource      =   "DataUnidadMedida"
         Height          =   360
         Left            =   120
         TabIndex        =   20
         Top             =   3000
         Width           =   4935
         _ExtentX        =   8705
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
         Width           =   4935
      End
      Begin MSDBCtls.DBCombo DBCombo1 
         Bindings        =   "FormUntitled.frx":13F1
         DataSource      =   "DataCategoria"
         Height          =   360
         Left            =   120
         TabIndex        =   16
         Top             =   1560
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   635
         _Version        =   393216
         Enabled         =   0   'False
         ListField       =   "descripcion"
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
         Width           =   4935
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
         Left            =   11760
         TabIndex        =   13
         Top             =   360
         Visible         =   0   'False
         Width           =   375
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
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   360
         Width           =   2415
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
         Left            =   6720
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   360
         Width           =   2415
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
         Left            =   4200
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   360
         Width           =   2415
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
         Width           =   2415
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
      Begin VB.Label Label8 
         BackColor       =   &H00C0FFFF&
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
         BackColor       =   &H00C0FFFF&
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
         BackColor       =   &H00C0FFFF&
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
         BackColor       =   &H00C0FFFF&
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
         BackColor       =   &H00C0FFFF&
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
         BackColor       =   &H00C0FFFF&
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
      Left            =   13680
      TabIndex        =   4
      Top             =   315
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
      Left            =   12360
      TabIndex        =   3
      Top             =   315
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Todo"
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
      Left            =   11400
      TabIndex        =   1
      Top             =   315
      Value           =   -1  'True
      Width           =   855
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
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2175
   End
   Begin MSDBGrid.DBGrid GrillaInventario 
      Bindings        =   "FormUntitled.frx":140D
      Height          =   6135
      Left            =   120
      OleObjectBlob   =   "FormUntitled.frx":142A
      TabIndex        =   34
      Top             =   840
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
      Left            =   17760
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "c_stock"
      Top             =   120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataProveedor 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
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
      Left            =   16560
      TabIndex        =   33
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label LabelUM 
      Caption         =   "Unid. Medida"
      Height          =   255
      Left            =   16560
      TabIndex        =   32
      Top             =   240
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Filtrar por:"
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
      Left            =   10320
      TabIndex        =   2
      Top             =   315
      Width           =   975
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
    GrillaInventario.Visible = False
    Frame1.Visible = True
    Frame1.Enabled = True
    Command1.Caption = "Cancelar"
    
    DataStock.Recordset.MoveFirst
ElseIf Command1.Caption = "Cancelar" Then
    GrillaInventario.Visible = True
    Frame1.Visible = False
    Frame1.Enabled = False
    Command1.Caption = "Actualizar Stock"
End If

End Sub

Private Sub Command3_Click()

DBGridProveedor.Visible = True
DBGridProveedor.Top = 360

End Sub

Private Sub Command4_Click()

If Command4.Caption = "Nuevo" Then
    Command4.Caption = "Cancelar"
    Command5.Enabled = False
    
    Text1.Enabled = True
    Text1.Text = ""
    Text1.SetFocus
    
    CommandFirst.Enabled = False
    CommandPrevious.Enabled = False
    CommandNext.Enabled = False
    CommandLast.Enabled = False
ElseIf Command4.Caption = "Cancelar" Then
    DataStock.Recordset.MoveFirst
    
    Text1.Enabled = False
    DBCombo1.Enabled = False
    DBCombo1.Text = "Categoria"
    Text2.Enabled = False
    DBCombo2.Enabled = False
    DBCombo2.Text = "Unidad de Medida"
    Text3.Enabled = False
    Text4.Enabled = False
    
    Command4.Caption = "Nuevo"
    Command5.Enabled = True

    CommandFirst.Enabled = True
    CommandPrevious.Enabled = True
    CommandNext.Enabled = True
    CommandLast.Enabled = True
ElseIf Command4.Caption = "Registrar" Then
    ' Captura de datos de los TextBox
    descripcion = Text1.Text
    Categoria = Val(DBCombo1.BoundText)
    stock_minimo = Val(Text2.Text)
    unidad_medida = Val(DBCombo2.BoundText)
    cantidad = Val(Text3.Text)
    precio_unitario = Val(Text4.Text)
    id_proveedor = Val(TextID_Proveedor.Text)
    
    ' Verificar que los cinco campos no estén vacíos
    If Trim(descripcion) = "" Or Trim(Categoria) = "" Or Trim(stock_minimo) = "" Or Trim(unidad_medida) = "" Or Trim(cantidad) = "" Or Trim(precio_unitario) = "" Then
        MsgBox "Completa todos los campos.", vbExclamation
        Exit Sub
    End If
    
    ' Agregar el nuevo ingrediente a la tabla
    DataStock.Recordset.AddNew ' Comienza un nuevo registro
    DataStock.Recordset.Fields("descripcion").Value = descripcion ' Asigna la descripcion
    DataStock.Recordset.Fields("id_categoria").Value = Categoria ' Asigna la categoria
    DataStock.Recordset.Fields("stock_minimo").Value = stock_minimo ' Asigna el stock minimo
    DataStock.Recordset.Fields("id_unidad_medida").Value = unidad_medida ' Asigna la unidad de medida
    DataStock.Recordset.Fields("cantidad").Value = cantidad ' Asigna la cantidad
    DataStock.Recordset.Fields("precio_unitario").Value = precio_unitario ' Asigna precio unitario
    DataStock.Recordset.Fields("id_proveedor").Value = id_proveedor ' Asigna proveedor
    DataStock.Recordset.Update ' Guarda el nuevo registro
    
    ' Actualizar la grilla
    DataStock.Refresh ' Refresca el Data1 para mostrar el nuevo registro en DBGrid1
    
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
    
    Command4.Caption = "Nuevo"
    Command5.Enabled = True
    CommandFirst.Enabled = True
    CommandPrevious.Enabled = True
    CommandNext.Enabled = True
    CommandLast.Enabled = True
    
    MsgBox "Stock registrado exitosamente.", vbInformation, "Exito"
End If

End Sub

Private Sub Command6_Click()
Dim respuesta As Integer

' Preguntar al usuario si realmente desea eliminar el registro
respuesta = MsgBox("¿Estás seguro de que deseas eliminar este registro?", vbYesNo + vbQuestion, "Confirmar Eliminación")

If respuesta = vbYes Then
    ' Si el usuario eligió "Sí", proceder a eliminar el registro
    If Not DataStock.Recordset.EOF Then
        DataStock.Recordset.Delete ' Eliminar el registro actual
        DataStock.Recordset.MoveLast
    End If
End If

End Sub

Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    DataStock.Recordset.MoveFirst
    CargarDatos
End If

End Sub

Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataStock.Recordset.BOF And DataStock.Recordset.EOF) Then
    DataStock.Recordset.MoveLast
    CargarDatos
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
    CargarDatos
End If

CargarDatos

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
    CargarDatos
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

' Establece la consulta con el filtro de id_proveedor
DataStock.RecordSource = "SELECT * FROM stock WHERE id_proveedor = " & Val(TextID_Proveedor.Text)

' Refresca el DataControl para cargar los datos
DataStock.Refresh

TextID_Proveedor = DataProveedor.Recordset("id_proveedor").Value
Text_Proveedor = DataProveedor.Recordset("proveedor").Value
Text_Telefono = DataProveedor.Recordset("telefono").Value
Text_Direccion = DataProveedor.Recordset("direccion").Value
Text_Cuit = DataProveedor.Recordset("cuit").Value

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

Private Sub Form_Load()

DataInventario.DatabaseName = App.Path & "\database.mdb"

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
    Command4.Caption = "Registrar"
    Command4.SetFocus
End If

End Sub

Private Sub TextBuscar_Click()

TextBuscar.Text = ""

End Sub

Private Sub TextBuscar_LostFocus()

TextBuscar.Text = "Buscar stock"

End Sub
