VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form FormReportes 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Reportes"
   ClientHeight    =   7335
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7335
   ScaleWidth      =   12855
   Begin VB.Frame FrameFiltrar2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Filtrar por Categoria"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   12840
      TabIndex        =   23
      Top             =   2640
      Visible         =   0   'False
      Width           =   4695
      Begin VB.CommandButton Command8 
         Caption         =   "Aceptar"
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
         Left            =   3480
         TabIndex        =   26
         Top             =   840
         Width           =   1095
      End
      Begin VB.CommandButton Command7 
         Caption         =   "Cancelar"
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
         TabIndex        =   25
         Top             =   840
         Width           =   1095
      End
      Begin VB.Data DataFiltro2 
         Caption         =   "DataFiltro2"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   420
         Left            =   120
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   840
         Visible         =   0   'False
         Width           =   1140
      End
      Begin MSDBCtls.DBCombo DBCombo2 
         Bindings        =   "Form12.frx":0000
         DataSource      =   "DataFiltro2"
         Height          =   360
         Left            =   120
         TabIndex        =   24
         Top             =   360
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   635
         _Version        =   393216
         ListField       =   "categoria"
         Text            =   "Seleccionar Categoria"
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
   End
   Begin VB.Frame FrameFiltrar 
      BackColor       =   &H0080C0FF&
      Caption         =   "Filtrar por Proveedor"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   12840
      TabIndex        =   19
      Top             =   2640
      Visible         =   0   'False
      Width           =   4695
      Begin VB.CommandButton Command6 
         Caption         =   "Aceptar"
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
         Left            =   3480
         TabIndex        =   22
         Top             =   840
         Width           =   1095
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Cancelar"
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
         TabIndex        =   21
         Top             =   840
         Width           =   1095
      End
      Begin VB.Data DataFiltro 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   120
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   840
         Visible         =   0   'False
         Width           =   1140
      End
      Begin MSDBCtls.DBCombo DBCombo1 
         Bindings        =   "Form12.frx":001A
         DataSource      =   "DataFiltro"
         Height          =   360
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   635
         _Version        =   393216
         ListField       =   "proveedor"
         BoundColumn     =   ""
         Text            =   "Seleccionar Proveedor"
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
   End
   Begin VB.OptionButton OptionStock 
      BackColor       =   &H0080C0FF&
      Caption         =   "Reporte de Stock"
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
      Left            =   3960
      TabIndex        =   3
      Top             =   240
      Width           =   1935
   End
   Begin VB.OptionButton OptionVentas 
      BackColor       =   &H0080C0FF&
      Caption         =   "Reporte de Ventas"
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
      Left            =   1920
      TabIndex        =   2
      Top             =   240
      Value           =   -1  'True
      Width           =   1935
   End
   Begin VB.Frame FrameVentas 
      BackColor       =   &H0080C0FF&
      Caption         =   "Reporte de Ventas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6495
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   12615
      Begin VB.TextBox Text2 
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
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   5880
         Width           =   7815
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Filtrar por Fecha"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   3375
         Begin VB.CommandButton Command1 
            Caption         =   "Filtrar"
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
            Left            =   1920
            TabIndex        =   17
            Top             =   360
            Width           =   1335
         End
         Begin VB.TextBox TextFecha 
            Alignment       =   2  'Center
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
            TabIndex        =   16
            Top             =   360
            Width           =   1695
         End
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Generar Reporte"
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
         Left            =   9720
         TabIndex        =   5
         Top             =   5880
         Width           =   2775
      End
      Begin VB.Data DataVentas 
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   120
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   5880
         Visible         =   0   'False
         Width           =   1500
      End
      Begin MSDBGrid.DBGrid GrillaVentas 
         Bindings        =   "Form12.frx":0033
         Height          =   4455
         Left            =   120
         OleObjectBlob   =   "Form12.frx":004C
         TabIndex        =   4
         Top             =   1320
         Width           =   12375
      End
   End
   Begin VB.Frame FrameStock 
      BackColor       =   &H0080C0FF&
      Caption         =   "Reporte de Stock"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6495
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Visible         =   0   'False
      Width           =   12615
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   13
         Top             =   5880
         Visible         =   0   'False
         Width           =   9495
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H0080C0FF&
         Caption         =   "Filtrar por"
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
         TabIndex        =   8
         Top             =   360
         Width           =   12375
         Begin VB.CommandButton Command3 
            Caption         =   "Filtrar"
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
            Left            =   10920
            TabIndex        =   18
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton Option4 
            BackColor       =   &H0080C0FF&
            Caption         =   "Stock Bajo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   430
            Left            =   3600
            TabIndex        =   12
            Top             =   220
            Width           =   1335
         End
         Begin VB.OptionButton Option3 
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
            Height          =   430
            Left            =   2280
            TabIndex        =   11
            Top             =   220
            Width           =   1215
         End
         Begin VB.OptionButton Option2 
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
            Height          =   430
            Left            =   960
            TabIndex        =   10
            Top             =   220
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
            Height          =   430
            Left            =   120
            TabIndex        =   9
            Top             =   220
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.Data DataStock 
         Connect         =   "Access"
         DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   240
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "c_stock"
         Top             =   5400
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Generar Reporte"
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
         Left            =   9720
         TabIndex        =   7
         Top             =   5880
         Width           =   2775
      End
      Begin MSDBGrid.DBGrid GrillaStock 
         Bindings        =   "Form12.frx":0A14
         Height          =   4575
         Left            =   120
         OleObjectBlob   =   "Form12.frx":0A2C
         TabIndex        =   14
         Top             =   1200
         Width           =   12375
      End
   End
   Begin VB.Label LabelTitulo 
      BackColor       =   &H0080C0FF&
      Caption         =   "Reportes"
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
      TabIndex        =   1
      Top             =   120
      Width           =   1575
   End
End
Attribute VB_Name = "FormReportes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Función para formatear grilla
Private Function FormatearGrilla()
    ' Grilla Ventas
    GrillaVentas.Columns(0).Caption = "ID"
    GrillaVentas.Columns(1).Caption = "Fecha"
    GrillaVentas.Columns(2).Caption = "Hora"
    GrillaVentas.Columns(3).Caption = "Total"
    
    GrillaVentas.Columns(0).Width = 500
    GrillaVentas.Columns(1).Width = 2500
    GrillaVentas.Columns(2).Width = 2500
    GrillaVentas.Columns(3).Width = 2500
    
    ' Grilla Stock
    GrillaStock.Columns(0).Caption = "ID"
    GrillaStock.Columns(1).Caption = "Descripcion"
    GrillaStock.Columns(2).Caption = "Categoria"
    GrillaStock.Columns(3).Caption = "U. de Medida"
    GrillaStock.Columns(4).Caption = "Stock Minimo"
    GrillaStock.Columns(5).Caption = "Proveedor"
    GrillaStock.Columns(6).Caption = "Precio Unitario"
    GrillaStock.Columns(7).Caption = "Cantidad"
    
    GrillaStock.Columns(0).Width = 500
    GrillaStock.Columns(1).Width = 2000
    GrillaStock.Columns(2).Width = 2000
    GrillaStock.Columns(3).Width = 2000
    GrillaStock.Columns(4).Width = 1000
    GrillaStock.Columns(5).Width = 2000
    GrillaStock.Columns(6).Width = 700
End Function

Private Sub Command1_Click()
Dim fechaFiltro As Date
Dim fechaStr As String

If IsDate(TextFecha.Text) Then
    fechaFiltro = CDate(TextFecha.Text)
    ' Formateamos en el formato que está guardado en la BD, por ejemplo "dd/mm/yyyy"
    fechaStr = Format(fechaFiltro, "dd/mm/yyyy")

    ' Como es texto, comparamos con comillas simples
    DataVentas.RecordSource = "SELECT * FROM ventas WHERE fecha_venta = '" & fechaStr & "'"
    DataVentas.Refresh

    FormatearGrilla
    Text2.Text = "SELECT * FROM ventas WHERE fecha_venta = '" & TextFecha.Text & "'"
Else
    MsgBox "Ingrese fecha válida en formato 'dd/mm/yyyy'", , "Error"
    TextFecha.SetFocus
    Text2.Text = "SELECT * FROM ventas"

    DataVentas.RecordSource = "SELECT * FROM ventas"
    DataVentas.Refresh

    FormatearGrilla
End If

End Sub
Private Sub Command2_Click()
' Tomamos la consulta que está en el Text1
Dim consultaSQL As String
consultaSQL = Text2.Text

' Aplicamos esa consulta al comandoStock
DataEnvironment1.Commands("comandoVenta").CommandText = consultaSQL

' Cerramos el recordset si está abierto, para forzar el refresh
If DataEnvironment1.rscomandoVenta.State = 1 Then
    DataEnvironment1.rscomandoVenta.Close
End If

' Ejecutamos el comando para actualizar los datos
DataEnvironment1.comandoVenta

' Asignamos los datos al reporte
Set rptVentas.DataSource = DataEnvironment1
rptVentas.DataMember = "comandoVenta"

' Mostramos el reporte
rptVentas.Show 1

End Sub
Private Sub Command3_Click()

If Option2.Value = True Then
    FrameFiltrar.Visible = True
    FrameFiltrar.Left = 3960
    
    FrameStock.Enabled = False
    
    OptionVentas.Enabled = False
    OptionStock.Enabled = False
    
    DataFiltro.RecordSource = "SELECT * FROM proveedores"
    DataFiltro.Refresh
ElseIf Option3.Value = True Then
    FrameFiltrar2.Visible = True
    FrameFiltrar2.Left = 3960

    FrameStock.Enabled = False
    
    OptionVentas.Enabled = False
    OptionStock.Enabled = False
    
    DataFiltro2.RecordSource = "SELECT * FROM categorias"
    DataFiltro2.Refresh
End If

End Sub

Private Sub Command4_Click()
' Tomamos la consulta que está en el Text1
Dim consultaSQL As String
consultaSQL = Text1.Text

' Aplicamos esa consulta al comandoStock
DataEnvironment1.Commands("comandoStock").CommandText = consultaSQL

' Cerramos el recordset si está abierto, para forzar el refresh
If DataEnvironment1.rscomandoStock.State = 1 Then
    DataEnvironment1.rscomandoStock.Close
End If

' Ejecutamos el comando para actualizar los datos
DataEnvironment1.comandoStock

' Asignamos los datos al reporte
Set rptStock.DataSource = DataEnvironment1
rptStock.DataMember = "comandoStock"

' Mostramos el reporte
rptStock.Show 1

End Sub

Private Sub Command5_Click()

FrameStock.Enabled = True
FrameFiltrar.Visible = False
FrameFiltrar.Left = 12840
OptionVentas.Enabled = True
OptionStock.Enabled = True

End Sub

Private Sub Command6_Click()
Dim filtro As String

filtro = DBCombo1.Text

If Option2.Value = True Then
    DataStock.RecordSource = "SELECT * FROM c_stock WHERE proveedor = '" & filtro & "'"
    DataStock.Refresh

    FormatearGrilla
    
    FrameStock.Enabled = True
    FrameFiltrar.Visible = False
    FrameFiltrar.Left = 12840
    OptionVentas.Enabled = True
    OptionStock.Enabled = True
    
    Text1.Text = "SELECT * FROM c_stock WHERE proveedor = '" & filtro & "'"
End If

End Sub

Private Sub Command7_Click()

FrameStock.Enabled = True
FrameFiltrar2.Visible = False
FrameFiltrar2.Left = 12840
OptionVentas.Enabled = True
OptionStock.Enabled = True

End Sub

Private Sub Command8_Click()
Dim filtro As String

filtro = DBCombo2.Text

If Option3.Value = True Then
    DataStock.RecordSource = "SELECT * FROM c_stock WHERE categoria = '" & filtro & "'"
    DataStock.Refresh

    FormatearGrilla
    
    FrameStock.Enabled = True
    FrameFiltrar2.Visible = False
    FrameFiltrar2.Left = 12840
    OptionVentas.Enabled = True
    OptionStock.Enabled = True
    
    Text1.Text = "SELECT * FROM c_stock WHERE categoria = '" & filtro & "'"
End If

End Sub

Private Sub Form_Activate()

DataVentas.RecordSource = "SELECT * FROM ventas"
DataVentas.Refresh

DataStock.RecordSource = "SELECT * FROM c_stock"
DataStock.Refresh

DataFiltro.RecordSource = "SELECT * FROM proveedores"
DataFiltro2.RecordSource = "SELECT * FROM categorias"

FormatearGrilla

End Sub

Private Sub Form_Load()

DataVentas.DatabaseName = App.Path & "\database.mdb"
DataStock.DatabaseName = App.Path & "\database.mdb"
DataFiltro.DatabaseName = App.Path & "\database.mdb"
DataFiltro2.DatabaseName = App.Path & "\database.mdb"

Text1.Text = "SELECT * FROM c_stock"
Text2.Text = "SELECT * FROM ventas"

End Sub

Private Sub Option1_Click()

DataStock.RecordSource = "SELECT * FROM c_stock"
DataStock.Refresh
FormatearGrilla

Text1.Text = "SELECT * FROM c_stock"

End Sub

Private Sub Option2_Click()

DataStock.RecordSource = "SELECT * FROM c_stock ORDER BY proveedor"
DataStock.Refresh
FormatearGrilla

Text1.Text = "SELECT * FROM c_stock ORDER BY proveedor"

End Sub

Private Sub Option3_Click()

DataStock.RecordSource = "SELECT * FROM c_stock ORDER BY categoria"
DataStock.Refresh
FormatearGrilla

Text1.Text = "SELECT * FROM c_stock ORDER BY categoria"

End Sub

Private Sub Option4_Click()

DataStock.RecordSource = "SELECT * FROM c_stock ORDER BY cantidad"
DataStock.Refresh
FormatearGrilla

Text1.Text = "SELECT * FROM c_stock ORDER BY cantidad"

End Sub

Private Sub OptionVentas_Click()

OptionStock.Value = False
FrameStock.Visible = False
FrameVentas.Visible = True

End Sub

Private Sub OptionStock_Click()

OptionVentas.Value = False
FrameVentas.Visible = False
FrameStock.Visible = True

End Sub
