VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormVentas 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ventas"
   ClientHeight    =   6135
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   13095
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   10560
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6720
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame FrameVentas 
      BackColor       =   &H0080C0FF&
      Caption         =   "Ventas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5655
      Left            =   120
      TabIndex        =   29
      Top             =   7200
      Visible         =   0   'False
      Width           =   12855
      Begin VB.CommandButton Command10 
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
         Height          =   495
         Left            =   10320
         TabIndex        =   31
         Top             =   5040
         Width           =   2415
      End
      Begin VB.Data DataTickets 
         Caption         =   "Data1"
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
         Top             =   5040
         Visible         =   0   'False
         Width           =   1140
      End
      Begin MSDBGrid.DBGrid DBGrid4 
         Bindings        =   "Form1.frx":0000
         Height          =   4575
         Left            =   120
         OleObjectBlob   =   "Form1.frx":001A
         TabIndex        =   30
         Top             =   360
         Width           =   12615
      End
   End
   Begin VB.Data DataDetalleCombo 
      Caption         =   "DataDetalleCombo"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   14280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6000
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataUnidadMedida 
      Caption         =   "DataUnidadMedida"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6720
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataStock 
      Caption         =   "DataStock"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6480
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataDescripcionMenu 
      Caption         =   "DataDescripcionMenu"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Frame FrameProducto 
      BackColor       =   &H0080C0FF&
      Caption         =   "Productos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5655
      Left            =   15000
      TabIndex        =   7
      Top             =   120
      Visible         =   0   'False
      Width           =   12855
      Begin VB.CommandButton Command4 
         Caption         =   "Seleccionar"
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
         Left            =   11280
         TabIndex        =   14
         Top             =   5040
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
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
         Height          =   495
         Left            =   9720
         TabIndex        =   13
         Top             =   5040
         Width           =   1455
      End
      Begin MSDBGrid.DBGrid DBGrid1 
         Bindings        =   "Form1.frx":09E5
         Height          =   4215
         Left            =   120
         OleObjectBlob   =   "Form1.frx":0A00
         TabIndex        =   11
         Top             =   720
         Width           =   12615
      End
      Begin VB.Data DataProducto 
         Caption         =   "DataProducto"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   11640
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   240
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         BackColor       =   &H0080C0FF&
         Caption         =   "Bebidas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2400
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Combos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H0080C0FF&
         Caption         =   "Menus"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.Data DataCombo 
      Caption         =   "DataCombo"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   13080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataBebida 
      Caption         =   "DataBebida"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   13080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6480
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command8 
      Caption         =   "X Detalle"
      Height          =   375
      Left            =   13080
      TabIndex        =   28
      Top             =   5400
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton Command7 
      Caption         =   "X Venta"
      Height          =   375
      Left            =   13080
      TabIndex        =   27
      Top             =   4920
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Data DataMenu 
      Caption         =   "DataMenu"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   13080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6720
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataDetalleVenta 
      Caption         =   "DataDetalleVenta"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   11760
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6720
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid3 
      Bindings        =   "Form1.frx":13C3
      Height          =   1215
      Left            =   120
      OleObjectBlob   =   "Form1.frx":13E2
      TabIndex        =   26
      Top             =   5880
      Visible         =   0   'False
      Width           =   12855
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Aplicar Descuento"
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
      Left            =   2280
      TabIndex        =   24
      Top             =   4200
      Width           =   2055
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Realizar Venta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   10440
      TabIndex        =   23
      Top             =   4920
      Width           =   2535
   End
   Begin VB.ListBox ListaCantidad 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3540
      ItemData        =   "Form1.frx":1DAD
      Left            =   10440
      List            =   "Form1.frx":1DAF
      TabIndex        =   16
      Top             =   600
      Width           =   2535
   End
   Begin VB.ListBox ListaProductos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000007&
      Height          =   3540
      ItemData        =   "Form1.frx":1DB1
      Left            =   120
      List            =   "Form1.frx":1DB3
      TabIndex        =   15
      Top             =   600
      Width           =   10335
   End
   Begin VB.Data DataVentas 
      Caption         =   "DataVentas"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   9120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   5400
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Nueva Venta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   120
      TabIndex        =   22
      Top             =   4200
      Width           =   2055
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Agregar"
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
      Left            =   11520
      TabIndex        =   12
      Top             =   120
      Width           =   1455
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
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   120
      Width           =   3255
   End
   Begin VB.CommandButton CommandDecrementar 
      Caption         =   "-"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10440
      TabIndex        =   5
      Top             =   120
      Width           =   495
   End
   Begin VB.CommandButton CommandIncrementar 
      Caption         =   "+"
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
      Left            =   10920
      TabIndex        =   4
      Top             =   120
      Width           =   495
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
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   120
      Width           =   3255
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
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
      Left            =   5520
      TabIndex        =   1
      Top             =   120
      Width           =   495
   End
   Begin VB.TextBox TextID_Menu 
      BackColor       =   &H0080FFFF&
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
      Left            =   13080
      TabIndex        =   17
      Top             =   120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox TextID_Combo 
      BackColor       =   &H0080FFFF&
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
      Left            =   13680
      TabIndex        =   18
      Top             =   120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox TextID_Bebida 
      BackColor       =   &H0080FFFF&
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
      Left            =   14280
      TabIndex        =   19
      Top             =   120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox TextID_Venta 
      BackColor       =   &H0080FF80&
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
      Left            =   9720
      TabIndex        =   20
      Top             =   5040
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox TextTotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   6600
      Locked          =   -1  'True
      TabIndex        =   21
      Text            =   "0"
      Top             =   4200
      Width           =   6375
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Ver Ventas"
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
      Left            =   4440
      TabIndex        =   32
      Top             =   4200
      Width           =   2055
   End
   Begin MSDBGrid.DBGrid DBGrid2 
      Bindings        =   "Form1.frx":1DB5
      Height          =   855
      Left            =   120
      OleObjectBlob   =   "Form1.frx":1DCE
      TabIndex        =   25
      Top             =   4920
      Visible         =   0   'False
      Width           =   10215
   End
   Begin VB.Label Label2 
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
      Left            =   6120
      TabIndex        =   2
      Top             =   175
      Width           =   975
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Seleccionar Producto:"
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
      TabIndex        =   0
      Top             =   175
      Width           =   2055
   End
End
Attribute VB_Name = "FormVentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Función para obtener el precio unitario de un menú o bebida según el tipo
Private Function ObtenerPrecioUnitario(ByVal tipo As String, ByVal id As Integer) As Double
    Dim precio As Double
    Dim consultaSQL As String
    
    If tipo = "menu" Then
        consultaSQL = "SELECT precio FROM menu WHERE id_menu = " & id
    ElseIf tipo = "stock" Then
        consultaSQL = "SELECT precio_unitario FROM stock WHERE id_stock = " & id
    End If
    
    DataPrecio.RecordSource = consultaSQL
    DataPrecio.Refresh
    
    If Not DataPrecio.Recordset.EOF Then
        precio = DataPrecio.Recordset!precio
    Else
        precio = 0
    End If
    
    ObtenerPrecioUnitario = precio
End Function
Public Sub GenerarTicket()
    Dim archivo As Integer
    Dim ruta As String
    Dim fecha As String
    Dim hora As String
    Dim total As String
    Dim descripcion As String
    Dim cantidad As Double
    Dim precioUnitario As Double
    Dim idVenta As Integer
    Dim lineaProducto As String
    
    On Error GoTo ErrorHandler
    
    ' Obtener el último ID de venta
    DataTickets.RecordSource = "SELECT * FROM c_tickets ORDER BY id_venta DESC"
    DataTickets.Refresh

    If DataTickets.Recordset.EOF Then
        MsgBox "No hay ventas registradas.", vbExclamation
        Exit Sub
    End If

    idVenta = DataTickets.Recordset.Fields("id_venta").Value

    ' Filtrar los productos de esta venta
    DataTickets.RecordSource = "SELECT * FROM c_tickets WHERE id_venta = " & idVenta
    DataTickets.Refresh

    ' Obtener datos generales
    fecha = Format(Date, "dd/mm/yyyy")
    hora = DataTickets.Recordset.Fields("hora_venta")
    total = Format(DataTickets.Recordset.Fields("precio_total"), "0.00")

    ' Asegurar que existe el directorio
    If Dir(App.Path & "\tickets", vbDirectory) = "" Then
        MkDir App.Path & "\tickets"
    End If

    ' Crear archivo
    ruta = App.Path & "\tickets\ticket_" & idVenta & "_" & Format(Date, "dd-mm-yyyy") & ".txt"
    archivo = FreeFile
    Open ruta For Output As #archivo

    ' Encabezado del ticket (mejorado)
    Print #archivo, "========================================"
    Print #archivo, "          TICKET DE VENTA"
    Print #archivo, "========================================"
    Print #archivo, "N° Venta: " & idVenta & vbTab & "Fecha: " & fecha
    Print #archivo, "Hora: " & hora
    Print #archivo, String(40, "-")
    Print #archivo, "DESCRIPCIÓN" & vbTab & "CANT." & vbTab & "P.UNIT."
    Print #archivo, String(40, "-")

    ' Detalle de productos
    Do While Not DataTickets.Recordset.EOF
        ' Manejo de valores nulos
        descripcion = IIf(IsNull(DataTickets.Recordset.Fields("descripcion")), "SIN DESCRIPCION", DataTickets.Recordset.Fields("descripcion"))
        cantidad = IIf(IsNull(DataTickets.Recordset.Fields("cantidad")), 0, DataTickets.Recordset.Fields("cantidad"))
        precioUnitario = IIf(IsNull(DataTickets.Recordset.Fields("precio_unitario")), 0, DataTickets.Recordset.Fields("precio_unitario"))
        
        ' Formatear línea con tabulaciones
        lineaProducto = descripcion & vbTab & _
                        Format(cantidad, "0") & vbTab & _
                        Format(precioUnitario, "$ 0.00")
        
        Print #archivo, lineaProducto
        DataTickets.Recordset.MoveNext
    Loop

    ' Total
    Print #archivo, String(40, "-")
    Print #archivo, "TOTAL:" & vbTab & vbTab & "$ " & total
    Print #archivo, "========================================"
    Print #archivo, "Gracias por su compra!"
    
    Close #archivo

    ' Mostrar mensaje con opción para abrir el ticket
    If MsgBox("Ticket generado correctamente." & vbCrLf & "¿Desea abrir el ticket ahora?", vbInformation + vbYesNo, "Éxito") = vbYes Then
        Shell "notepad.exe " & ruta, vbNormalFocus
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error al generar ticket:" & vbCrLf & Err.Description, vbCritical, "Error"
    If archivo > 0 Then Close #archivo
End Sub
Private Sub Command1_Click()

FrameProducto.Visible = True
FrameProducto.Left = 120
FrameProducto.Top = 600

End Sub

Private Sub Command10_Click()

FrameVentas.Visible = False
FrameVentas.Top = 7200

End Sub

Private Sub Command11_Click()

FrameVentas.Visible = True
FrameVentas.Top = 120
DataTickets.Refresh

End Sub

Private Sub Command2_Click()

If Text1.Text = "" Or Text2.Text = "" Or Val(Text2.Text) <= 0 Then
    MsgBox "Selecciona un producto o ingresa una cantidad válida", vbExclamation, "Error"
ElseIf TextID_Combo = Empty And TextID_Bebida = Empty Then
    ' Variables locales
    Dim precioUnitario As Double
    Dim total As Double
    Dim cantidad As Integer
    Dim nuevoTotal As Double ' Nuevo total acumulado
    
    cantidad = Val(Text2.Text)
    
    ' Conectar al menú para obtener el precio
    DataMenu.RecordSource = "SELECT * FROM menu WHERE id_menu = " & TextID_Menu.Text
    DataMenu.Refresh

    If DataMenu.Recordset.RecordCount = 0 Then
        MsgBox "No se encontró el menú seleccionado.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Obtener el precio unitario del menú
    precioUnitario = DataMenu.Recordset.Fields("precio")
    total = precioUnitario * cantidad
    
    ' Conectar al detalle_venta para agregar el registro
    DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta"
    DataDetalleVenta.Refresh
    DataDetalleVenta.Recordset.AddNew
    DataDetalleVenta.Recordset.Fields("id_venta") = Val(TextID_Venta.Text)
    DataDetalleVenta.Recordset.Fields("id_menu") = TextID_Menu.Text
    DataDetalleVenta.Recordset.Fields("id_combo") = Null
    DataDetalleVenta.Recordset.Fields("id_bebida") = Null
    DataDetalleVenta.Recordset.Fields("cantidad") = cantidad
    DataDetalleVenta.Recordset.Fields("precio_unitario") = precioUnitario
    DataDetalleVenta.Recordset.Fields("total") = total
    DataDetalleVenta.Recordset.Update
    
    ' Actualizar el total acumulado en TextTotal
    nuevoTotal = Val(TextTotal.Text) + total
    TextTotal.Text = Format(nuevoTotal, "0.00") ' Formatear el total con dos decimales
    
    ' Mensaje de confirmación
    'MsgBox "Producto agregado exitosamente.", vbInformation, "Éxito"
    
    ListaProductos.AddItem (Text1.Text)
    ListaCantidad.AddItem (Text2.Text)
    
    Text1.Text = ""
    Text2.Text = ""
    
    Command1.SetFocus
    
ElseIf TextID_Menu = Empty And TextID_Bebida = Empty Then
    ' Variables locales
    Dim precioUnitarioCombo As Double
    Dim totalCombo As Double
    Dim cantidadCombo As Integer
    Dim nuevoTotalCombo As Double ' Nuevo total acumulado
    
    cantidadCombo = Val(Text2.Text)
    
    ' Conectar a la tabla combos para obtener el precio
    DataCombo.RecordSource = "SELECT * FROM combos WHERE id_combo = " & TextID_Combo.Text
    DataCombo.Refresh
    
    If DataCombo.Recordset.RecordCount = 0 Then
        MsgBox "No se encontró el combo seleccionado.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Obtener el precio unitario del combo
    precioUnitarioCombo = DataCombo.Recordset.Fields("precio")
    totalCombo = precioUnitarioCombo * cantidadCombo
    
    ' Conectar al detalle_venta para agregar el registro
    DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta"
    DataDetalleVenta.Refresh
    DataDetalleVenta.Recordset.AddNew
    DataDetalleVenta.Recordset.Fields("id_venta") = Val(TextID_Venta.Text)
    DataDetalleVenta.Recordset.Fields("id_menu") = Null ' No es un menú
    DataDetalleVenta.Recordset.Fields("id_bebida") = Null ' No es una bebida
    DataDetalleVenta.Recordset.Fields("id_combo") = TextID_Combo ' Guardar como combo
    DataDetalleVenta.Recordset.Fields("cantidad") = cantidadCombo
    DataDetalleVenta.Recordset.Fields("precio_unitario") = precioUnitarioCombo
    DataDetalleVenta.Recordset.Fields("total") = totalCombo
    DataDetalleVenta.Recordset.Update
    
    ' Actualizar el total acumulado en TextTotal
    nuevoTotalCombo = Val(TextTotal.Text) + totalCombo
    TextTotal.Text = Format(nuevoTotalCombo, "0.00") ' Formatear el total con dos decimales
    
    ' Mensaje de confirmación
    ' MsgBox "Combo agregado exitosamente.", vbInformation, "Éxito"
    
    ' Agregar a las listas de productos y cantidades
    ListaProductos.AddItem (Text1.Text)
    ListaCantidad.AddItem (Text2.Text)
    
    ' Limpiar los campos de entrada
    Text1.Text = ""
    Text2.Text = ""
    
    Command1.SetFocus
ElseIf TextID_Menu = Empty And TextID_Combo = Empty Then
    ' Variables locales
    Dim precioUnitarioBebida As Double
    Dim totalBebida As Double
    Dim cantidadBebida As Integer
    Dim nuevoTotalBebida As Double ' Nuevo total acumulado
    
    cantidadBebida = Val(Text2.Text)
    
    ' Conectar al stock para obtener el precio
    DataBebida.RecordSource = "SELECT * FROM stock WHERE id_stock = " & TextID_Bebida.Text
    DataBebida.Refresh
    
    If DataBebida.Recordset.RecordCount = 0 Then
        MsgBox "No se encontró la bebida seleccionada.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Obtener el precio unitario de la bebida
    precioUnitarioBebida = DataBebida.Recordset.Fields("precio_unitario")
    totalBebida = precioUnitarioBebida * cantidadBebida
    
    ' Conectar al detalle_venta para agregar el registro
    DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta"
    DataDetalleVenta.Refresh
    DataDetalleVenta.Recordset.AddNew
    DataDetalleVenta.Recordset.Fields("id_venta") = Val(TextID_Venta.Text)
    DataDetalleVenta.Recordset.Fields("id_menu") = Null
    DataDetalleVenta.Recordset.Fields("id_combo") = Null
    DataDetalleVenta.Recordset.Fields("id_bebida") = TextID_Bebida.Text
    DataDetalleVenta.Recordset.Fields("cantidad") = cantidadBebida
    DataDetalleVenta.Recordset.Fields("precio_unitario") = precioUnitarioBebida
    DataDetalleVenta.Recordset.Fields("total") = totalBebida
    DataDetalleVenta.Recordset.Update
    
    ' Actualizar el total acumulado en TextTotal
    nuevoTotalBebida = Val(TextTotal.Text) + totalBebida
    TextTotal.Text = Format(nuevoTotalBebida, "0.00") ' Formatear el total con dos decimales
    
    ' Mensaje de confirmación
    ' MsgBox "Bebida agregada exitosamente.", vbInformation, "Éxito"
    
    ' Agregar a las listas de productos y cantidades
    ListaProductos.AddItem (Text1.Text)
    ListaCantidad.AddItem (Text2.Text)
    
    ' Limpiar los campos de entrada
    Text1.Text = ""
    Text2.Text = ""
    
    Command1.SetFocus
End If

End Sub

Private Sub Command3_Click()

FrameProducto.Visible = False
FrameProducto.Left = 13200
FrameProducto.Top = 600

End Sub

Private Sub Command4_Click()

If Option1.Value = True Then
    TextID_Menu = CStr(DataProducto.Recordset("id_menu").Value)
    
    TextID_Combo.Text = ""
    TextID_Bebida.Text = ""
    
    Text1.Text = DataProducto.Recordset("descripcion").Value
    
    FrameProducto.Visible = False
    FrameProducto.Left = 13200
    FrameProducto.Top = 600
ElseIf Option2.Value = True Then
    TextID_Combo = CStr(DataProducto.Recordset("id_combo").Value)
    
    TextID_Menu.Text = ""
    TextID_Bebida.Text = ""
    
    Text1.Text = DataProducto.Recordset("descripcion").Value
    
    FrameProducto.Visible = False
    FrameProducto.Left = 13200
    FrameProducto.Top = 600
ElseIf Option3.Value = True Then
    TextID_Bebida = CStr(DataProducto.Recordset("id_stock").Value)
    
    TextID_Menu.Text = ""
    TextID_Combo.Text = ""
    
    Text1.Text = DataProducto.Recordset("descripcion").Value
    
    FrameProducto.Visible = False
    FrameProducto.Left = 13200
    FrameProducto.Top = 600
End If

End Sub

Private Sub Command5_Click()
    ' Al presionar "Nueva Venta"
    If Command5.Caption = "Nueva Venta" Then
        Command5.Caption = "Cancelar Venta"
    
        ' Habilitar campos y botones
        Text1.Enabled = True
        Text2.Enabled = True
        Command1.Enabled = True
        Command1.SetFocus
        Command2.Enabled = True
        CommandIncrementar.Enabled = True
        CommandDecrementar.Enabled = True
        ListaProductos.Enabled = True
        ListaCantidad.Enabled = True
        
        ' Limpiar listas y total
        ListaProductos.Clear
        ListaCantidad.Clear
        TextTotal.Text = "0"
        TextID_Menu.Text = ""
        TextID_Bebida.Text = ""
        TextID_Combo.Text = ""
    
        ' Crear un nuevo registro en la tabla VENTAS
        DataVentas.Recordset.AddNew
        DataVentas.Recordset!fecha_venta = Date
        DataVentas.Recordset!hora_venta = Format(Time, "hh:mm")
        DataVentas.Recordset!precio_total = 0
        DataVentas.Recordset.Update
        
        ' Obtener el nuevo ID de venta
        DataVentas.Recordset.MoveLast
        TextID_Venta.Text = DataVentas.Recordset!id_venta
        
        ' Refrescar el detalle de venta para esta nueva venta
        DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta WHERE id_venta = " & TextID_Venta.Text
        DataDetalleVenta.Refresh

    ' Al presionar "Cancelar Venta"
    ElseIf Command5.Caption = "Cancelar Venta" Then
        Command5.Caption = "Nueva Venta"

        ' Deshabilitar campos y botones
        Text1.Enabled = False
        Text2.Enabled = False
        Command1.Enabled = False
        Command2.Enabled = False
        CommandIncrementar.Enabled = False
        CommandDecrementar.Enabled = False
        Command5.SetFocus
        ListaProductos.Enabled = False
        ListaCantidad.Enabled = False
        FrameProducto.Visible = False
        FrameProducto.Left = 13200
        FrameProducto.Top = 600
        ListaProductos.Clear
        ListaCantidad.Clear
        TextID_Venta.Text = ""
        TextID_Menu.Text = ""
        TextID_Bebida.Text = ""
        TextID_Combo.Text = ""
        TextTotal.Text = "0"

        ' Eliminar el último registro creado
        If Not DataVentas.Recordset.EOF Then
            DataVentas.Recordset.MoveLast ' Ir al último registro
            DataVentas.Recordset.Delete ' Eliminarlo
            DataVentas.Recordset.MoveFirst ' Actualizar la posición del recordset
        End If
    End If

End Sub
Private Sub Command6_Click()
    Dim descuentoStr As String
    Dim descuento As Double
    Dim total As Double
    Dim totalConDescuento As Double

    ' Pedimos el descuento al usuario
    descuentoStr = InputBox("Ingrese el porcentaje de descuento:", "Aplicar Descuento")

    ' Validamos que haya ingresado algo y que sea numérico
    If IsNumeric(descuentoStr) Then
        descuento = Val(descuentoStr)

        ' Aseguramos que esté entre 0 y 100
        If descuento >= 0 And descuento <= 100 Then
            ' Convertimos el texto a número
            total = Val(TextTotal.Text)

            ' Aplicamos el descuento
            totalConDescuento = total - (total * (descuento / 100))

            ' Mostramos el nuevo total
            TextTotal.Text = Format(totalConDescuento, "0.00")
        Else
            MsgBox "El descuento debe estar entre 0 y 100.", vbExclamation, "Error"
        End If
    Else
        MsgBox "Por favor, ingrese un número válido.", vbExclamation, "Error"
    End If
End Sub
Private Sub Command7_Click()
' Establecer el Recordset a la tabla menu
DataVentas.RecordSource = "SELECT * FROM ventas"
DataVentas.Refresh
DataVentas.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataVentas.Recordset.EOF
    DataVentas.Recordset.Delete
    DataVentas.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataVentas.Refresh
MsgBox "Todos los registros de ventas han sido eliminados.", vbInformation
End Sub

Private Sub Command8_Click()

' Establecer el Recordset a la tabla descripcion_menu
DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta"
DataDetalleVenta.Refresh
DataDetalleVenta.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataDetalleVenta.Recordset.EOF
    DataDetalleVenta.Recordset.Delete
    DataDetalleVenta.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataDetalleVenta.Refresh
MsgBox "Todos los registros de detalle_venta han sido eliminados.", vbInformation

End Sub
Private Sub Command9_Click()
    ' Variables locales
    Dim idVenta As Integer
    Dim idMenu As Variant
    Dim idBebida As Variant
    Dim idCombo As Variant
    Dim mensaje As String
    Dim cantidad_venta As Double ' Asegúrate de definir la cantidad de venta
    Dim cantidad_descontar As Double
    Dim cantidad_menu As Double ' Variable para la cantidad de menú
    Dim cantidad_stock As Double ' Variable para el stock disponible
    Dim id_stock As Integer
    Dim id_unidad_medida_menu As Integer
    Dim id_unidad_medida_stock As Integer

    ' Validar que se haya ingresado un ID de venta
    If Trim(TextID_Venta.Text) = "" Then
        MsgBox "Por favor, ingresa un ID de venta.", vbExclamation, "Error"
        Exit Sub
    End If

    ' Obtener el ID de venta
    idVenta = Val(TextID_Venta.Text)

    ' Consultar los registros de la tabla detalle_venta con el id_venta indicado
    DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta WHERE id_venta = " & idVenta
    DataDetalleVenta.Refresh

    ' Mover al primer registro
    DataDetalleVenta.Recordset.MoveFirst

    ' Recorrer los registros usando WHILE ... WEND
    While Not DataDetalleVenta.Recordset.EOF
        ' Obtener los valores de los campos
        idMenu = DataDetalleVenta.Recordset.Fields("id_menu").Value
        idBebida = DataDetalleVenta.Recordset.Fields("id_bebida").Value
        idCombo = DataDetalleVenta.Recordset.Fields("id_combo").Value

        ' Aquí debes definir la cantidad_venta basada en el valor del registro actual
        cantidad_venta = DataDetalleVenta.Recordset.Fields("cantidad").Value

        ' Mostrar valores de las variables en los MsgBox
        'MsgBox "idMenu: " & idMenu & vbCrLf & "idBebida: " & idBebida & vbCrLf & "idCombo: " & idCombo & vbCrLf & "cantidad_venta: " & cantidad_venta

        ' CONDICION PARA DESCONTAR UN MENU
        If Not IsNull(idMenu) And IsNull(idBebida) And IsNull(idCombo) Then
            ' mensaje = "Este registro corresponde a un MENU." & vbCrLf & "ID Bebida: " & idBebida

            DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu WHERE id_menu = " & idMenu
            DataDescripcionMenu.Refresh

            If Not DataDescripcionMenu.Recordset.EOF Then
                While Not DataDescripcionMenu.Recordset.EOF
                    ' Obtener datos de cada ingrediente
                    id_stock = CInt(DataDescripcionMenu.Recordset("id_stock").Value)
                    id_unidad_medida_menu = CInt(DataDescripcionMenu.Recordset("id_unidad_medida").Value)
                    cantidad_menu = CDbl(DataDescripcionMenu.Recordset("cantidad").Value)

                    ' Mostrar valores de cantidad_menu
                    ' MsgBox "id_stock: " & id_stock & vbCrLf & "cantidad_menu: " & cantidad_menu & vbCrLf & "id_unidad_medida_menu: " & id_unidad_medida_menu

                    ' Consultar el stock actual del ingrediente
                    DataStock.RecordSource = "SELECT * FROM stock WHERE id_stock = " & id_stock
                    DataStock.Refresh
                    ' MsgBox "Consulta realizada para el stock del ingrediente ID: " & id_stock

                    If Not DataStock.Recordset.EOF Then
                        id_unidad_medida_stock = CInt(DataStock.Recordset("id_unidad_medida").Value)
                        cantidad_stock = CDbl(DataStock.Recordset("cantidad").Value)

                        ' Mostrar valores de cantidad_stock y unidades de medida
                        ' MsgBox "id_unidad_medida_stock: " & id_unidad_medida_stock & vbCrLf & "cantidad_stock: " & cantidad_stock

                        ' **Aquí no hacemos conversiones, simplemente multiplicamos la cantidad del menú por la cantidad que se desea vender**
                        cantidad_descontar = cantidad_menu * cantidad_venta ' Multiplicación directa sin conversiones
                        cantidad_descontar = Round(cantidad_descontar, 2) ' Redondear a 2 decimales

                        ' Mostrar el resultado del cálculo
                        ' MsgBox "Cantidad a descontar: " & cantidad_descontar

                        ' Verificar si hay stock suficiente
                        If cantidad_stock >= cantidad_descontar Then
                            ' MsgBox "Hay suficiente stock. Descontando " & cantidad_descontar & " del stock."
                            ' Descontar del stock
                            cantidad_stock = Round(cantidad_stock - cantidad_descontar, 2)

                            ' Actualizar el stock
                            DataStock.Recordset.Edit
                            DataStock.Recordset("cantidad").Value = cantidad_stock
                            DataStock.Recordset.Update
                            'MsgBox "Stock actualizado. Nueva cantidad disponible: " & cantidad_stock
                        Else
                            MsgBox "No hay suficiente stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                            Exit Sub
                        End If
                    Else
                        MsgBox "No se encontró stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                        Exit Sub
                    End If

                    ' Avanzar al siguiente ingrediente
                    DataDescripcionMenu.Recordset.MoveNext
                Wend
            Else
                MsgBox "No hay ingredientes definidos para el menú.", vbExclamation
            End If

        ' CONDICION PARA DESCONTAR UNA BEBIDA
        ElseIf IsNull(idMenu) And Not IsNull(idBebida) And IsNull(idCombo) Then
            ' Caso cuando el registro corresponde a una BEBIDA
            ' mensaje = "Este registro corresponde a una BEBIDA." & vbCrLf & "ID Bebida: " & idBebida
            ' MsgBox mensaje, vbInformation, "Detalle de Venta"

            ' Buscar el stock para la bebida
            DataStock.RecordSource = "SELECT * FROM stock WHERE id_stock = " & idBebida
            DataStock.Refresh

            If Not DataStock.Recordset.EOF Then
                ' Obtener la cantidad de stock disponible
                id_stock = CInt(DataStock.Recordset("id_stock").Value)
                cantidad_stock = CDbl(DataStock.Recordset("cantidad").Value)

                ' Mostrar el stock disponible
                'MsgBox "id_stock: " & id_stock & vbCrLf & "cantidad_stock: " & cantidad_stock

                ' Descontar la cantidad de stock por la venta
                cantidad_descontar = cantidad_venta ' En este caso no se necesita conversión de unidades
                cantidad_descontar = Round(cantidad_descontar, 2) ' Redondear a 2 decimales

                ' Verificar si hay suficiente stock
                If cantidad_stock >= cantidad_descontar Then
                    'MsgBox "Hay suficiente stock de bebida. Descontando " & cantidad_descontar & " unidades."
                    ' Descontar del stock
                    cantidad_stock = Round(cantidad_stock - cantidad_descontar, 2)

                    ' Actualizar el stock
                    DataStock.Recordset.Edit
                    DataStock.Recordset("cantidad").Value = cantidad_stock
                    DataStock.Recordset.Update
                    'MsgBox "Stock actualizado. Nueva cantidad disponible: " & cantidad_stock
                Else
                    MsgBox "No hay suficiente stock para la bebida: " & idBebida, vbExclamation, "Error"
                    Exit Sub
                End If
            Else
                MsgBox "No se encontró stock para la bebida:" & idBebida, vbExclamation, "Error"
                Exit Sub
            End If

        ' CONDICIÓN PARA DESCONTAR UN COMBO
        ElseIf IsNull(idMenu) And IsNull(idBebida) And Not IsNull(idCombo) Then
            mensaje = "Este registro corresponde a un COMBO." & vbCrLf & "ID Combo: " & idCombo
            'MsgBox mensaje, vbInformation, "Detalle de Venta"

            ' Consulta para obtener los detalles del combo
            DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo WHERE id_combo = " & idCombo
            DataDetalleCombo.Refresh
            'MsgBox "Consulta realizada para los detalles del combo ID: " & idCombo

            If Not DataDetalleCombo.Recordset.EOF Then
                While Not DataDetalleCombo.Recordset.EOF
                    ' Caso 1: Si id_menu no es nulo y id_stock es nulo (procesar menú)
                    If Not IsNull(DataDetalleCombo.Recordset("id_menu").Value) And IsNull(DataDetalleCombo.Recordset("id_stock").Value) Then
                        ' DESCONTAR MENU
                        
                        ' Asegúrate de que la consulta aquí se base en el ID correcto del menú del registro actual de detalle_combo
                        idMenu = CInt(DataDetalleCombo.Recordset("id_menu").Value) ' Tomamos el id_menu del registro actual
                        
                        If Not IsNull(idMenu) Then
                            ' Si id_menu no es nulo, procedemos con el código del menú
                        
                            ' Asegúrate de que la consulta aquí se base en el ID correcto del menú
                            DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu WHERE id_menu = " & idMenu
                            DataDescripcionMenu.Refresh
                        
                            If Not DataDescripcionMenu.Recordset.EOF Then
                                While Not DataDescripcionMenu.Recordset.EOF
                                    ' Obtener datos de cada ingrediente del menú
                                    id_stock = CInt(DataDescripcionMenu.Recordset("id_stock").Value)
                                    id_unidad_medida_menu = CInt(DataDescripcionMenu.Recordset("id_unidad_medida").Value)
                                    cantidad_menu = CDbl(DataDescripcionMenu.Recordset("cantidad").Value)
                        
                                    ' Mostrar valores de cantidad_menu
                                    'MsgBox "id_stock: " & id_stock & vbCrLf & "cantidad_menu: " & cantidad_menu & vbCrLf & "id_unidad_medida_menu: " & id_unidad_medida_menu
                        
                                    ' Consultar el stock actual del ingrediente
                                    DataStock.RecordSource = "SELECT * FROM stock WHERE id_stock = " & id_stock
                                    DataStock.Refresh
                                    'MsgBox "Consulta realizada para el stock del ingrediente ID: " & id_stock
                        
                                    If Not DataStock.Recordset.EOF Then
                                        id_unidad_medida_stock = CInt(DataStock.Recordset("id_unidad_medida").Value)
                                        cantidad_stock = CDbl(DataStock.Recordset("cantidad").Value)
                        
                                        ' Mostrar valores de cantidad_stock y unidades de medida
                                        'MsgBox "id_unidad_medida_stock: " & id_unidad_medida_stock & vbCrLf & "cantidad_stock: " & cantidad_stock
                        
                                        ' **Aquí no hacemos conversiones, simplemente multiplicamos la cantidad del menú por la cantidad que se desea vender**
                                        cantidad_descontar = cantidad_menu * cantidad_venta ' Multiplicación directa sin conversiones
                                        cantidad_descontar = Round(cantidad_descontar, 2) ' Redondear a 2 decimales
                        
                                        ' Mostrar el resultado del cálculo
                                        'MsgBox "Cantidad a descontar: " & cantidad_descontar
                        
                                        ' Verificar si hay stock suficiente
                                        If cantidad_stock >= cantidad_descontar Then
                                            'MsgBox "Hay suficiente stock. Descontando " & cantidad_descontar & " del stock."
                                            ' Descontar del stock
                                            cantidad_stock = Round(cantidad_stock - cantidad_descontar, 2)
                        
                                            ' Actualizar el stock
                                            DataStock.Recordset.Edit
                                            DataStock.Recordset("cantidad").Value = cantidad_stock
                                            DataStock.Recordset.Update
                                            'MsgBox "Stock actualizado. Nueva cantidad disponible: " & cantidad_stock
                                        Else
                                            MsgBox "No hay suficiente stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                                            Exit Sub
                                        End If
                                    Else
                                        MsgBox "No se encontró stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                                        Exit Sub
                                    End If
                        
                                    ' Avanzar al siguiente ingrediente
                                    DataDescripcionMenu.Recordset.MoveNext
                                Wend
                            Else
                                MsgBox "No hay ingredientes definidos para el menú.", vbExclamation
                            End If
                        Else
                            MsgBox "El ID del menú no está disponible para este combo.", vbExclamation
                        End If
                    

                    ' Caso: Si id_stock no es nulo y id_menu es nulo (procesar stock/bebida)
                    ElseIf Not IsNull(DataDetalleCombo.Recordset("id_stock").Value) And IsNull(DataDetalleCombo.Recordset("id_menu").Value) Then
                        id_stock = CInt(DataDetalleCombo.Recordset("id_stock").Value)
                        
                        ' Mostrar el valor obtenido
                        'MsgBox "id_stock: " & id_stock
                    
                        ' Consultar el stock actual del ingrediente
                        DataStock.RecordSource = "SELECT * FROM stock WHERE id_stock = " & id_stock
                        DataStock.Refresh
                        'MsgBox "Consulta realizada para el stock del ingrediente ID: " & id_stock
                    
                        If Not DataStock.Recordset.EOF Then
                            cantidad_stock = CDbl(IIf(IsNull(DataStock.Recordset("cantidad").Value), 0, DataStock.Recordset("cantidad").Value))
                    
                            ' Mostrar el valor de cantidad_stock
                            'MsgBox "cantidad_stock: " & cantidad_stock
                    
                            ' Calcular la cantidad a descontar
                            cantidad_descontar = cantidad_venta ' Aquí se toma de la cantidad de venta, ya que es un solo registro por bebida/stock
                            cantidad_descontar = Round(cantidad_descontar, 2) ' Redondear a 2 decimales
                    
                            ' Mostrar el resultado del cálculo
                            'MsgBox "Cantidad a descontar: " & cantidad_descontar
                    
                            ' Verificar si hay stock suficiente
                            If cantidad_stock >= cantidad_descontar Then
                                'MsgBox "Hay suficiente stock. Descontando " & cantidad_descontar & " del stock."
                                ' Descontar del stock
                                cantidad_stock = Round(cantidad_stock - cantidad_descontar, 2)
                    
                                ' Actualizar el stock
                                DataStock.Recordset.Edit
                                DataStock.Recordset("cantidad").Value = cantidad_stock
                                DataStock.Recordset.Update
                                'MsgBox "Stock actualizado. Nueva cantidad disponible: " & cantidad_stock
                            Else
                                MsgBox "No hay suficiente stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                                Exit Sub
                            End If
                        Else
                            MsgBox "No se encontró stock para el ingrediente: " & id_stock, vbExclamation, "Error"
                            Exit Sub
                        End If
                    
                    ' Caso: Ambos son nulos
                    Else
                        MsgBox "No se encontró ni un menú ni un stock válido.", vbExclamation
                    End If

                    DataDetalleCombo.Recordset.MoveNext
                Wend
            End If
        End If
        ' Mover al siguiente registro en la venta
        DataDetalleVenta.Recordset.MoveNext
    Wend
    
    Command5.Caption = "Nueva Venta"

    ' Deshabilitar campos y botones
    Text1.Enabled = False
    Text2.Enabled = False
    Command1.Enabled = False
    Command2.Enabled = False
    CommandIncrementar.Enabled = False
    CommandDecrementar.Enabled = False
    Command5.SetFocus
    ListaProductos.Enabled = False
    ListaCantidad.Enabled = False
    FrameProducto.Visible = False
    FrameProducto.Left = 13200
    FrameProducto.Top = 600
    ListaProductos.Clear
    ListaCantidad.Clear
    TextID_Menu.Text = ""
    TextID_Bebida.Text = ""
    TextID_Combo.Text = ""
    
    ' Realizar la venta
    ' Al final de la rutina, actualizamos la tabla ventas
    Dim horaActual As String
    Dim precioTotal As Double
    
    ' Obtener la hora actual
    horaActual = Format(Time, "hh:mm")
    
    ' Obtener el precio total desde el TextTotal
    precioTotal = CDbl(TextTotal.Text)

    ' Actualizar el registro en la tabla ventas
    DataVentas.RecordSource = "SELECT * FROM ventas WHERE id_venta = " & idVenta
    DataVentas.Refresh

    If Not DataVentas.Recordset.EOF Then
        DataVentas.Recordset.Edit
        DataVentas.Recordset("hora_venta").Value = horaActual
        DataVentas.Recordset("precio_total").Value = precioTotal
        DataVentas.Recordset.Update

        MsgBox "Venta realizada exitosamente.", vbInformation, "Éxito"
        Call GenerarTicket
        
        TextTotal.Text = "0"
    End If
    
    TextID_Venta.Text = ""
End Sub

Private Sub CommandIncrementar_Click()

Text2.Text = Val(Text2.Text) + 1

End Sub

Private Sub CommandDecrementar_Click()

If Val(Text2.Text) > 0 Then
    Text2.Text = Val(Text2.Text) - 1
Else
End If

End Sub
Private Sub Form_Activate()

DataProducto.RecordSource = "SELECT * FROM menu"
DataProducto.Refresh

DataVentas.RecordSource = "SELECT * FROM ventas"
DataVentas.Refresh

DataDetalleVenta.RecordSource = "SELECT * FROM detalle_venta"
DataDetalleVenta.Refresh

DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu"
DataDescripcionMenu.Refresh

DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
DataUnidadMedida.Refresh

DataTickets.RecordSource = "SELECT * FROM c_tickets"
DataTickets.Refresh

End Sub

Private Sub Form_Load()

DataVentas.DatabaseName = App.Path & "\database.mdb"
DataProducto.DatabaseName = App.Path & "\database.mdb"
DataDetalleVenta.DatabaseName = App.Path & "\database.mdb"
DataMenu.DatabaseName = App.Path & "\database.mdb"
DataBebida.DatabaseName = App.Path & "\database.mdb"
DataCombo.DatabaseName = App.Path & "\database.mdb"
DataDescripcionMenu.DatabaseName = App.Path & "\database.mdb"
DataStock.DatabaseName = App.Path & "\database.mdb"
DataUnidadMedida.DatabaseName = App.Path & "\database.mdb"
DataDetalleCombo.DatabaseName = App.Path & "\database.mdb"
DataTickets.DatabaseName = App.Path & "\database.mdb"
Data1.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Option1_Click()

DataProducto.RecordSource = "SELECT * FROM menu"
DataProducto.Refresh

End Sub

Private Sub Option2_Click()

DataProducto.RecordSource = "SELECT * FROM combos"
DataProducto.Refresh

End Sub

Private Sub Option3_Click()

DataProducto.RecordSource = "SELECT stock.id_stock, stock.descripcion, stock.precio_unitario " & _
                            "FROM stock INNER JOIN categorias " & _
                            "ON stock.id_categoria = categorias.id_categoria " & _
                            "WHERE categorias.categoria='Bebidas' OR categorias.categoria='Bebida'"
DataProducto.Refresh

End Sub
