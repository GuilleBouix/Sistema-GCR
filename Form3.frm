VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form FormNuevoMenu 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Crear Menu"
   ClientHeight    =   6135
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14895
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   14895
   Begin VB.CommandButton Command6 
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
      Height          =   615
      Left            =   12840
      TabIndex        =   20
      Top             =   5400
      Width           =   1935
   End
   Begin MSDBCtls.DBCombo DBCombo2 
      Bindings        =   "Form3.frx":0000
      DataSource      =   "DataUnidadMedida"
      Height          =   360
      Left            =   7920
      TabIndex        =   18
      Top             =   960
      Width           =   2535
      _ExtentX        =   4471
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
   Begin VB.CommandButton Command5 
      Caption         =   "Borrar Menu"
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
      Left            =   2760
      TabIndex        =   17
      Top             =   6240
      Width           =   2415
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Borrar Desc. Menu"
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
      TabIndex        =   16
      Top             =   6240
      Width           =   2415
   End
   Begin VB.Data DataUnidadMedida 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   13680
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "unidades_medida"
      Top             =   240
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
      Left            =   5280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "stock"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.Data DataDescripcionMenu 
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
      RecordSource    =   ""
      Top             =   6240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command3 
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
      Left            =   13200
      TabIndex        =   14
      Top             =   960
      Width           =   1575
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
      Height          =   375
      Left            =   10560
      TabIndex        =   13
      Top             =   960
      Width           =   2535
   End
   Begin MSDBCtls.DBCombo DBCombo1 
      Bindings        =   "Form3.frx":001F
      DataSource      =   "DataStock"
      Height          =   360
      Left            =   5280
      TabIndex        =   12
      Top             =   960
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   635
      _Version        =   393216
      Enabled         =   0   'False
      ListField       =   "descripcion"
      BoundColumn     =   "id_stock"
      Text            =   "Seleccionar Ingrediente"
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
   Begin VB.CommandButton Command2 
      Caption         =   "Modificar Precio"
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
      Left            =   10680
      TabIndex        =   6
      Top             =   5400
      Width           =   2055
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form3.frx":0037
      Height          =   3855
      Left            =   120
      OleObjectBlob   =   "Form3.frx":004E
      TabIndex        =   5
      Top             =   1440
      Width           =   5055
   End
   Begin VB.Data DataMenu 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3960
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "menu"
      Top             =   240
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox TextID 
      Height          =   405
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton Command1 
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
      Height          =   615
      Left            =   120
      TabIndex        =   2
      Top             =   5400
      Width           =   5055
   End
   Begin VB.TextBox Text1 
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
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   5055
   End
   Begin MSDBGrid.DBGrid DBGrid2 
      Bindings        =   "Form3.frx":0A11
      Height          =   2055
      Left            =   5280
      OleObjectBlob   =   "Form3.frx":0A33
      TabIndex        =   15
      Top             =   6120
      Visible         =   0   'False
      Width           =   9495
   End
   Begin VB.ListBox ListaIngrediente 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Left            =   5280
      TabIndex        =   19
      Top             =   1440
      Width           =   2655
   End
   Begin VB.ListBox ListUnidad 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Left            =   7920
      TabIndex        =   22
      Top             =   1440
      Width           =   2655
   End
   Begin VB.ListBox ListaCantidad 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Left            =   10560
      TabIndex        =   21
      Top             =   1440
      Width           =   4215
   End
   Begin VB.TextBox TextID2 
      Height          =   405
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   6120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   585
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   8
      Text            =   "0"
      Top             =   5400
      Width           =   5295
   End
   Begin VB.Label Label5 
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
      Left            =   10560
      TabIndex        =   11
      Top             =   720
      Width           =   4215
   End
   Begin VB.Label Label4 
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
      Left            =   7920
      TabIndex        =   10
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label Label3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Ingrediente:"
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
      Left            =   5280
      TabIndex        =   9
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label LabelSubtitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Agregar Ingredientes"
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
      Left            =   5280
      TabIndex        =   7
      Top             =   120
      Width           =   9495
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Descripcion del Menu:"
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
      TabIndex        =   3
      Top             =   720
      Width           =   5055
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Crear Menu"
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
      Width           =   5055
   End
End
Attribute VB_Name = "FormNuevoMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Variables globales
Dim precioTotalAcumulado As Double
Private Sub Command1_Click()
Dim descripcion As String
Dim precio As Double

' Captura de datos de los TextBox
descripcion = Text1.Text
precio = 0

' Verificar que los campos no estén vacíos
If Trim(descripcion) = "" Or precio < 0 Then
    MsgBox "Ingresa una descripción válida", vbExclamation
    Exit Sub
End If

' Verificar si ya existe un menú con esa descripción
DataMenu.RecordSource = "SELECT * FROM menu WHERE descripcion = '" & descripcion & "'"
DataMenu.Refresh

If Not DataMenu.Recordset.EOF Then
    MsgBox "Ya existe un menú con esa descripción.", vbExclamation, "Duplicado"
    Exit Sub
End If

' Agregar el nuevo ingrediente a la tabla
DataMenu.Recordset.AddNew ' Comienza un nuevo registro
DataMenu.Recordset.Fields("descripcion").Value = descripcion ' Asignar descripción
DataMenu.Recordset.Fields("precio").Value = precio ' Asignar precio
DataMenu.Recordset.Update ' Guarda el nuevo registro

' Moverse al último registro agregado para capturar el id_menu
DataMenu.Recordset.MoveLast ' Mueve al último registroTextID.Text = Data1.Recordset.Fields("id_menu").Value  ' Muestra el ID del último registro agregado
TextID = DataMenu.Recordset.Fields("id_menu").Value

' Actualizar la grilla
DataMenu.Refresh ' Refresca el Data1 para mostrar el nuevo registro en DBGrid1

Text1.Enabled = False
Text2.Enabled = False
DBCombo1.Enabled = True
DBCombo1.SetFocus
DBCombo2.Enabled = True
Text3.Enabled = True
Command2.Enabled = True
Command3.Enabled = True
Command6.Enabled = True

DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Descripcion"
DBGrid1.Columns(2).Caption = "Precio"

DBGrid1.Columns(0).Visible = False
DBGrid1.Columns(1).Width = 2500
DBGrid1.Columns(2).Width = 2000

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

End Sub

Private Sub Command2_Click()

If Command2.Caption = "Modificar Precio" Then
    Command2.Caption = "Cancelar"
    
    TextID2.Text = Text2.Text
    
    Text2.Locked = False
    Text2.Enabled = True
    Text2.SetFocus
ElseIf Command2.Caption = "Cancelar" Then
    Command2.Caption = "Modificar Precio"
    Command2.SetFocus
    
    Text2.Text = TextID2.Text
    Text2.Locked = True
    Text2.Enabled = False
End If

End Sub
Private Sub Command3_Click()
    Dim id_menu As Integer
    Dim id_stock As Integer
    Dim cantidad As Double
    Dim precio_unitario As Double
    Dim precio_total As Double
    Dim unidad_medida_seleccionada As Integer
    Dim descripcion_ingrediente As String
    Dim precio_ingrediente As Double
    Dim unidad_medida_ingrediente As Integer
    Dim factor_conversion_ingrediente As Double
    Dim factor_conversion_seleccionado As Double

    If DBCombo1.Text = "Seleccionar Ingrediente" Or DBCombo2.Text = "Unidad de Medida" Or Text3.Text = "" Then
        MsgBox "Complete todos los campos correctamente.", vbExclamation, "Error"
        
        DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
        DataStock.Refresh
        
        DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
        DataUnidadMedida.Refresh
        
        DBCombo1.SetFocus
        Exit Sub
    End If

    ' Capturamos los valores
    id_menu = CInt(TextID.Text)
    cantidad = CDbl(Replace(Text3.Text, ".", ","))
    ' MsgBox "cantidad: " & cantidad
    descripcion_ingrediente = DBCombo1.Text
    If IsNumeric(DBCombo2.BoundText) Then
        unidad_medida_seleccionada = CInt(DBCombo2.BoundText)
    Else
        MsgBox "Seleccione una unidad de medida válida.", vbExclamation, "Unidad Inválida"
        Exit Sub
    End If

    ' Verificar que los campos no estén vacíos y que la cantidad sea mayor que cero
    If descripcion_ingrediente = "" Or unidad_medida_seleccionada = 0 Or cantidad <= 0 Or DBCombo2.Text = "Unidad de Medida" Then
        MsgBox "Complete todos los campos correctamente.", vbExclamation, "Error"
        
        DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
        DataStock.Refresh
        
        DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
        DataUnidadMedida.Refresh
        
        DBCombo1.SetFocus
        Exit Sub
    End If

    ' Buscar el id_stock, precio unitario, y unidad de medida en la tabla stock
    DataStock.RecordSource = "SELECT * FROM stock WHERE descripcion = '" & descripcion_ingrediente & "'"
    DataStock.Refresh

    ' Verifica si hay un registro en el conjunto de datos de stock
    If Not DataStock.Recordset.EOF Then
        ' Asigna los valores de los campos del registro de stock a variables locales
        id_stock = CInt(DataStock.Recordset("id_stock").Value) ' ID del stock
        precio_unitario = CDbl(DataStock.Recordset("precio_unitario").Value) ' Precio unitario del ingrediente
        unidad_medida_ingrediente = CInt(DataStock.Recordset("id_unidad_medida").Value) ' Unidad de medida del ingrediente
    
        ' Buscar el factor de conversión de la unidad de medida del ingrediente
        DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida WHERE id_unidad_medida = " & unidad_medida_ingrediente
        DataUnidadMedida.Refresh
        If Not DataUnidadMedida.Recordset.EOF Then
            factor_conversion_ingrediente = CDbl(DataUnidadMedida.Recordset("factor_conversion").Value) ' Asigna el factor de conversión
        End If
    
        ' Buscar el factor de conversión de la unidad seleccionada
        DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida WHERE id_unidad_medida = " & unidad_medida_seleccionada
        DataUnidadMedida.Refresh
        If Not DataUnidadMedida.Recordset.EOF Then
            factor_conversion_seleccionado = CDbl(DataUnidadMedida.Recordset("factor_conversion").Value) ' Asigna el factor de conversión de la unidad seleccionada
        End If
    
        ' Verificar la compatibilidad entre las unidades de medida
        ' Si la unidad de medida del ingrediente es gramos o kilogramos, no se puede seleccionar una unidad que no sea gramos o kilogramos
        If (unidad_medida_ingrediente = 1 Or unidad_medida_ingrediente = 2) And Not (unidad_medida_seleccionada = 1 Or unidad_medida_seleccionada = 2) Then
            MsgBox "Solo puede seleccionar 'Gramos' o 'Kilogramos' para este ingrediente.", vbExclamation
            
            DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
            DataUnidadMedida.Refresh
            
            DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
            DataStock.Refresh
            Exit Sub ' Sale del procedimiento si las unidades no son compatibles
        ' Si la unidad de medida del ingrediente es litros o mililitros, no se puede seleccionar una unidad que no sea litros o mililitros
        ElseIf (unidad_medida_ingrediente = 3 Or unidad_medida_ingrediente = 4) And Not (unidad_medida_seleccionada = 3 Or unidad_medida_seleccionada = 4) Then
            MsgBox "Solo puede seleccionar 'Litros' o 'Mililitros' para este ingrediente.", vbExclamation
            
            DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
            DataUnidadMedida.Refresh
            
            DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
            DataStock.Refresh
            Exit Sub ' Sale del procedimiento si las unidades no son compatibles
        ' Si la unidad de medida del ingrediente es unidades, no se puede seleccionar otra unidad
        ElseIf unidad_medida_ingrediente = 5 And unidad_medida_seleccionada <> 5 Then
            MsgBox "Solo puede seleccionar 'Unidades' para este ingrediente.", vbExclamation
            
            DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
            DataUnidadMedida.Refresh
            
            DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
            DataStock.Refresh
            Exit Sub ' Sale del procedimiento si las unidades no son compatibles
        End If
        
        ' Muestra los factores de conversión seleccionados para verificación
        ' MsgBox "factor conversion seleccionado: " & factor_conversion_seleccionado
        ' MsgBox "factor conversion ingrediente: " & factor_conversion_ingrediente
        
        ' Convertir la cantidad a la unidad base del ingrediente usando los factores de conversión
        'If factor_conversion_ingrediente > 0 And factor_conversion_seleccionado > 0 Then
        '    cantidad = cantidad * factor_conversion_seleccionado ' Ajusta la cantidad según la conversión
        '    MsgBox "Cantidad: " & cantidad ' Muestra la cantidad ajustada
        'End If
    
        ' Convertir la cantidad a la unidad base del ingrediente usando los factores de conversión
        If factor_conversion_ingrediente > 0 And factor_conversion_seleccionado > 0 Then
            If unidad_medida_ingrediente = unidad_medida_seleccionada Then
                ' Si las unidades son iguales, no se realiza conversión
                ' MsgBox "Las unidades de medida son iguales. La cantidad se guarda sin conversión."
            Else
                ' Si las unidades son diferentes, se realiza la conversión
                cantidad = cantidad * factor_conversion_seleccionado ' Ajusta la cantidad según la conversión
                ' MsgBox "Cantidad después de la conversión: " & cantidad
            End If
        End If
    
        ' Calcula el precio total del ingrediente, multiplicando el precio unitario por la cantidad ajustada
        precio_ingrediente = precio_unitario * cantidad
    
        ' Agregar el ingrediente al menú en la tabla descripcion_menu
        DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu WHERE id_menu = " & id_menu
        DataDescripcionMenu.Refresh
        DataDescripcionMenu.Recordset.AddNew ' Añade una nueva fila a la tabla
        DataDescripcionMenu.Recordset("id_menu").Value = id_menu ' Asigna el ID del menú
        DataDescripcionMenu.Recordset("id_stock").Value = id_stock ' Asigna el ID del stock
        DataDescripcionMenu.Recordset("cantidad").Value = cantidad ' Asigna la cantidad ajustada
        DataDescripcionMenu.Recordset("id_unidad_medida").Value = unidad_medida_seleccionada ' Asigna la unidad de medida seleccionada
        DataDescripcionMenu.Recordset.Update ' Guarda los cambios
    
        ' Actualiza el precio total del menú sumando el precio del ingrediente al precio total actual
        precio_total = CDbl(Text2.Text) + precio_ingrediente
        Text2.Text = CStr(precio_total) ' Muestra el nuevo precio total en el campo de texto
    
        ' Agrega los datos del ingrediente y la unidad a las listas de ingredientes y unidades
        ListaIngrediente.AddItem (DBCombo1.Text)
        ListUnidad.AddItem (DBCombo2.Text)
        ListaCantidad.AddItem (Text3.Text)
    
        ' Limpia los campos de selección y cantidad para el siguiente ingrediente
        DBCombo1.Text = "Seleccionar Ingrediente"
        DBCombo2.Text = "Unid. de Medida"
        Text3.Text = ""
    
        ' Recarga el conjunto de datos de stock, excluyendo las bebidas
        DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
        DataStock.Refresh
        
        ' Recarga el conjunto de datos de unidades de medida
        DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
        DataUnidadMedida.Refresh
    Else
        ' Si no se encuentra el ingrediente en el stock, muestra un mensaje de advertencia
        MsgBox "No se encontró el ingrediente en el stock.", vbExclamation
    End If

End Sub
Private Sub Command4_Click()
' Establecer el Recordset a la tabla descripcion_menu
DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu"
DataDescripcionMenu.Refresh
DataDescripcionMenu.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataDescripcionMenu.Recordset.EOF
    DataDescripcionMenu.Recordset.Delete
    DataDescripcionMenu.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataDescripcionMenu.Refresh
MsgBox "Todos los registros de descripcion_menu han sido eliminados.", vbInformation

End Sub

Private Sub Command5_Click()

' Establecer el Recordset a la tabla menu
DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh
DataMenu.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataMenu.Recordset.EOF
    DataMenu.Recordset.Delete
    DataMenu.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataMenu.Refresh
MsgBox "Todos los registros de menu han sido eliminados.", vbInformation

End Sub

Private Sub Command6_Click()
Dim precio As Double
Dim descripcion As String

DataMenu.RecordSource = "SELECT descripcion, precio FROM menu WHERE id_menu = " & Val(TextID.Text)
DataMenu.Refresh

precio = CDbl(Text2.Text)

' Establecer el cursor en el registro correspondiente
DataMenu.Recordset.Edit  ' Iniciar la edición del registro

' Reemplazar los valores de los campos
DataMenu.Recordset.Fields("precio").Value = precio

' Guardar los cambios en la base de datos
DataMenu.Recordset.Update
DataMenu.Refresh

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu"
DataDescripcionMenu.Refresh

DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
DataStock.Refresh

DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
DataUnidadMedida.Refresh

DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Descripcion"
DBGrid1.Columns(2).Caption = "Precio"

DBGrid1.Columns(0).Visible = False
DBGrid1.Columns(1).Width = 2500
DBGrid1.Columns(2).Width = 2000

Text1.Enabled = True
Text1.Text = ""
DBCombo1.Text = "Seleccionar Ingrediente"
DBCombo1.Enabled = False
DBCombo2.Text = "Unidad de Medida"
DBCombo2.Enabled = False
Text3.Text = ""
Text3.Enabled = False

ListUnidad.Clear
ListaCantidad.Clear
ListaIngrediente.Clear

Text2.Text = "0"

Command2.Caption = "Modificar Precio"
Command2.Enabled = False
Command6.Enabled = False
Command3.Enabled = False

MsgBox "Menu registrado exitosamente.", vbInformation, "Exito"

End Sub

Private Sub Form_Activate()
' Configurar las consultas para cada objeto Data y actualizar la información

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

DataDescripcionMenu.RecordSource = "SELECT * FROM descripcion_menu"
DataDescripcionMenu.Refresh

DataStock.RecordSource = "SELECT * FROM stock WHERE id_categoria IN (SELECT id_categoria FROM categorias WHERE descripcion <> 'Bebidas')"
DataStock.Refresh

DataUnidadMedida.RecordSource = "SELECT * FROM unidades_medida"
DataUnidadMedida.Refresh

DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Descripcion"
DBGrid1.Columns(2).Caption = "Precio"

DBGrid1.Columns(0).Visible = False
DBGrid1.Columns(1).Width = 2500
DBGrid1.Columns(2).Width = 2000

End Sub

Private Sub Form_Load()

DataMenu.DatabaseName = App.Path & "\database.mdb"
DataDescripcionMenu.DatabaseName = App.Path & "\database.mdb"
DataStock.DatabaseName = App.Path & "\database.mdb"
DataUnidadMedida.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Label2_Click()

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Command1.Enabled = True
    Command1.SetFocus
End If

End Sub
