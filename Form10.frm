VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormCombos 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Combos"
   ClientHeight    =   6105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   12615
   Begin VB.Frame Frame2 
      Caption         =   "Menus y Bebidas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5415
      Left            =   120
      TabIndex        =   12
      Top             =   6120
      Visible         =   0   'False
      Width           =   12375
      Begin VB.Data DataMenu 
         Caption         =   "DataMenu"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   11160
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   240
         Visible         =   0   'False
         Width           =   1140
      End
      Begin MSDBGrid.DBGrid DBGrid3 
         Bindings        =   "Form10.frx":0000
         Height          =   4095
         Left            =   120
         OleObjectBlob   =   "Form10.frx":0017
         TabIndex        =   13
         Top             =   600
         Width           =   12135
      End
      Begin VB.OptionButton Option2 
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
         Left            =   1080
         TabIndex        =   17
         Top             =   240
         Width           =   1575
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Menus"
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
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.CommandButton Command10 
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
         Left            =   10680
         TabIndex        =   15
         Top             =   4800
         Width           =   1575
      End
      Begin VB.CommandButton Command9 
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
         Left            =   9000
         TabIndex        =   14
         Top             =   4800
         Width           =   1575
      End
   End
   Begin VB.Data DataCombo 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   11280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   5640
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid4 
      Bindings        =   "Form10.frx":09EA
      Height          =   5415
      Left            =   4680
      OleObjectBlob   =   "Form10.frx":0A02
      TabIndex        =   33
      Top             =   600
      Width           =   7815
   End
   Begin VB.Data DataC_Combo 
      Caption         =   "DataC_Combo"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   11280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   720
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form10.frx":13C5
      Height          =   5415
      Left            =   4680
      OleObjectBlob   =   "Form10.frx":13DF
      TabIndex        =   10
      Top             =   600
      Width           =   7815
   End
   Begin MSDBGrid.DBGrid DBGrid2 
      Bindings        =   "Form10.frx":1DA2
      Height          =   735
      Left            =   4680
      OleObjectBlob   =   "Form10.frx":1DC1
      TabIndex        =   11
      Top             =   4080
      Visible         =   0   'False
      Width           =   7815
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
      Left            =   1200
      TabIndex        =   32
      Top             =   4920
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
      Left            =   1800
      TabIndex        =   31
      Top             =   4920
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
      Left            =   2400
      TabIndex        =   30
      Top             =   4920
      Width           =   495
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
      Left            =   3000
      TabIndex        =   29
      Top             =   4920
      Width           =   495
   End
   Begin VB.CommandButton Command12 
      Caption         =   "X Combo"
      Height          =   375
      Left            =   11640
      TabIndex        =   20
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton Command11 
      Caption         =   "X Detalle"
      Height          =   375
      Left            =   10680
      TabIndex        =   19
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Data DataDetalleCombo 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   11280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   3480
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
      Height          =   495
      Left            =   2400
      TabIndex        =   9
      Top             =   1440
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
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
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   2175
   End
   Begin VB.CommandButton Command7 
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
      Left            =   2400
      TabIndex        =   7
      Top             =   5400
      Width           =   2175
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Nuevo"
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
      TabIndex        =   6
      Top             =   5400
      Width           =   2175
   End
   Begin VB.TextBox TextID 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox TextTotal 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   120
      TabIndex        =   3
      Text            =   "0"
      Top             =   4200
      Width           =   4455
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
      TabIndex        =   2
      Top             =   960
      Width           =   4455
   End
   Begin VB.TextBox Text3 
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
      Left            =   3960
      Locked          =   -1  'True
      TabIndex        =   18
      Text            =   "0"
      Top             =   2280
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Productos"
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
      Height          =   1695
      Left            =   120
      TabIndex        =   21
      Top             =   2040
      Width           =   4455
      Begin VB.CommandButton Command3 
         Caption         =   "Agregar"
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
         Left            =   120
         TabIndex        =   27
         Top             =   1080
         Width           =   2055
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Finalizar"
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
         Left            =   2280
         TabIndex        =   26
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox TextID_Menu 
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
         TabIndex        =   25
         Top             =   1200
         Visible         =   0   'False
         Width           =   495
      End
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
         Height          =   375
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   600
         Width           =   3615
      End
      Begin VB.CommandButton Command8 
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
         Left            =   3840
         TabIndex        =   23
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox TextID_Stock 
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
         Left            =   3840
         TabIndex        =   22
         Top             =   1200
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label3 
         BackColor       =   &H0080C0FF&
         Caption         =   "Menus y Bebidas:"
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
         TabIndex        =   28
         Top             =   360
         Width           =   4215
      End
   End
   Begin VB.Label Label2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Precio:"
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
      TabIndex        =   5
      Top             =   3960
      Width           =   4455
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Descripcion del Combo:"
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
      TabIndex        =   1
      Top             =   720
      Width           =   4455
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Combos"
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
      Width           =   12375
   End
End
Attribute VB_Name = "FormCombos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

Text1.Text = ""
Text1.Enabled = True
Text1.SetFocus

Text2.Text = ""

End Sub
Private Sub Command10_Click()

' Verificar si Option1 (Menu) está seleccionado
If Option1.Value = True Then
    TextID_Stock.Text = ""
    
    If DataMenu.Recordset.Fields.Count > 0 Then
        If DataMenu.Recordset.Fields("id_menu").Name = "id_menu" Then
            TextID_Menu.Text = DataMenu.Recordset("id_menu").Value
            Text2.Text = DataMenu.Recordset("descripcion").Value
            Text3.Text = DataMenu.Recordset("precio").Value
        Else
            MsgBox "No se pudo cargar el menú. Asegurate de haber seleccionado correctamente.", vbExclamation
            Exit Sub
        End If
    End If

ElseIf Option2.Value = True Then
    TextID_Menu.Text = ""

    If DataMenu.Recordset.Fields.Count > 0 Then
        If DataMenu.Recordset.Fields("id_stock").Name = "id_stock" Then
            TextID_Stock.Text = DataMenu.Recordset("id_stock").Value
            Text2.Text = DataMenu.Recordset("descripcion").Value
            Text3.Text = DataMenu.Recordset("precio_unitario").Value
        Else
            MsgBox "No se pudo cargar la bebida. Asegurate de haber seleccionado correctamente.", vbExclamation
            Exit Sub
        End If
    End If
End If

Frame2.Visible = False
Frame2.Top = 6720
Command3.SetFocus

End Sub

Private Sub Command11_Click()

' Establecer el Recordset a la tabla descripcion_menu
DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo"
DataDetalleCombo.Refresh
DataDetalleCombo.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataDetalleCombo.Recordset.EOF
    DataDetalleCombo.Recordset.Delete
    DataDetalleCombo.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataDetalleCombo.Refresh
MsgBox "Todos los registros de detalle_combo han sido eliminados.", vbInformation

End Sub

Private Sub Command12_Click()

' Establecer el Recordset a la tabla menu
DataCombo.RecordSource = "SELECT * FROM combos"
DataCombo.Refresh
DataCombo.Recordset.MoveFirst

' Borrar todos los registros
Do Until DataCombo.Recordset.EOF
    DataCombo.Recordset.Delete
    DataCombo.Recordset.MoveNext
Loop

' Actualizar el RecordSource para reflejar los cambios
DataCombo.Refresh
MsgBox "Todos los registros de combos han sido eliminados.", vbInformation

End Sub

Private Sub Command2_Click()

' Verificar que los campos no estén vacíos
If Text1.Text = Empty Then
    MsgBox "Ingresa una descripción válida", vbExclamation
    Exit Sub
End If

' Agregar el nuevo combo a la tabla
DataCombo.Recordset.AddNew ' Comienza un nuevo registro
DataCombo.Recordset.Fields("descripcion").Value = Text1.Text ' Asignar descripción
DataCombo.Recordset.Fields("precio").Value = CDbl(Text3.Text) ' Asignar precio
DataCombo.Recordset.Update ' Guarda el nuevo registro

' Moverse al último registro agregado para capturar el id_menu
DataCombo.Recordset.MoveLast ' Mueve al último registroTextID.Text = Data1.Recordset.Fields("id_menu").Value  ' Muestra el ID del último registro agregado
TextID = DataCombo.Recordset.Fields("id_combo").Value

Text1.Enabled = False
Command1.Enabled = False
Command2.Enabled = False
Frame1.Enabled = True
Command8.SetFocus

End Sub
Private Sub Command3_Click()
    Dim precioActual As Double
    Dim precioTotal As Double

    ' Leer el precio actual y el total acumulado
    precioActual = Val(Text3.Text) ' Precio del menú o bebida seleccionado
    precioTotal = Val(TextTotal.Text) ' Total acumulado previamente (TextTotal es un nuevo campo auxiliar)

    ' Verificar que se haya seleccionado un menú o bebida
    If TextID_Menu.Text = "" And TextID_Stock.Text = "" Then
        MsgBox "Selecciona un menú o una bebida antes de continuar.", vbExclamation
        Exit Sub
    End If

    ' Moverse al último registro para agregar uno nuevo
    DataDetalleCombo.Recordset.AddNew
    DataDetalleCombo.Recordset.Fields("id_combo") = Val(TextID.Text)

    ' Verificar si se seleccionó un menú
    If TextID_Menu.Text <> "" And TextID_Stock.Text = "" Then
        DataDetalleCombo.Recordset.Fields("id_menu") = Val(TextID_Menu.Text)
        DataDetalleCombo.Recordset.Fields("id_stock") = Null

    ' Verificar si se seleccionó una bebida
    ElseIf TextID_Stock.Text <> "" And TextID_Menu.Text = "" Then
        DataDetalleCombo.Recordset.Fields("id_menu") = Null
        DataDetalleCombo.Recordset.Fields("id_stock") = Val(TextID_Stock.Text)

    Else
        MsgBox "Solo puedes agregar un menú o una bebida a la vez.", vbExclamation
        DataDetalleCombo.Recordset.CancelUpdate
        Exit Sub
    End If

    ' Guardar el nuevo registro
    DataDetalleCombo.Recordset.Update
    DataDetalleCombo.Refresh

    ' Acumular el precio
    precioTotal = precioTotal + precioActual

    ' Actualizar campos
    TextTotal.Text = Format(precioTotal, "0.00") ' Campo auxiliar para el total acumulado

    ' Limpiar campos para el siguiente registro
    TextID_Menu.Text = ""
    TextID_Stock.Text = ""
    Text2.Text = ""
    Text3.Text = "0"
    
    Command4.SetFocus
End Sub
Private Sub Command4_Click()

Frame1.Enabled = False
Text3.Text = "0"
TextTotal.Enabled = True
TextTotal.SetFocus

Command5.Enabled = True
Command5.Caption = "Registrar"

End Sub

Private Sub Command5_Click()

If Command5.Caption = "Nuevo" Then
    Text1.Enabled = True
    Text1.Text = ""
    TextTotal.Text = "0"
    Text1.SetFocus
    
    Command1.Enabled = True
    Command2.Enabled = True
    Command5.Enabled = False
    Command7.Enabled = False
    
    CommandNext.Enabled = False
    CommandPrevious.Enabled = False
    CommandFirst.Enabled = False
    CommandLast.Enabled = False
ElseIf Command5.Caption = "Registrar" Then
    Dim precio As Double
    Dim descripcion As String
    
    DataCombo.RecordSource = "SELECT * FROM combos WHERE id_combo = " & Val(TextID.Text)
    DataCombo.Refresh
    
    precio = CDbl(TextTotal.Text)
    
    ' Establecer el cursor en el registro correspondiente
    DataCombo.Recordset.Edit  ' Iniciar la edición del registro
    
    ' Reemplazar los valores de los campos
    DataCombo.Recordset.Fields("precio").Value = precio
    
    ' Guardar los cambios en la base de datos
    DataCombo.Recordset.Update
    DataCombo.Refresh
    
    Command5.Caption = "Nuevo"
    Command7.Enabled = True
    
    CommandNext.Enabled = True
    CommandPrevious.Enabled = True
    CommandFirst.Enabled = True
    CommandLast.Enabled = True
    
    Text1.Text = ""
    Command1.Enabled = False
    Command2.Enabled = False
    Text1.Enabled = False
    TextTotal.Enabled = False
    TextTotal.Text = "0"
    
    Frame1.Enabled = False
    
    DataCombo.RecordSource = "SELECT * FROM combos"
    DataCombo.Refresh
    
    DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo"
    DataDetalleCombo.Refresh
    
    DataMenu.RecordSource = "SELECT * FROM menu"
    DataMenu.Refresh
    
    MsgBox "Combo registrado exitosamente.", vbInformation, "Exito"
        
    ' Cambiar nombres de las columnas
    DBGrid4.Columns(0).Caption = "ID"
    DBGrid4.Columns(1).Caption = "Descripcion"
    DBGrid4.Columns(2).Caption = "Precio"
    
    DBGrid4.Columns(0).Width = 500
    DBGrid4.Columns(1).Width = 4000
    DBGrid4.Columns(2).Width = 2000
End If
    
End Sub
Private Sub Command7_Click()
    Dim respuesta As Integer
    Dim idCombo As Long
    
    ' Confirmar eliminación
    respuesta = MsgBox("¿Estás seguro de que deseas eliminar este combo?", vbYesNo + vbQuestion, "Confirmar Eliminación")
    
    If respuesta = vbYes Then
        ' Verificar que hay un registro seleccionado en DataCombo
        If Not DataCombo.Recordset.EOF And Not DataCombo.Recordset.BOF Then
            idCombo = DataCombo.Recordset.Fields("id_combo").Value
            
            ' Configurar DataDetalleCombo para buscar registros relacionados
            DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo WHERE id_combo = " & idCombo
            DataDetalleCombo.Refresh
            
            ' Verificar si hay registros en detalle_combo (sin usar RecordCount)
            On Error Resume Next ' Evitar error si no hay registros
            DataDetalleCombo.Recordset.MoveFirst
            If Err.Number = 0 Then ' Si no hay error, hay registros
                ' Eliminar todos los registros de detalle_combo
                Do Until DataDetalleCombo.Recordset.EOF
                    DataDetalleCombo.Recordset.Delete
                    DataDetalleCombo.Recordset.MoveNext
                Loop
            End If
            On Error GoTo 0 ' Restaurar manejo de errores
            
            ' Eliminar el registro principal del combo
            DataCombo.Recordset.Delete
            
            ' Refrescar los Data
            DataCombo.RecordSource = "SELECT * FROM combos"
            DataCombo.Refresh
            
            DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo"
            DataDetalleCombo.Refresh
            
            DataMenu.RecordSource = "SELECT * FROM menu"
            DataMenu.Refresh
            
            ' Limpiar campos
            Text1.Text = ""
            TextTotal.Text = ""
            
            ' Ajustar columnas del DBGrid4
            DBGrid4.Columns(0).Caption = "ID"
            DBGrid4.Columns(1).Caption = "Descripcion"
            DBGrid4.Columns(2).Caption = "Precio"
            
            DBGrid4.Columns(0).Width = 500
            DBGrid4.Columns(1).Width = 4000
            DBGrid4.Columns(2).Width = 2000
            
            MsgBox "Combo eliminado exitosamente.", vbInformation, "Éxito"
        Else
            MsgBox "No hay ningún registro seleccionado.", vbExclamation, "Error"
        End If
    End If
End Sub

Private Sub Command8_Click()

Frame2.Visible = True
Frame2.Top = 600

End Sub

Private Sub Command9_Click()

Option1.Value = True
Option2.Value = False
Frame2.Visible = False
Frame2.Top = 6720

End Sub
Private Sub Form_Activate()

DataC_Combo.RecordSource = "SELECT * FROM c_combos"
DataC_Combo.Refresh

DataCombo.RecordSource = "SELECT * FROM combos"
DataCombo.Refresh

DataDetalleCombo.RecordSource = "SELECT * FROM detalle_combo"
DataDetalleCombo.Refresh

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

' Cambiar nombres de las columnas
DBGrid4.Columns(0).Caption = "ID"
DBGrid4.Columns(1).Caption = "Descripcion"
DBGrid4.Columns(2).Caption = "Precio"

DBGrid4.Columns(0).Width = 500
DBGrid4.Columns(1).Width = 4000
DBGrid4.Columns(2).Width = 2000

End Sub

Private Sub Form_Load()

DataC_Combo.DatabaseName = App.Path & "\database.mdb"
DataCombo.DatabaseName = App.Path & "\database.mdb"
DataDetalleCombo.DatabaseName = App.Path & "\database.mdb"
DataMenu.DatabaseName = App.Path & "\database.mdb"

End Sub
Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataCombo.Recordset.BOF And DataCombo.Recordset.EOF) Then
    DataCombo.Recordset.MoveFirst
    
    Text1.Text = DataCombo.Recordset.Fields("descripcion").Value
    TextTotal.Text = DataCombo.Recordset.Fields("precio").Value
End If

End Sub

Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataCombo.Recordset.BOF And DataCombo.Recordset.EOF) Then
    DataCombo.Recordset.MoveLast

    Text1.Text = DataCombo.Recordset.Fields("descripcion").Value
    TextTotal.Text = DataCombo.Recordset.Fields("precio").Value
End If

End Sub

Private Sub CommandNext_Click()

' Moverse al siguiente registro
If Not (DataCombo.Recordset.BOF And DataCombo.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not DataCombo.Recordset.EOF Then
        DataCombo.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If DataCombo.Recordset.EOF Then
        DataCombo.Recordset.MoveFirst
        Text1.Text = DataCombo.Recordset.Fields("descripcion").Value
        TextTotal.Text = DataCombo.Recordset.Fields("precio").Value
    End If
    Text1.Text = DataCombo.Recordset.Fields("descripcion").Value
    TextTotal.Text = DataCombo.Recordset.Fields("precio").Value
End If

End Sub

Private Sub CommandPrevious_Click()

' Verifica si el Recordset está vacío antes de retroceder
If Not (DataCombo.Recordset.BOF And DataCombo.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not DataCombo.Recordset.BOF Then
        DataCombo.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If DataCombo.Recordset.BOF Then
        DataCombo.Recordset.MoveLast
    End If
    Text1.Text = DataCombo.Recordset.Fields("descripcion").Value
    TextTotal.Text = DataCombo.Recordset.Fields("precio").Value
End If

End Sub

Private Sub Option1_Click()

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

End Sub

Private Sub Option2_Click()

DataMenu.RecordSource = "SELECT stock.* " & _
                          "FROM stock INNER JOIN categorias " & _
                          "ON stock.id_categoria = categorias.id_categoria " & _
                          "WHERE categorias.categoria='Bebidas' OR categorias.categoria='Bebida'"
DataMenu.Refresh

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Command2.Enabled = True
    Command2.SetFocus
End If

End Sub

Private Sub TextTotal_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And IsNumeric(Text3.Text) Then
    Command5.Enabled = True
    Command5.Caption = "Registrar"
    Command5.SetFocus
End If

End Sub
