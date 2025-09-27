VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormProveedores 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Proveedores"
   ClientHeight    =   6255
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   15375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6255
   ScaleWidth      =   15375
   Begin VB.TextBox Text5 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   18
      Top             =   4440
      Width           =   4935
   End
   Begin VB.TextBox TextID 
      Height          =   375
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   5040
      Visible         =   0   'False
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
      Left            =   3240
      TabIndex        =   11
      Top             =   5040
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
      Left            =   2640
      TabIndex        =   10
      Top             =   5040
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
      Left            =   2040
      TabIndex        =   9
      Top             =   5040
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
      Left            =   1440
      TabIndex        =   8
      Top             =   5040
      Width           =   495
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Modificar"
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
      TabIndex        =   7
      Top             =   5520
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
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
      Top             =   5520
      Width           =   1575
   End
   Begin VB.TextBox Text1 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   4935
   End
   Begin VB.TextBox Text2 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   4935
   End
   Begin VB.CommandButton Command3 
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
      TabIndex        =   3
      Top             =   5520
      Width           =   1575
   End
   Begin VB.TextBox Text3 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   2
      Top             =   2760
      Width           =   4935
   End
   Begin VB.TextBox Text4 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   1
      Top             =   3600
      Width           =   4935
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "proveedores"
      Top             =   5760
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form5.frx":0000
      Height          =   6015
      Left            =   5160
      OleObjectBlob   =   "Form5.frx":0014
      TabIndex        =   0
      Top             =   120
      Width           =   10095
   End
   Begin VB.Label Label5 
      BackColor       =   &H0080C0FF&
      Caption         =   "Direccion:"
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
      Top             =   4200
      Width           =   4935
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Proveedores"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   17
      Top             =   120
      Width           =   4935
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "CUIT:"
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
      TabIndex        =   16
      Top             =   840
      Width           =   4935
   End
   Begin VB.Label Label2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Nombre de Proveedor:"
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
      TabIndex        =   15
      Top             =   1680
      Width           =   4935
   End
   Begin VB.Label Label3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Numero de Telefono:"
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
      Top             =   2520
      Width           =   4935
   End
   Begin VB.Label Label4 
      BackColor       =   &H0080C0FF&
      Caption         =   "Correo Electronico:"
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
      TabIndex        =   13
      Top             =   3360
      Width           =   4935
   End
End
Attribute VB_Name = "FormProveedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not Data1.Recordset.EOF And Not Data1.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID.Text = Data1.Recordset.Fields("id_proveedor").Value  ' ID del registro
        Text1.Text = Data1.Recordset.Fields("cuit").Value  ' CUIT
        Text2.Text = Data1.Recordset.Fields("proveedor").Value  ' Proveedor
        Text3.Text = Data1.Recordset.Fields("telefono").Value  ' Telefono
        Text4.Text = Data1.Recordset.Fields("correo").Value  ' Correo
        Text5.Text = Data1.Recordset.Fields("direccion").Value  ' Correo
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID.Text = ""
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
    End If
End Sub

Private Sub Command1_Click()
Dim cuit As String
Dim proveedor As String
Dim telefono As String
Dim correo As String
Dim direccion As String

If Command1.Caption = "Nuevo" Then
    Text1.Enabled = True
    Text1.SetFocus
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    
    Command1.Caption = "Cancelar"
    Command2.Enabled = False
    Command3.Enabled = False
ElseIf Command1.Caption = "Cancelar" Then
    Command1.Caption = "Nuevo"
    Command2.Enabled = True
    Command3.Enabled = True
    
    Text1.Text = ""
    Text1.Enabled = False
    Text2.Text = ""
    Text2.Enabled = False
    Text3.Enabled = False
    Text3.Text = ""
    Text4.Enabled = False
    Text4.Text = ""
    Text5.Enabled = False
    Text5.Text = ""
ElseIf Command1.Caption = "Registrar" Then
    ' Captura de datos de los TextBox
    cuit = Text1.Text
    proveedor = Text2.Text
    telefono = Text3.Text
    correo = Text4.Text
    direccion = Text5.Text
    
    ' Verificar que los cinco campos no estén vacíos
    If Trim(cuit) = "" Or Trim(proveedor) = "" Or Trim(telefono) = "" Or Trim(correo) = "" Or Trim(direccion) = "" Then
        MsgBox "Completa todos los campos.", vbExclamation
        Exit Sub
    End If

    ' Verificar duplicado por CUIT o nombre
    Data1.RecordSource = "SELECT * FROM proveedores WHERE cuit = '" & cuit & "' OR proveedor = '" & proveedor & "'"
    Data1.Refresh

    If Not Data1.Recordset.EOF Then
        MsgBox "Ya existe un proveedor con ese CUIT o nombre.", vbExclamation, "Duplicado"
        
        ' Cambiar nombres de las columnas
        DBGrid1.Columns(0).Caption = "ID"
        DBGrid1.Columns(1).Caption = "Proveedor"
        DBGrid1.Columns(2).Caption = "Telefono"
        DBGrid1.Columns(3).Caption = "Correo"
        DBGrid1.Columns(4).Caption = "Direccion"
        DBGrid1.Columns(5).Caption = "CUIT"
        
        DBGrid1.Columns(0).Width = 500
        DBGrid1.Columns(1).Width = 2000
        DBGrid1.Columns(2).Width = 2000
        DBGrid1.Columns(3).Width = 2000
        DBGrid1.Columns(4).Width = 2000
        DBGrid1.Columns(5).Width = 2000
        Exit Sub
    End If

    ' Agregar el nuevo ingrediente a la tabla
    Data1.Recordset.AddNew ' Comienza un nuevo registro
    Data1.Recordset.Fields("cuit").Value = cuit ' Asigna el cuit
    Data1.Recordset.Fields("proveedor").Value = proveedor ' Asigna el nombre
    Data1.Recordset.Fields("telefono").Value = telefono ' Asigna el telefono
    Data1.Recordset.Fields("correo").Value = correo ' Asigna el correo
    Data1.Recordset.Fields("direccion").Value = direccion ' Asigna la direccion
    Data1.Recordset.Update ' Guarda el nuevo registro
    
    ' Actualizar la grilla
    Data1.Refresh ' Refresca el Data1 para mostrar el nuevo registro en DBGrid1
    
    ' Limpiar los TextBox después de guardar
    Text1.Text = ""
    Text1.Enabled = False
    Text2.Text = ""
    Text2.Enabled = False
    Text3.Enabled = False
    Text3.Text = ""
    Text4.Enabled = False
    Text4.Text = ""
    Text5.Enabled = False
    Text5.Text = ""
    
    Command1.Caption = "Nuevo"
    Command2.Enabled = True
    Command3.Enabled = True
    
    MsgBox "Proveedor registrado exitosamente.", vbInformation, "Exito"
    
    Data1.RecordSource = "SELECT * FROM proveedores"
    Data1.Refresh
    
    ' Cambiar nombres de las columnas
    DBGrid1.Columns(0).Caption = "ID"
    DBGrid1.Columns(1).Caption = "Proveedor"
    DBGrid1.Columns(2).Caption = "Telefono"
    DBGrid1.Columns(3).Caption = "Correo"
    DBGrid1.Columns(4).Caption = "Direccion"
    DBGrid1.Columns(5).Caption = "CUIT"
    
    DBGrid1.Columns(0).Width = 500
    DBGrid1.Columns(1).Width = 2000
    DBGrid1.Columns(2).Width = 2000
    DBGrid1.Columns(3).Width = 2000
    DBGrid1.Columns(4).Width = 2000
    DBGrid1.Columns(5).Width = 2000
End If

End Sub

Private Sub Command2_Click()
If Command2.Caption = "Modificar" Then
    ' Cambiar el texto del botón y habilitar los TextBox
    Command2.Caption = "Guardar Cambios"

    Command1.Enabled = False
    Command3.Enabled = False

    Text1.Enabled = True
    Text2.Enabled = True
    Text3.Enabled = True
    Text4.Enabled = True
    Text5.Enabled = True
Else
    ' Preguntar al usuario si desea guardar los cambios
    Dim respuesta As Integer
    respuesta = MsgBox("¿Deseas guardar los cambios?", vbYesNo + vbQuestion, "Guardar Cambios")

    If respuesta = vbYes Then
        ' Guardar cambios en la base de datos
        If Not Data1.Recordset.EOF Then
            ' Establecer el cursor en el registro correspondiente
            Data1.Recordset.Edit  ' Iniciar la edición del registro

            ' Reemplazar los valores de los campos
            Data1.Recordset.Fields("cuit").Value = Text1.Text
            Data1.Recordset.Fields("proveedor").Value = Text2.Text
            Data1.Recordset.Fields("telefono").Value = Text3.Text
            Data1.Recordset.Fields("correo").Value = Text4.Text
            Data1.Recordset.Fields("direccion").Value = Text5.Text
            
            ' Guardar los cambios en la base de datos
            Data1.Recordset.Update
            Data1.Refresh
            
            ' Restablecer el texto del botón y deshabilitar los TextBox
            Command2.Caption = "Modificar"
            Command1.Enabled = True
            Command3.Enabled = True
            Text1.Enabled = False
            Text2.Enabled = False
            Text3.Enabled = False
            Text4.Enabled = False
            Text5.Enabled = False
            
            ' Opcional: Recargar los datos para reflejar los cambios
            CargarDatos
        End If
    Else
        Data1.Refresh
        Data1.Recordset.MoveFirst
        
        Command2.Caption = "Modificar"
        Command1.Enabled = True
        Command3.Enabled = True
        
        Text1.Enabled = False
        Text2.Enabled = False
        Text3.Enabled = False
        Text4.Enabled = False
        Text5.Enabled = False
    End If
End If

End Sub

Private Sub Command3_Click()
Dim respuesta As Integer

' Preguntar al usuario si realmente desea eliminar el registro
respuesta = MsgBox("¿Estás seguro de que deseas eliminar este registro?", vbYesNo + vbQuestion, "Confirmar Eliminación")

If respuesta = vbYes Then
    ' Si el usuario eligió "Sí", proceder a eliminar el registro
    If Not Data1.Recordset.EOF Then
        Data1.Recordset.Delete ' Eliminar el registro actual
        Data1.Recordset.MoveLast
        
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
    End If
End If

End Sub

Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveFirst
    CargarDatos
End If

End Sub

Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (Data1.Recordset.BOF And Data1.Recordset.EOF) Then
    Data1.Recordset.MoveLast
    CargarDatos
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
    CargarDatos
End If

CargarDatos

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
    CargarDatos
End If

End Sub

Private Sub Form_Activate()

Data1.RecordSource = "SELECT * FROM proveedores"
Data1.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Proveedor"
DBGrid1.Columns(2).Caption = "Telefono"
DBGrid1.Columns(3).Caption = "Correo"
DBGrid1.Columns(4).Caption = "Direccion"
DBGrid1.Columns(5).Caption = "CUIT"

DBGrid1.Columns(0).Width = 500
DBGrid1.Columns(1).Width = 2000
DBGrid1.Columns(2).Width = 2000
DBGrid1.Columns(3).Width = 2000
DBGrid1.Columns(4).Width = 2000
DBGrid1.Columns(5).Width = 2000

End Sub

Private Sub Form_Load()

Data1.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Text2.Enabled = True
    Text2.SetFocus
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text2.Text <> Empty Then
    Text3.Enabled = True
    Text3.SetFocus
End If

End Sub
Private Sub Text3_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text3.Text <> Empty Then
    Text4.Enabled = True
    Text4.SetFocus
End If

End Sub
Private Sub Text4_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text4.Text <> Empty Then
    Text5.Enabled = True
    Text5.SetFocus
End If

End Sub
Private Sub Text5_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text5.Text <> Empty Then
    Command1.Enabled = True
    Command1.Caption = "Registrar"
    Command1.SetFocus
End If

End Sub
