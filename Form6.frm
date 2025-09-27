VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormCategorias 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Categorias"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   11655
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   10320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   2400
      Visible         =   0   'False
      Width           =   1140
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
      Left            =   3960
      TabIndex        =   8
      Top             =   2160
      Width           =   1815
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
      TabIndex        =   7
      Top             =   1080
      Width           =   5655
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
      Top             =   2160
      Width           =   1815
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
      Left            =   2040
      TabIndex        =   5
      Top             =   2160
      Width           =   1815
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
      Left            =   1800
      TabIndex        =   4
      Top             =   1680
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
      Left            =   2400
      TabIndex        =   3
      Top             =   1680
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
      Left            =   3000
      TabIndex        =   2
      Top             =   1680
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
      Left            =   3600
      TabIndex        =   1
      Top             =   1680
      Width           =   495
   End
   Begin VB.TextBox TextID 
      Height          =   375
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form6.frx":0000
      Height          =   2655
      Left            =   5880
      OleObjectBlob   =   "Form6.frx":0014
      TabIndex        =   9
      Top             =   120
      Width           =   5655
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Descripcion de Categoria:"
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
      TabIndex        =   11
      Top             =   840
      Width           =   5655
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Categorias"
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
      TabIndex        =   10
      Top             =   120
      Width           =   5655
   End
End
Attribute VB_Name = "FormCategorias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not Data1.Recordset.EOF And Not Data1.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID.Text = Data1.Recordset.Fields("id_categoria").Value  ' ID del registro
        Text1.Text = Data1.Recordset.Fields("categoria").Value  ' CUIT
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID.Text = ""
        Text1.Text = ""
    End If
End Sub

Private Sub Command1_Click()
Dim categoria As String

If Command1.Caption = "Nuevo" Then
    Text1.Enabled = True
    Text1.Text = ""
    Text1.SetFocus
    
    Command1.Caption = "Cancelar"
    Command2.Enabled = False
    Command3.Enabled = False
ElseIf Command1.Caption = "Cancelar" Then
    Command1.Caption = "Nuevo"
    Command2.Enabled = True
    Command3.Enabled = True
    
    Text1.Text = ""
    Text1.Enabled = False
ElseIf Command1.Caption = "Registrar" Then
    ' Captura de datos de los TextBox
    categoria = Text1.Text
    
    ' Verificar que los cinco campos no estén vacíos
    If Trim(categoria) = "" Then
        MsgBox "Completa el campo.", vbExclamation
        Exit Sub
    End If
    
    ' Verificar si ya existe esa categoría usando el mismo Data1
    Data1.RecordSource = "SELECT * FROM categorias WHERE categoria = '" & categoria & "'"
    Data1.Refresh

    If Not Data1.Recordset.EOF Then
        MsgBox "Ya existe una categoría con ese nombre.", vbExclamation, "Duplicado"
        Exit Sub
    End If
    
    ' Agregar el nuevo ingrediente a la tabla
    Data1.Recordset.AddNew ' Comienza un nuevo registro
    Data1.Recordset.Fields("categoria").Value = categoria ' Asigna la categoria
    Data1.Recordset.Update ' Guarda el nuevo registro
    
    ' Actualizar la grilla
    Data1.Refresh ' Refresca el Data1 para mostrar el nuevo registro en DBGrid1
    
    ' Limpiar los TextBox después de guardar
    Text1.Text = ""
    Text1.Enabled = False
    
    Command1.Caption = "Nuevo"
    Command2.Enabled = True
    Command3.Enabled = True
    
    Data1.RecordSource = "SELECT * FROM categorias"
    Data1.Refresh
    
    MsgBox "Categoria registrada exitosamente.", vbInformation, "Exito"
End If

End Sub

Private Sub Command2_Click()

If Command2.Caption = "Modificar" Then
    ' Cambiar el texto del botón y habilitar los TextBox
    Command2.Caption = "Guardar Cambios"

    Command1.Enabled = False
    Command3.Enabled = False

    Text1.Enabled = True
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
            Data1.Recordset.Fields("categoria").Value = Text1.Text
            
            ' Guardar los cambios en la base de datos
            Data1.Recordset.Update
            Data1.Refresh
            
            ' Restablecer el texto del botón y deshabilitar los TextBox
            Command2.Caption = "Modificar"
            Command1.Enabled = True
            Command3.Enabled = True
            Text1.Enabled = False
            
            ' Recargar los datos para reflejar los cambios
            CargarDatos
        End If
    Else
        Data1.Refresh
        Data1.Recordset.MoveFirst
        
        Command2.Caption = "Modificar"
        Command1.Enabled = True
        Command3.Enabled = True
        
        Text1.Enabled = False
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

Data1.RecordSource = "SELECT * FROM categorias"
Data1.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Categoria"

DBGrid1.Columns(0).Width = 500
DBGrid1.Columns(1).Width = 4000

End Sub

Private Sub Form_Load()

Data1.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Command1.Enabled = True
    Command1.Caption = "Registrar"
    Command1.SetFocus
End If

End Sub
