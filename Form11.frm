VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormUsuarios 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Usuarios"
   ClientHeight    =   4575
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4575
   ScaleWidth      =   12615
   Begin VB.ComboBox Combo1 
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
      Height          =   390
      ItemData        =   "Form11.frx":0000
      Left            =   120
      List            =   "Form11.frx":000A
      TabIndex        =   15
      Text            =   "Seleccionar Rol"
      Top             =   2880
      Width           =   5655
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
      TabIndex        =   12
      Top             =   1920
      Width           =   5655
   End
   Begin VB.TextBox TextID 
      Height          =   375
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   8
      Top             =   3360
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
      Left            =   3600
      TabIndex        =   7
      Top             =   3360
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
      TabIndex        =   6
      Top             =   3360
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
      TabIndex        =   5
      Top             =   3360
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
      Left            =   1800
      TabIndex        =   4
      Top             =   3360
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
      Left            =   2040
      TabIndex        =   3
      Top             =   3840
      Width           =   1815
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
      TabIndex        =   2
      Top             =   3840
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
      TabIndex        =   1
      Top             =   1080
      Width           =   5655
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
      TabIndex        =   0
      Top             =   3840
      Width           =   1815
   End
   Begin VB.Data DataUsuarios 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\Documents and Settings\WinXP\Escritorio\Programacion 2\Proyecto Final\database.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   11280
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   4080
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form11.frx":0027
      Height          =   4335
      Left            =   5880
      OleObjectBlob   =   "Form11.frx":0042
      TabIndex        =   9
      Top             =   120
      Width           =   6615
   End
   Begin VB.Label Label3 
      BackColor       =   &H0080C0FF&
      Caption         =   "Rol:"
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
      Width           =   5655
   End
   Begin VB.Label Label2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Contraseña:"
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
      Top             =   1680
      Width           =   5655
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Gestion de Usuarios"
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
      TabIndex        =   11
      Top             =   120
      Width           =   5655
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Nombre de Usuario:"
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
      TabIndex        =   10
      Top             =   840
      Width           =   5655
   End
End
Attribute VB_Name = "FormUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not DataUsuarios.Recordset.EOF And Not DataUsuarios.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID.Text = DataUsuarios.Recordset.Fields("id_usuario").Value  ' ID del registro
        Text1.Text = DataUsuarios.Recordset.Fields("usuario").Value  ' USUARIO
        Text2.Text = DataUsuarios.Recordset.Fields("contrasena").Value  ' CONTRASEÑA
        Combo1.Text = DataUsuarios.Recordset.Fields("rol").Value  ' ROL
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID.Text = ""
        Text1.Text = ""
        Text2.Text = ""
        Combo1.Text = ""
    End If
End Sub

Private Sub Combo1_Change()

If KeyAscii = 13 And Combo1.Text <> Empty Or Combo1.Text <> "Seleccionar Rol" Then
    Command1.Enabled = True
    Command1.Caption = "Registrar"
    Command1.SetFocus
End If

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Combo1.Text <> Empty Or Combo1.Text <> "Seleccionar Rol" Then
    Command1.Enabled = True
    Command1.Caption = "Registrar"
    Command1.SetFocus
End If

End Sub

Private Sub Command1_Click()
Dim usuario As String
Dim contrasena As String
Dim rol As String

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
    Text2.Text = ""
    Combo1.Text = "Seleccionar Rol"
    Text1.Enabled = False
    Text2.Enabled = False
    Combo1.Enabled = False
ElseIf Command1.Caption = "Registrar" Then
    ' Captura de datos de los TextBox
    usuario = Text1.Text
    contrasena = Text2.Text
    rol = Combo1.Text
    
    ' Verificar que los 3 campos no estén vacíos
    If Trim(usuario) = "" Or Trim(contrasena) = "" Or Trim(rol) = "" Then
        MsgBox "Completa el campo.", vbExclamation, "Error"
        Exit Sub
    End If
    
    ' Agregar el nuevo ingrediente a la tabla
    DataUsuarios.Recordset.AddNew ' Comienza un nuevo registro
    DataUsuarios.Recordset.Fields("usuario").Value = usuario
    DataUsuarios.Recordset.Fields("contrasena").Value = contrasena
    DataUsuarios.Recordset.Fields("rol").Value = rol
    DataUsuarios.Recordset.Update ' Guarda el nuevo registro
    
    ' Actualizar la grilla
    DataUsuarios.Refresh ' Refresca el Data1 para mostrar el nuevo registro en DBGrid1
    
    ' Limpiar los TextBox después de guardar
    Text1.Text = ""
    Text2.Text = ""
    Combo1.Text = "Seleccionar Rol"
    Text1.Enabled = False
    Text2.Enabled = False
    Combo1.Enabled = False
    
    Command1.Caption = "Nuevo"
    Command2.Enabled = True
    Command3.Enabled = True
    
    MsgBox "Usuario registrado exitosamente.", vbInformation, "Exito"
End If

End Sub

Private Sub Command2_Click()

If Command2.Caption = "Modificar" Then
    ' Cambiar el texto del botón y habilitar los TextBox
    Command2.Caption = "Guardar Cambios"

    Command1.Enabled = False
    Command3.Enabled = False

    Text1.Enabled = True
    Text1.SetFocus
Else
    ' Preguntar al usuario si desea guardar los cambios
    Dim respuesta As Integer
    respuesta = MsgBox("¿Deseas guardar los cambios?", vbYesNo + vbQuestion, "Guardar Cambios")

    If respuesta = vbYes Then
        ' Guardar cambios en la base de datos
        If Not DataUsuarios.Recordset.EOF Then
            ' Establecer el cursor en el registro correspondiente
            DataUsuarios.Recordset.Edit  ' Iniciar la edición del registro

            ' Reemplazar los valores de los campos
            DataUsuarios.Recordset.Fields("usuario").Value = Text1.Text
            DataUsuarios.Recordset.Fields("contrasena").Value = Text2.Text
            DataUsuarios.Recordset.Fields("rol").Value = Combo1.Text
            
            ' Guardar los cambios en la base de datos
            DataUsuarios.Recordset.Update
            DataUsuarios.Refresh
            
            ' Restablecer el texto del botón y deshabilitar los TextBox
            Command2.Caption = "Modificar"
            Command1.Enabled = True
            Command3.Enabled = True
            Text1.Enabled = False
            Text2.Enabled = False
            Combo1.Enabled = False
            Combo1.Text = "Seleccionar Rol"
            
            ' Recargar los datos para reflejar los cambios
            CargarDatos
        End If
    Else
        DataUsuarios.Refresh
        DataUsuarios.Recordset.MoveFirst
        
        Command2.Caption = "Modificar"
        Command1.Enabled = True
        Command3.Enabled = True
        
        Text1.Enabled = False
        Text2.Enabled = False
        Combo1.Enabled = False
    End If
End If

End Sub

Private Sub Command3_Click()
Dim respuesta As Integer

' Preguntar al usuario si realmente desea eliminar el registro
respuesta = MsgBox("¿Estás seguro de que deseas eliminar este usuario?", vbYesNo + vbQuestion, "Confirmar Eliminación")

If respuesta = vbYes Then
    ' Si el usuario eligió "Sí", proceder a eliminar el registro
    If Not DataUsuarios.Recordset.EOF Then
        DataUsuarios.Recordset.Delete ' Eliminar el registro actual
        DataUsuarios.Recordset.MoveLast
    End If
End If

End Sub

Private Sub Form_Activate()

DataUsuarios.RecordSource = "SELECT * FROM usuarios"
DataUsuarios.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Nombre de Usuario"
DBGrid1.Columns(2).Caption = "Cotraseña"
DBGrid1.Columns(3).Caption = "Rol"

DBGrid1.Columns(0).Width = 500
DBGrid1.Columns(1).Width = 2000
DBGrid1.Columns(2).Width = 2000
DBGrid1.Columns(2).Width = 2000

End Sub

Private Sub Form_Load()

DataUsuarios.DatabaseName = App.Path & "\database.mdb"

End Sub
Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataUsuarios.Recordset.BOF And DataUsuarios.Recordset.EOF) Then
    DataUsuarios.Recordset.MoveFirst
    CargarDatos
End If

End Sub
Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataUsuarios.Recordset.BOF And DataUsuarios.Recordset.EOF) Then
    DataUsuarios.Recordset.MoveLast
    CargarDatos
End If

End Sub
Private Sub CommandNext_Click()

' Moverse al siguiente registro
If Not (DataUsuarios.Recordset.BOF And DataUsuarios.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not DataUsuarios.Recordset.EOF Then
        DataUsuarios.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If DataUsuarios.Recordset.EOF Then
        DataUsuarios.Recordset.MoveFirst
    End If
    CargarDatos
End If

CargarDatos

End Sub

Private Sub CommandPrevious_Click()

' Verifica si el Recordset está vacío antes de retroceder
If Not (DataUsuarios.Recordset.BOF And DataUsuarios.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not DataUsuarios.Recordset.BOF Then
        DataUsuarios.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If DataUsuarios.Recordset.BOF Then
        DataUsuarios.Recordset.MoveLast
    End If
    CargarDatos
End If

End Sub
Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Text2.Enabled = True
    Text2.SetFocus
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text2.Text <> Empty Then
    Combo1.Enabled = True
    Combo1.SetFocus
End If

End Sub
