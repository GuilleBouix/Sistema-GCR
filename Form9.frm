VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormUnidadMedida 
   BackColor       =   &H0080C0FF&
   Caption         =   "Unidades de Medida"
   ClientHeight    =   3735
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15480
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3735
   ScaleWidth      =   15480
   Begin VB.ListBox List1 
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
      Height          =   1500
      ItemData        =   "Form9.frx":0000
      Left            =   120
      List            =   "Form9.frx":0016
      TabIndex        =   14
      Top             =   3720
      Visible         =   0   'False
      Width           =   1455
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
      Top             =   2520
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
      Top             =   2520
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
      Top             =   2520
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
      Top             =   2520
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
      Top             =   2520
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
      Top             =   3000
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
      Top             =   3000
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
      Top             =   3000
      Width           =   1815
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   14160
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   3120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form9.frx":0068
      Height          =   3495
      Left            =   5880
      OleObjectBlob   =   "Form9.frx":007C
      TabIndex        =   9
      Top             =   120
      Width           =   9495
   End
   Begin VB.Label Label2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Factor de Conversion:"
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
      Caption         =   "Unidades de Medida"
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
      TabIndex        =   10
      Top             =   840
      Width           =   5655
   End
End
Attribute VB_Name = "FormUnidadMedida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not Data1.Recordset.EOF And Not Data1.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID.Text = Data1.Recordset.Fields("id_unidad_medida").Value  ' ID del registro
        Text1.Text = Data1.Recordset.Fields("descripcion").Value  ' descripcion
        Text2.Text = Data1.Recordset.Fields("factor_conversion").Value  ' factor conversion
    Else
        ' Si no hay más registros, limpiar los campos de texto
        TextID.Text = ""
        Text1.Text = ""
        Text2.Text = ""
    End If
End Sub
Private Sub Command1_Click()
    Dim unidad_medida As String
    Dim factor_conversion As Double

    If Command1.Caption = "Nuevo" Then
        Text1.Enabled = True
        Text1.Text = ""
        Text2.Text = ""
        Text1.SetFocus
        
        Command1.Caption = "Cancelar"
        Command2.Enabled = False
        Command3.Enabled = False
    ElseIf Command1.Caption = "Cancelar" Then
        Command1.Caption = "Nuevo"
        
        Text1.Text = ""
        Text1.Enabled = False
        Text2.Text = ""
        Text2.Enabled = False
    ElseIf Command1.Caption = "Registrar" Then
        unidad_medida = Text1.Text
        If IsNumeric(Text2.Text) Then
            factor_conversion = CDbl(Text2.Text)
        Else
            MsgBox "El factor de conversión debe ser un número válido.", vbExclamation
            Exit Sub
        End If

        If Trim(unidad_medida) = "" Then
            MsgBox "Completa todos los campos.", vbExclamation
            Exit Sub
        End If

        Data1.Recordset.AddNew
        Data1.Recordset.Fields("descripcion").Value = unidad_medida
        Data1.Recordset.Fields("factor_conversion").Value = factor_conversion
        Data1.Recordset.Update
        
        Data1.Refresh
        
        Text1.Text = ""
        Text1.Enabled = False
        Text2.Text = ""
        Text2.Enabled = False
        
        Command1.Caption = "Nuevo"
        Command2.Enabled = True
        Command3.Enabled = True
        
        DBGrid1.Columns(0).Caption = "ID"
        DBGrid1.Columns(1).Caption = "Descripcion"
        DBGrid1.Columns(2).Caption = "Factor de Conversion"
        
        DBGrid1.Columns(0).Visible = False
        DBGrid1.Columns(1).Width = 2000
        DBGrid1.Columns(2).Width = 2500
        
        MsgBox "Unidad de Medida registrada exitosamente.", vbInformation, "Éxito"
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
            Data1.Recordset.Fields("descripcion").Value = Text1.Text
            Data1.Recordset.Fields("factor_conversion").Value = CDbl(Text2.Text)
            
            ' Guardar los cambios en la base de datos
            Data1.Recordset.Update
            Data1.Refresh
            
            ' Restablecer el texto del botón y deshabilitar los TextBox
            Command2.Caption = "Modificar"
            Command1.Enabled = True
            Command3.Enabled = True
            Text1.Enabled = False
            Text2.Enabled = False
            
            ' Recargar los datos para reflejar los cambios
            CargarDatos
            
            DBGrid1.Columns(0).Caption = "ID"
            DBGrid1.Columns(1).Caption = "Descripcion"
            DBGrid1.Columns(2).Caption = "Factor de Conversion"
            
            DBGrid1.Columns(0).Visible = False
            DBGrid1.Columns(1).Width = 2000
            DBGrid1.Columns(2).Width = 2500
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
        Data1.Refresh
        Data1.Recordset.MoveLast
        
        DBGrid1.Columns(0).Caption = "ID"
        DBGrid1.Columns(1).Caption = "Descripcion"
        DBGrid1.Columns(2).Caption = "Factor de Conversion"
        
        DBGrid1.Columns(0).Visible = False
        DBGrid1.Columns(1).Width = 2000
        DBGrid1.Columns(2).Width = 2500
    End If
End If

End Sub

Private Sub Form_Activate()

Data1.RecordSource = "SELECT * FROM unidades_medida"
Data1.Refresh

DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Descripcion"
DBGrid1.Columns(2).Caption = "Factor de Conversion"

DBGrid1.Columns(1).Width = 2000
DBGrid1.Columns(2).Width = 2500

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
Private Sub Form_Load()

On Error GoTo ErrorHandler
    Data1.DatabaseName = App.Path & "\database.mdb"
    Exit Sub

ErrorHandler:
    MsgBox "No se pudo cargar la base de datos. Verifica la ruta y el archivo.", vbCritical
    End
    
End Sub
Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Text2.Enabled = True
    Text2.SetFocus
End If
End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Command1.Enabled = True
    Command1.Caption = "Registrar"
    Command1.SetFocus
End If

End Sub
