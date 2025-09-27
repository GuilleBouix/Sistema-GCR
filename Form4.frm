VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form FormGestionarMenus 
   BackColor       =   &H0080C0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gestionar Menus"
   ClientHeight    =   5415
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5415
   ScaleWidth      =   10695
   Begin VB.Data Data2 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   4200
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   4200
      Visible         =   0   'False
      Width           =   1140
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
      Left            =   1560
      TabIndex        =   13
      Top             =   4200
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
      Left            =   2160
      TabIndex        =   12
      Top             =   4200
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
      Left            =   2760
      TabIndex        =   11
      Top             =   4200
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
      Left            =   3360
      TabIndex        =   10
      Top             =   4200
      Width           =   495
   End
   Begin VB.Frame FrameMenu 
      BackColor       =   &H0080C0FF&
      Caption         =   "Menu"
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
      Height          =   4815
      Left            =   5400
      TabIndex        =   5
      Top             =   480
      Width           =   5175
      Begin VB.CommandButton Command3 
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
         Height          =   615
         Left            =   120
         TabIndex        =   14
         Top             =   4080
         Width           =   4935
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
         TabIndex        =   8
         Top             =   1440
         Width           =   4935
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
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   4935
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
         TabIndex        =   9
         Top             =   1200
         Width           =   3735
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
         TabIndex        =   6
         Top             =   360
         Width           =   3735
      End
   End
   Begin VB.TextBox TextID 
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
      TabIndex        =   4
      Top             =   4200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton Command2 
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
      Left            =   2760
      TabIndex        =   3
      Top             =   4680
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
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
      Left            =   120
      TabIndex        =   2
      Top             =   4680
      Width           =   2535
   End
   Begin VB.Data DataMenu 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4080
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   3600
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "Form4.frx":0000
      Height          =   3615
      Left            =   120
      OleObjectBlob   =   "Form4.frx":0017
      TabIndex        =   1
      Top             =   480
      Width           =   5175
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H0080C0FF&
      Caption         =   "Gestionar Menus"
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
      Top             =   0
      Width           =   10455
   End
End
Attribute VB_Name = "FormGestionarMenus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CargarDatos()
    ' Verifica que hay registros disponibles
    If Not DataMenu.Recordset.EOF And Not DataMenu.Recordset.BOF Then
        ' Cargar datos en los campos de texto
        TextID.Text = DataMenu.Recordset.Fields("id_menu").Value  ' ID del registro
        Text1.Text = DataMenu.Recordset.Fields("descripcion").Value  ' Descripción
        Text2.Text = DataMenu.Recordset.Fields("precio").Value  ' Precio
    Else
        ' Si no hay más registros, limpia los campos de texto
        TextID.Text = ""
        Text1.Text = ""
        Text2.Text = ""
    End If
End Sub
Private Sub Command1_Click()

If Command1.Caption = "Modificar" Then
    Command1.Caption = "Cancelar"
    DBGrid1.Enabled = False
    Command2.Enabled = False
    FrameMenu.Enabled = True
    Text1.SetFocus
ElseIf Command1.Caption = "Cancelar" Then
    
    FrameMenu.Enabled = False
    
    Text1.Text = ""
    Text2.Text = ""
    Command1.Caption = "Modificar"
    
    DataMenu.Recordset.MoveFirst
End If


End Sub
Private Sub Command10_Click()

' Verificar si hay un registro seleccionado en el DBGrid
If Data3.Recordset.EOF Then
    MsgBox "No hay registros para seleccionar.", vbExclamation, "Error"
    Exit Sub
End If

Dim id_stock As Long
Dim descripcion As String

id_stock = Data3.Recordset.Fields("id_stock").Value
descripcion = Data3.Recordset.Fields("descripcion").Value

' Cargar el id_stock en el TextBox (Text5)
TextID3.Text = id_stock
Text3.Text = descripcion

MsgBox "ID de Stock cargado: " & id_stock & " Descripcion: " & descripcion

Frame1.Enabled = False

Text4.SetFocus

End Sub
Private Sub Command2_Click()
Dim respuesta As Integer
Dim id_menu As Integer

' Preguntar al usuario si realmente desea eliminar el registro
respuesta = MsgBox("¿Está seguro de que desea eliminar este menú?", vbYesNo + vbQuestion, "Confirmar Eliminación")

If respuesta = vbYes Then
    If Not DataMenu.Recordset.EOF Then
        id_menu = Val(TextID.Text)

        ' Verificar si el menú está siendo usado en algún combo
        Data2.RecordSource = "SELECT * FROM detalle_combo WHERE id_menu = " & id_menu
        Data2.Refresh

        If Not Data2.Recordset.EOF Then
            MsgBox "No se puede eliminar el menú porque está asociado a uno o más combos.", vbExclamation, "Error"
            Exit Sub
        End If

        ' Eliminamos los ingredientes del menú
        Data2.RecordSource = "SELECT * FROM descripcion_menu WHERE id_menu = " & id_menu
        Data2.Refresh

        If Not Data2.Recordset.EOF Then
            Data2.Recordset.MoveFirst
            Do While Not Data2.Recordset.EOF
                Data2.Recordset.Delete
                Data2.Recordset.MoveNext
            Loop
        End If

        ' Eliminamos el menú
        DataMenu.Recordset.Delete
        DataMenu.Refresh

        MsgBox "Menú eliminado correctamente.", vbInformation, "Éxito"
    End If
End If

End Sub
Private Sub Command3_Click()

If Trim(Text2.Text) = "" Or Not IsNumeric(Replace(Text2.Text, ",", ".")) Then
    MsgBox "Ingrese un valor numérico válido.", vbCritical, "Error"
    Text2.SetFocus
    Exit Sub
End If

Dim precio As Double
precio = CDbl(Replace(Text2.Text, ",", "."))

' Guarda los cambios
DataMenu.Recordset.Edit
DataMenu.Recordset.Fields("descripcion").Value = Text1.Text
DataMenu.Recordset.Fields("precio").Value = precio
DataMenu.Recordset.Update

Command1.Caption = "Modificar"

MsgBox "Menú actualizado exitosamente.", vbInformation, "Éxito"
FrameMenu.Enabled = False
Command2.Enabled = True

End Sub
Private Sub CommandFirst_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataMenu.Recordset.BOF And DataMenu.Recordset.EOF) Then
    DataMenu.Recordset.MoveFirst
    CargarDatos
End If

End Sub
Private Sub CommandLast_Click()

' Verifica si el Recordset está vacío antes de ir al primero
If Not (DataMenu.Recordset.BOF And DataMenu.Recordset.EOF) Then
    DataMenu.Recordset.MoveLast
    CargarDatos
End If

End Sub

Private Sub CommandNext_Click()

' Moverse al siguiente registro
If Not (DataMenu.Recordset.BOF And DataMenu.Recordset.EOF) Then
    ' Si no está en el final, avanza al siguiente
    If Not DataMenu.Recordset.EOF Then
        DataMenu.Recordset.MoveNext
    End If
    ' Si estamos en EOF después de movernos, regresa al primer registro
    If DataMenu.Recordset.EOF Then
        DataMenu.Recordset.MoveFirst
    End If
    CargarDatos
End If

End Sub
Private Sub CommandPrevious_Click()

' Verifica si el Recordset está vacío antes de retroceder
If Not (DataMenu.Recordset.BOF And DataMenu.Recordset.EOF) Then
    ' Si no está al inicio, retrocede al anterior
    If Not DataMenu.Recordset.BOF Then
        DataMenu.Recordset.MovePrevious
    End If
    ' Si estamos en BOF después de movernos, salta al último registro
    If DataMenu.Recordset.BOF Then
        DataMenu.Recordset.MoveLast
    End If
    CargarDatos
End If

End Sub
Private Sub Form_Activate()

DataMenu.RecordSource = "SELECT * FROM menu"
DataMenu.Refresh

' Cambiar nombres de las columnas
DBGrid1.Columns(0).Caption = "ID"
DBGrid1.Columns(1).Caption = "Nombre"
DBGrid1.Columns(2).Caption = "Precio"

DBGrid1.Columns(0).Width = 500
DBGrid1.Columns(1).Width = 2000
DBGrid1.Columns(2).Width = 2000

End Sub

Private Sub Form_Load()

DataMenu.DatabaseName = App.Path & "\database.mdb"
Data2.DatabaseName = App.Path & "\database.mdb"

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text1.Text <> Empty Then
    Text2.SetFocus
End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 And Text2.Text <> Empty And IsNumeric(Text2.Text) Then
    Command3.SetFocus
End If

End Sub
