VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{C06388E6-8FCA-478F-83DE-7D8421532012}#16.0#0"; "suinpa01.ocx"
Begin VB.Form PedidosClientes 
   Caption         =   "Pedidos de clientes"
   ClientHeight    =   10950
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   20835
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10950
   ScaleWidth      =   20835
   Begin VB.CheckBox DiaRepSab 
      Caption         =   "Sab"
      Height          =   255
      Left            =   20040
      TabIndex        =   109
      Top             =   1440
      Width           =   615
   End
   Begin VB.CheckBox DiaRepVie 
      Caption         =   "Vie"
      Height          =   255
      Left            =   19320
      TabIndex        =   108
      Top             =   1440
      Width           =   615
   End
   Begin VB.CheckBox DiaRepJue 
      Caption         =   "Jue"
      Height          =   255
      Left            =   18600
      TabIndex        =   107
      Top             =   1440
      Width           =   615
   End
   Begin VB.CheckBox DiaRepMie 
      Caption         =   "Mier"
      Height          =   255
      Left            =   17880
      TabIndex        =   106
      Top             =   1440
      Width           =   615
   End
   Begin VB.CheckBox DiaRepMar 
      Caption         =   "Mar"
      Height          =   255
      Left            =   17160
      TabIndex        =   105
      Top             =   1440
      Width           =   615
   End
   Begin VB.CheckBox DiaRepLun 
      Caption         =   "Lun"
      Height          =   255
      Left            =   16440
      TabIndex        =   104
      Top             =   1440
      Width           =   615
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   14
      Left            =   16440
      MaxLength       =   14
      TabIndex        =   101
      Top             =   765
      Width           =   1575
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   8
      Left            =   11925
      TabIndex        =   18
      Top             =   990
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   13
      Left            =   15795
      TabIndex        =   25
      Top             =   1395
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   12
      Left            =   15300
      TabIndex        =   24
      Top             =   1395
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   11
      Left            =   14805
      TabIndex        =   23
      Top             =   1395
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   10
      Left            =   14805
      TabIndex        =   22
      Top             =   765
      Width           =   1455
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   7
      Left            =   11925
      TabIndex        =   16
      Top             =   585
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   9
      Left            =   11925
      TabIndex        =   20
      Top             =   1395
      Width           =   465
   End
   Begin MSMask.MaskEdBox cLeft 
      Height          =   285
      Left            =   15030
      TabIndex        =   87
      Top             =   2025
      Visible         =   0   'False
      Width           =   165
      _ExtentX        =   291
      _ExtentY        =   503
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   255
      Enabled         =   0   'False
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox cTop 
      Height          =   285
      Left            =   15300
      TabIndex        =   88
      Top             =   2025
      Visible         =   0   'False
      Width           =   165
      _ExtentX        =   291
      _ExtentY        =   503
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   255
      Enabled         =   0   'False
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox cRight 
      Height          =   285
      Left            =   15570
      TabIndex        =   89
      Top             =   2025
      Visible         =   0   'False
      Width           =   165
      _ExtentX        =   291
      _ExtentY        =   503
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   255
      Enabled         =   0   'False
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox cBottom 
      Height          =   285
      Left            =   15840
      TabIndex        =   90
      Top             =   2025
      Visible         =   0   'False
      Width           =   165
      _ExtentX        =   291
      _ExtentY        =   503
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   255
      Enabled         =   0   'False
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btCargarPresCom 
      Caption         =   "Cargar presentación completa"
      Height          =   240
      Left            =   7470
      TabIndex        =   84
      Top             =   5400
      Width           =   2535
   End
   Begin VB.CommandButton btForzarCarDat 
      Height          =   350
      Index           =   1
      Left            =   6930
      Picture         =   "PedidosClientes.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Cargar vendedor, ruta, repartidor y descuentos con los datos de la ficha del cliente"
      Top             =   575
      Width           =   350
   End
   Begin VB.TextBox Infor 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   330
      Index           =   1
      Left            =   3510
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   81
      Text            =   "PedidosClientes.frx":054A
      Top             =   585
      Width           =   3795
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   0
      Left            =   855
      TabIndex        =   1
      Top             =   990
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   4
      Left            =   8775
      TabIndex        =   11
      Top             =   585
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   5
      Left            =   8775
      TabIndex        =   14
      Top             =   990
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin VB.TextBox Campo 
      Height          =   330
      Index           =   6
      Left            =   8280
      MultiLine       =   -1  'True
      TabIndex        =   15
      Top             =   1395
      Width           =   2625
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   80
      Top             =   10500
      Width           =   20835
      _ExtentX        =   36751
      _ExtentY        =   53
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin SUINPA01.btBusSel btSelec 
      Height          =   465
      Left            =   16830
      TabIndex        =   79
      Top             =   6345
      Visible         =   0   'False
      Width           =   465
      _ExtentX        =   820
      _ExtentY        =   820
      OrigenDatos     =   0
      Titulo          =   ""
   End
   Begin SUINPA01.btBusAlf btBuscar 
      Height          =   465
      Left            =   16830
      TabIndex        =   78
      Top             =   5760
      Visible         =   0   'False
      Width           =   465
      _ExtentX        =   820
      _ExtentY        =   820
      OrigenDatos     =   0
      Titulo          =   ""
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   0
      Left            =   15210
      Top             =   3780
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "100"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   13995
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   20
      ImageHeight     =   20
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   34
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":0550
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":0AAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":1004
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":155E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":1B98
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":21D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":272C
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":2C86
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":31E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":373A
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":3C94
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":41EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":4748
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":4CA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":51BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":56D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":5C30
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":614A
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":6664
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":6B7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":7098
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":75F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":7B4C
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":80A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":8600
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":8B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":90B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":960E
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":9B68
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":A0C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":A61C
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":AB76
            Key             =   ""
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":B1B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PedidosClientes.frx":B70A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar btBar 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   20835
      _ExtentX        =   36751
      _ExtentY        =   741
      ButtonWidth     =   714
      ButtonHeight    =   688
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   23
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F7>  Nuevo"
            ImageIndex      =   28
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F5>  Guardar"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F6>  Eliminar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<Shift><F7>  Cancelar cambios"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F8>  Imprimir"
            ImageIndex      =   24
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<Shift><F8>  Generar PDF"
            ImageIndex      =   30
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<Ctrl><F8>  Generar PDF y enviar por email"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<Shift><F9>  Primer registro"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F9> Registro anterior"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F10>  Registro siguiente"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<Shift><F10> Último registro"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F2> Buscar activos  |  <Shift><F2> Buscar todos"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F3> Seleccionar activos  |  <Shift><F3> Seleccionar todos"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F4> Abrir ficha o documento"
            ImageIndex      =   33
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "Ver control de actividad del documento"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button21 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "<F12> Salir"
            ImageIndex      =   31
         EndProperty
         BeginProperty Button22 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button23 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            ImageIndex      =   34
            Style           =   5
            Object.Width           =   1e-4
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   20
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Object.Tag             =   "f2"
                  Text            =   "<F2>  Buscar (solo activos)"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F2>  Buscar todos"
               EndProperty
               BeginProperty ButtonMenu3 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F3>  Seleccionar (solo activos)"
               EndProperty
               BeginProperty ButtonMenu4 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F3>  Seleccionar todos"
               EndProperty
               BeginProperty ButtonMenu5 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F4>  Abrir ficha  o documento"
               EndProperty
               BeginProperty ButtonMenu6 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F5>  Guardar"
               EndProperty
               BeginProperty ButtonMenu7 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F6>  Eliminar"
               EndProperty
               BeginProperty ButtonMenu8 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F7>  Nuevo"
               EndProperty
               BeginProperty ButtonMenu9 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F7> Cancelar cambios"
               EndProperty
               BeginProperty ButtonMenu10 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F8>  Imprimir"
               EndProperty
               BeginProperty ButtonMenu11 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F8>  Generar PDF"
               EndProperty
               BeginProperty ButtonMenu12 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Ctrl><F8>  Generar PDF y enviar por email"
               EndProperty
               BeginProperty ButtonMenu13 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F9>  Registro anterior"
               EndProperty
               BeginProperty ButtonMenu14 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F9>  Primer registro"
               EndProperty
               BeginProperty ButtonMenu15 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F10>  Registro siguiente"
               EndProperty
               BeginProperty ButtonMenu16 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F10>  Último registro"
               EndProperty
               BeginProperty ButtonMenu17 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F11>  Borrar línea"
               EndProperty
               BeginProperty ButtonMenu18 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Shift><F11>  Insertar línea"
               EndProperty
               BeginProperty ButtonMenu19 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<F12>  Salir"
               EndProperty
               BeginProperty ButtonMenu20 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Text            =   "<Control><F12> Ver control de actividad del documento"
               EndProperty
            EndProperty
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar stBar 
      Align           =   2  'Align Bottom
      Height          =   420
      Left            =   0
      TabIndex        =   76
      Tag             =   "asdfasfas"
      ToolTipText     =   "fasfdasfasf"
      Top             =   10530
      Width           =   20835
      _ExtentX        =   36751
      _ExtentY        =   741
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid UltVenCliArt 
      Height          =   1275
      Left            =   105
      TabIndex        =   73
      Top             =   6705
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      BackColor       =   12648447
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "ÚLTIMAS VENTAS DEL CLIENTE / ARTÍCULO ...."
      ColumnCount     =   18
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "Fecha"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "%Dt1"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "%Dt2"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "%Dt3"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Cajas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "Unidades"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Kilos"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "Precio"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   ""
         Caption         =   "Dt.Und."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   ""
         Caption         =   "% Dt."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   ""
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   ""
         Caption         =   "TP"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   ""
         Caption         =   "Prc.Neto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   ""
         Caption         =   "LOTE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column14 
         DataField       =   ""
         Caption         =   "Caducidad"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   ""
         Caption         =   "Cdg.Fac."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column16 
         DataField       =   ""
         Caption         =   "Cdg.Alb."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column17 
         DataField       =   ""
         Caption         =   "NL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column13 
         EndProperty
         BeginProperty Column14 
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   404,787
         EndProperty
      EndProperty
   End
   Begin VB.Frame recStkArt 
      Appearance      =   0  'Flat
      Caption         =   "STOCK"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1950
      Left            =   10100
      TabIndex        =   53
      Top             =   7335
      Width           =   3120
      Begin VB.CommandButton btVerStk 
         Caption         =   "Ver stocks por almacén"
         Height          =   255
         Left            =   630
         TabIndex        =   77
         Top             =   1650
         Width           =   1995
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Cajas"
         Height          =   240
         Index           =   12
         Left            =   630
         TabIndex        =   72
         Top             =   180
         Width           =   600
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Unidades"
         Height          =   240
         Index           =   8
         Left            =   1260
         TabIndex        =   71
         Top             =   180
         Width           =   870
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Kilos"
         Height          =   240
         Index           =   7
         Left            =   2160
         TabIndex        =   70
         Top             =   180
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   2
         Left            =   2160
         TabIndex        =   69
         Top             =   450
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   5
         Left            =   2160
         TabIndex        =   68
         Top             =   720
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   8
         Left            =   2160
         TabIndex        =   67
         Top             =   990
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Index           =   11
         Left            =   2160
         TabIndex        =   66
         Top             =   1305
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   1
         Left            =   1260
         TabIndex        =   65
         Top             =   450
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   4
         Left            =   1260
         TabIndex        =   64
         Top             =   720
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   7
         Left            =   1260
         TabIndex        =   63
         Top             =   990
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Index           =   10
         Left            =   1260
         TabIndex        =   62
         Top             =   1305
         Width           =   870
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   0
         Left            =   630
         TabIndex        =   60
         Top             =   450
         Width           =   600
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   3
         Left            =   630
         TabIndex        =   58
         Top             =   720
         Width           =   600
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   6
         Left            =   630
         TabIndex        =   56
         Top             =   990
         Width           =   600
      End
      Begin VB.Label Stock 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Index           =   9
         Left            =   630
         TabIndex        =   54
         Top             =   1305
         Width           =   600
      End
      Begin VB.Label Label3 
         Caption         =   "Actual"
         Height          =   240
         Index           =   11
         Left            =   90
         TabIndex        =   61
         Top             =   450
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Pd.Rc."
         Height          =   240
         Index           =   10
         Left            =   90
         TabIndex        =   59
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Pd.En."
         Height          =   240
         Index           =   9
         Left            =   90
         TabIndex        =   57
         Top             =   990
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Total"
         Height          =   240
         Index           =   6
         Left            =   90
         TabIndex        =   55
         Top             =   1305
         Width           =   735
      End
   End
   Begin VB.Frame recRsgCli 
      Appearance      =   0  'Flat
      Caption         =   "RIESGO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1950
      Left            =   13275
      TabIndex        =   40
      Top             =   7335
      Width           =   4315
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Riesgo concedido"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   13
         Left            =   1575
         TabIndex        =   99
         Top             =   1575
         Width           =   1470
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   240
         Index           =   6
         Left            =   3105
         TabIndex        =   97
         Top             =   1530
         Width           =   1095
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Index           =   5
         Left            =   3105
         TabIndex        =   52
         Top             =   1125
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "TOTAL"
         Height          =   240
         Index           =   5
         Left            =   2250
         TabIndex        =   51
         Top             =   1170
         Width           =   870
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   4
         Left            =   3105
         TabIndex        =   50
         Top             =   810
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Remesas"
         Height          =   240
         Index           =   4
         Left            =   2250
         TabIndex        =   49
         Top             =   810
         Width           =   870
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   3
         Left            =   3105
         TabIndex        =   48
         Top             =   495
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Cob. Cart."
         Height          =   240
         Index           =   3
         Left            =   2250
         TabIndex        =   47
         Top             =   495
         Width           =   870
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   2
         Left            =   900
         TabIndex        =   46
         Top             =   1125
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Albaranes"
         Height          =   240
         Index           =   2
         Left            =   45
         TabIndex        =   45
         Top             =   1125
         Width           =   870
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   1
         Left            =   900
         TabIndex        =   44
         Top             =   810
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Cob. Pdte"
         Height          =   240
         Index           =   1
         Left            =   45
         TabIndex        =   43
         Top             =   810
         Width           =   870
      End
      Begin VB.Label Riesgo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   240
         Index           =   0
         Left            =   900
         TabIndex        =   42
         Top             =   495
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Impagados"
         Height          =   240
         Index           =   0
         Left            =   45
         TabIndex        =   41
         Top             =   495
         Width           =   870
      End
   End
   Begin MSDataGridLib.DataGrid Lineas 
      Height          =   2895
      Left            =   105
      TabIndex        =   27
      Top             =   2475
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   5106
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      WrapCellPointer =   -1  'True
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   27
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "NL1"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "NºO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "Descripción artículo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Cajas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "Unidades"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Kilos"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "Precio"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   ""
         Caption         =   "Dt.Ud."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   ""
         Caption         =   "% Dt."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   ""
         Caption         =   "Prc.Neto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   ""
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   ""
         Caption         =   "TI"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   ""
         Caption         =   "C"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column14 
         DataField       =   ""
         Caption         =   "Observaciones"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   ""
         Caption         =   "tipprec"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column16 
         DataField       =   ""
         Caption         =   "undcaj"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column17 
         DataField       =   ""
         Caption         =   "kilcaj"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column18 
         DataField       =   ""
         Caption         =   "kilund"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column19 
         DataField       =   ""
         Caption         =   "impesp"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column20 
         DataField       =   ""
         Caption         =   "tipalm"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column21 
         DataField       =   ""
         Caption         =   "campo_c"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column22 
         DataField       =   ""
         Caption         =   "campo_u"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column23 
         DataField       =   ""
         Caption         =   "campo_k"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column24 
         DataField       =   ""
         Caption         =   "lote_tr"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column25 
         DataField       =   ""
         Caption         =   "fchcad_tr"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column26 
         DataField       =   ""
         Caption         =   "codtraz_tr"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2099,906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   255,118
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   255,118
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column20 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column21 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column22 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column23 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column24 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column25 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column26 
            ColumnWidth     =   794,835
         EndProperty
      EndProperty
   End
   Begin VB.CheckBox opCampo 
      Caption         =   "CERRADO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   405
      TabIndex        =   26
      Top             =   1845
      Width           =   1320
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   5
      Left            =   8280
      TabIndex        =   13
      Top             =   990
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   4
      Left            =   8280
      TabIndex        =   10
      Top             =   585
      Width           =   465
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   3
      Left            =   2835
      TabIndex        =   8
      Top             =   1395
      Width           =   645
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   2
      Left            =   2835
      TabIndex        =   5
      Top             =   990
      Width           =   645
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   1
      Left            =   2835
      TabIndex        =   3
      Top             =   585
      Width           =   645
   End
   Begin MSMask.MaskEdBox FchCampo 
      Height          =   330
      Index           =   0
      Left            =   855
      TabIndex        =   0
      Top             =   585
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   582
      _Version        =   393216
      PromptChar      =   "_"
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   330
      Index           =   0
      Left            =   855
      TabIndex        =   2
      Top             =   1395
      Width           =   1050
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   3
      Left            =   3510
      TabIndex        =   9
      Top             =   1395
      Width           =   3750
      _ExtentX        =   6615
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin MSDataGridLib.DataGrid LinPres 
      Height          =   1275
      Left            =   105
      TabIndex        =   28
      Top             =   5400
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "PRESENTACIÓN / MANIPULACIÓN"
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "NL1"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "NL2"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "Cdg."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "Artículo origen"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Cdg."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "Presentación"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Cdg."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "Sala"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   ""
         Caption         =   "Observaciones"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   3974,74
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid LinServ 
      Height          =   1815
      Left            =   10095
      TabIndex        =   39
      Top             =   2475
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   3201
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      BackColor       =   12648447
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "ARTÍCULOS SERVIDOS"
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "NºL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "Cajas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "Unidades"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "Kilos"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Fecha"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "Cdg.Fac."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Cdg.Alb."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "NºL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   404,787
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid Consum 
      Height          =   2940
      Left            =   10080
      TabIndex        =   74
      Top             =   4320
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   5186
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      BackColor       =   12648447
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "CONSUMOS (60 últimos días)"
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "Descripción artículo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "Cajas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "Unidades"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Kilos"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "TP"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Prc.Med."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1800
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1094,74
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid UltVenCli 
      Height          =   1275
      Left            =   105
      TabIndex        =   75
      Top             =   8010
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   2249
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      BackColor       =   12648447
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "ÚLTIMAS VENTAS DEL CLIENTE ...."
      ColumnCount     =   20
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   "Fecha"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   "%Dt1"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   ""
         Caption         =   "%Dt2"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   ""
         Caption         =   "%Dt3"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   ""
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   ""
         Caption         =   "Descripción artículo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   ""
         Caption         =   "Cajas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   ""
         Caption         =   "Unidades"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   ""
         Caption         =   "Kilos"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   ""
         Caption         =   "Precio"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   ""
         Caption         =   "Dt.Und."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   ""
         Caption         =   "% Dt."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   ""
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   ""
         Caption         =   "TP"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column14 
         DataField       =   ""
         Caption         =   "Prc.Neto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   ""
         Caption         =   "LOTE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column16 
         DataField       =   ""
         Caption         =   "Caducidad"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column17 
         DataField       =   ""
         Caption         =   "Cdg.Fac."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column18 
         DataField       =   ""
         Caption         =   "Cdg.Alb."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column19 
         DataField       =   ""
         Caption         =   "NL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1800
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   299,906
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column15 
         EndProperty
         BeginProperty Column16 
         EndProperty
         BeginProperty Column17 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column18 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column19 
            ColumnWidth     =   404,787
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   2
      Left            =   15210
      Top             =   4095
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   3
      Left            =   15210
      Top             =   4410
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   4
      Left            =   15210
      Top             =   4725
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   5
      Left            =   15210
      Top             =   5040
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   7
      Left            =   15210
      Top             =   5355
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   8
      Left            =   15210
      Top             =   5670
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   100
      Left            =   15210
      Top             =   6480
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "100"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   101
      Left            =   15210
      Top             =   6795
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   102
      Left            =   15210
      Top             =   7110
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   103
      Left            =   15210
      Top             =   7425
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   104
      Left            =   15210
      Top             =   7740
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   105
      Left            =   15210
      Top             =   8055
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc dcReg 
      Height          =   330
      Index           =   9
      Left            =   15210
      Top             =   5985
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   2
      Left            =   3510
      TabIndex        =   6
      Top             =   990
      Width           =   3435
      _ExtentX        =   6059
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin VB.CommandButton btForzarCarDat 
      Height          =   350
      Index           =   2
      Left            =   6930
      Picture         =   "PedidosClientes.frx":BC64
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cargar vendedor, ruta y repartidor con los datos de la ficha del subcliente"
      Top             =   980
      Width           =   350
   End
   Begin VB.CommandButton btForzarCarDat 
      Height          =   350
      Index           =   4
      Left            =   10575
      Picture         =   "PedidosClientes.frx":C1AE
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Cargar repartidor con los datos de la ficha de la ruta"
      Top             =   575
      Width           =   350
   End
   Begin SUINPA01.btBusSel btSelPed 
      Height          =   465
      Left            =   16380
      TabIndex        =   82
      Top             =   8550
      Visible         =   0   'False
      Width           =   465
      _ExtentX        =   820
      _ExtentY        =   820
      OrigenDatos     =   0
      Titulo          =   ""
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   7
      Left            =   12420
      TabIndex        =   17
      Top             =   585
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   8
      Left            =   12420
      TabIndex        =   19
      Top             =   990
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin MSDataListLib.DataCombo ListCampo 
      Height          =   330
      Index           =   9
      Left            =   12420
      TabIndex        =   21
      Top             =   1395
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   582
      _Version        =   393216
      Text            =   "DataCombo1"
   End
   Begin VB.Label Label7 
      Caption         =   "Días de reparto"
      Height          =   255
      Left            =   16440
      TabIndex        =   103
      Top             =   1170
      Width           =   1815
   End
   Begin VB.Label Label6 
      Caption         =   "Num. pedido cliente"
      Height          =   240
      Left            =   0
      TabIndex        =   102
      Top             =   0
      Width           =   1575
   End
   Begin VB.Label Label5 
      Caption         =   "Num. pedido cliente"
      Height          =   240
      Left            =   16440
      TabIndex        =   100
      Top             =   540
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   510
      Left            =   12060
      TabIndex        =   98
      Top             =   5220
      Width           =   1185
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   510
      Left            =   12060
      TabIndex        =   96
      Top             =   5220
      Width           =   1185
   End
   Begin VB.Line Lin3 
      BorderColor     =   &H00C0C0C0&
      X1              =   14670
      X2              =   14670
      Y1              =   540
      Y2              =   1800
   End
   Begin VB.Label txt2 
      Caption         =   "Transp."
      Height          =   240
      Index           =   1
      Left            =   11160
      TabIndex        =   95
      Top             =   1035
      Width           =   690
   End
   Begin VB.Label txt3 
      Alignment       =   2  'Center
      Caption         =   "% Descuentos"
      Height          =   240
      Index           =   1
      Left            =   14850
      TabIndex        =   94
      Top             =   1170
      Width           =   1365
   End
   Begin VB.Label txt3 
      Alignment       =   2  'Center
      Caption         =   "Gastos transporte"
      Height          =   240
      Index           =   0
      Left            =   14850
      TabIndex        =   93
      Top             =   540
      Width           =   1365
   End
   Begin VB.Label txt2 
      Caption         =   "For.Env."
      Height          =   240
      Index           =   0
      Left            =   11160
      TabIndex        =   92
      Top             =   630
      Width           =   690
   End
   Begin VB.Label txt2 
      Caption         =   "Not.Avis."
      Height          =   240
      Index           =   2
      Left            =   11160
      TabIndex        =   91
      Top             =   1440
      Width           =   690
   End
   Begin VB.Label txtLin 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "A R T Í C U L O"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   0
      Left            =   1575
      TabIndex        =   86
      Top             =   2160
      Width           =   2220
   End
   Begin VB.Label txtLin 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "P E D I D O"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   1
      Left            =   3870
      TabIndex        =   85
      Top             =   2160
      Width           =   2220
   End
   Begin VB.Label DatCli 
      BackColor       =   &H00800000&
      Caption         =   "......"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2160
      TabIndex        =   83
      Top             =   1800
      Width           =   4560
   End
   Begin VB.Line Lin2 
      BorderColor     =   &H00C0C0C0&
      X1              =   11025
      X2              =   11025
      Y1              =   540
      Y2              =   1800
   End
   Begin VB.Line Lin1 
      BorderColor     =   &H00C0C0C0&
      X1              =   7380
      X2              =   7380
      Y1              =   540
      Y2              =   1800
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00C0C0C0&
      Index           =   0
      X1              =   2025
      X2              =   2025
      Y1              =   540
      Y2              =   2100
   End
   Begin VB.Label txt1 
      Caption         =   "Observ."
      Height          =   240
      Index           =   2
      Left            =   7515
      TabIndex        =   38
      Top             =   1440
      Width           =   690
   End
   Begin VB.Label txt1 
      Caption         =   "Repartid."
      Height          =   240
      Index           =   1
      Left            =   7515
      TabIndex        =   37
      Top             =   1035
      Width           =   690
   End
   Begin VB.Label txt1 
      Caption         =   "Ruta"
      Height          =   240
      Index           =   0
      Left            =   7515
      TabIndex        =   36
      Top             =   630
      Width           =   690
   End
   Begin VB.Label label9 
      Caption         =   "Vend."
      Height          =   240
      Index           =   0
      Left            =   2160
      TabIndex        =   35
      Top             =   1440
      Width           =   600
   End
   Begin VB.Label txtSubCli 
      Caption         =   "SubCli."
      Height          =   240
      Left            =   2160
      TabIndex        =   34
      Top             =   1035
      Width           =   600
   End
   Begin VB.Label label1 
      Caption         =   "Cliente"
      Height          =   240
      Index           =   3
      Left            =   2160
      TabIndex        =   33
      Top             =   630
      Width           =   600
   End
   Begin VB.Label label1 
      Caption         =   "Almacén"
      Height          =   240
      Index           =   2
      Left            =   135
      TabIndex        =   32
      Top             =   1035
      Width           =   1185
   End
   Begin VB.Label label1 
      Caption         =   "Número"
      Height          =   240
      Index           =   1
      Left            =   135
      TabIndex        =   31
      Top             =   1440
      Width           =   1185
   End
   Begin VB.Label label1 
      Caption         =   "Fecha"
      Height          =   240
      Index           =   0
      Left            =   135
      TabIndex        =   30
      Top             =   630
      Width           =   1185
   End
End
Attribute VB_Name = "PedidosClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Const OpPrg As Integer = 260
Private SoloLectura As Boolean

Public CodigoEnlace As String

Private Inicio As Boolean
Private basuLin As String
Private basuLinPres As String
Private basuLinServ As String
Private basuVenCli As String
Private basuConsum As String
Private wB As Double, wA As Double
Private horaSiguienteDia As Integer
Private DiasConsumo As Integer
Private ControlRetorno As Integer
'-1 --> No vienen de ningún sitio
'0 --> ListCampo(0) 'Almacén
'1,2,3,4,5,7,8,9 --> Campo(ControlRetorno)
'100 --> Lineas
'101 --> LinPres
Private IncBusNOAct As Boolean
Private TabLis(9) As String
Private CodMod_PedCli As String
Private Linea_Cargada As Integer
Private Articulo_Cargado As String
Private DataGridReturn As Boolean
Private NoEjecutarLostFocus As Boolean
Private CliConsum As Long, SubCliConsum As Integer

Private vendedorBLQ As String
Private pedObtIni As Boolean

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Dim Valor As Currency, valor1 As Currency, valor_cartera As Currency, valor_alb As Currency
Dim cad2 As String
Dim rs2 As Recordset
Dim valor_total As Currency, valor_cobPte As Currency, valor_imp As Currency, valor_remesa As Currency

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Private Sub btBar_ButtonClick(ByVal Button As MSComctlLib.Button)

  Dim cad As String
  Select Case Button.Index
    Case 1 'Nuevo
      IniciarCampos True
      Campo(1).SetFocus
    Case 3: Guardar
    Case 4: Eliminar
    Case 5: Cancelar
    Case 7
      cad = "¿ Imprimir pedido ?"
      If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        ImprimirPedidoCliente CodMod_PedCli, False, False
      End If
    Case 8
      cad = "¿ Generar pedido en PDF y mostrar ?"
      If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        PedidoClientePDFyMostrar CodMod_PedCli
      End If
    Case 9
      cad = "¿ Generar pedido en PDF y enviar por e_mail ?"
      If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbYes Then
        PedidoClientePDFyEnviar CodMod_PedCli
      End If
    Case 11, 12, 13, 14: Desplazar Button.Index - 10
    Case 16 'Buscar
      If Me.ActiveControl.Name = Campo(0).Name Or Me.ActiveControl.Name = ListCampo(0).Name Then
        Buscar Me.ActiveControl.Index
      End If
    Case 17 'Seleccionar
      If Me.ActiveControl.Name = Campo(0).Name Or Me.ActiveControl.Name = ListCampo(0).Name Then
        Seleccionar Me.ActiveControl.Index
      End If
    Case 18: VerFichas
    Case 19: VerControlActividadDocumento
    Case 21: Salir
    'boton del teclado
    
    
  End Select
End Sub

Private Sub btCargarPresCom_Click()
  Dim cad As String
  cad = "UPDATE " + basuLinPres + " SET "
  cad = cad + "codartorig = null, nomartorig = null, "
  cad = cad + "presprod = null, nompresprod = null, "
  cad = cad + "sala = null, nomsala = null, observac = null "
  cad = cad + "WHERE numlin1 = " + Strim(Linea_Cargada)
  congst.Execute cad
  CargarLinPres Articulo_Cargado, False
  LinPres.SetFocus
End Sub

Private Sub btForzarCarDat_Click(Index As Integer)
  Select Case Index
    Case 1: CargarDatosCliente True, False
    Case 2: CargarDatosSubCliente True, False
    Case 4: CargarDatosRuta True
  End Select
End Sub

Private Sub Campo_GotFocus(Index As Integer)
  Dim cad As String, c1 As String, c2 As String
  SelEnt Campo(Index)
  Select Case Index
    Case 0: stBar.Panels(2).text = "Número de pedido de cliente. En blanco se crea un pedido nuevo "
    Case 1
      stBar.Panels(2).text = "Cliente --> <F2> Buscar activos | <F3> Seleccionar activos | <Shift><F2> Buscar todos | <Shift><F3> Seleccionar todos "
      Infor(Index).Height = 1140
    Case 2
      If nomSCm Then c1 = "activos": c2 = "todos" Else c1 = " activas": c2 = "todas"
      cad = UCase(Left(nomSCs, 1)) + Right(nomSCs, Len(nomSCs) - 1) + " --> "
      cad = cad + "<F2> Buscar " + c1 + " | <F3> Seleccionar " + c1 + " | <Shift><F2> Buscar " + c2 + " | <Shift><F3> Seleccionar " + c2
      stBar.Panels(2).text = cad + " "
    Case 3, 5: stBar.Panels(2).text = "Empleado --> <F2> Buscar activos | <F3> Seleccionar activos | <Shift><F2> Buscar todos | <Shift><F3> Seleccionar todos "
    Case 4: stBar.Panels(2).text = "Ruta --> <F2> Buscar | <F3> Seleccionar "
    Case 6: Campo(Index).Height = 2000
    Case 7: stBar.Panels(2).text = "Forma de envío --> <F2> Buscar | <F3> Seleccionar "
    Case 8: stBar.Panels(2).text = "Transporte --> <F2> Buscar| <F3> Seleccionar "
    Case 9: stBar.Panels(2).text = "Nota de aviso --> <F2> Buscar | <F3> Seleccionar "
  End Select
  If Index = 3 Then
    vendedorBLQ = Campo(3).text
  End If
End Sub

Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
  Dim cad As String
  Dim forceBolean As Boolean
  
  If CodMod_PedCli <> "" Then
    forceBolean = False
  Else
    forceBolean = True
  End If
  
  Select Case KeyCode
    Case vbKeyReturn
      If Index <> 6 Then KeyCode = 0
      Select Case Index
        Case 0 To 5, 7 To 9:
          If val(Campo(Index)) <= 0 Then Campo(Index) = "" Else Campo(Index) = Strim(val(Campo(Index)))
            
          
          
        Case 10: Campo(Index) = FNI(val(Campo(Index)))
        Case 11 To 13: Campo(Index) = FND(val(Campo(Index)))
      End Select
      Select Case Index
        Case 0, 9 To 12: Campo(Index + 1).SetFocus
        Case 1
          If Not CargarDatosCliente(forceBolean, True) Then KeyCode = 0: Exit Sub
          PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
          
          '+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
            DatosRiesgo (CLng(Campo(Index)))
      
            Riesgo(1).Caption = FormNum(valriesgo(1), 12, 2, True, True, False)
            Riesgo(3).Caption = FormNum(valriesgo(2), 12, 2, True, True, False)
            Riesgo(0).Caption = FormNum(valriesgo(3), 12, 2, True, True, False)
            Riesgo(2).Caption = FormNum(valriesgo(4), 12, 2, True, True, False)
            Riesgo(4).Caption = FormNum(valriesgo(5), 12, 2, True, True, False)
            Riesgo(5).Caption = FormNum(valriesgo(1) + valriesgo(2) + valriesgo(3) + valriesgo(5), 12, 2, True, True, False)
            Riesgo(6).Caption = FormNum(valriesgo(6), 12, 2, True, True, False)
            '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
         
            If valriesgo(1) + valriesgo(2) + valriesgo(3) + valriesgo(5) - valriesgo(6) > 0 And valriesgo(6) > 0 Then
                MsgBox "AVISO: Este cliente ha excedido el riesgo concedido", vbExclamation
                Lineas.SetFocus
            End If
        
        Case 2
          If ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(Index - 1)), val(Campo(Index))) Then
            ListCampo(Index) = Strim(val(Campo(Index))) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(Index - 1)), val(Campo(Index)))
          Else
            Campo(Index) = "": ListCampo(Index) = ""
          End If
          CargarDatosSubCliente forceBolean, True
          If ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(Index - 1)), val(Campo(Index))) Or _
             Not ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, val(Campo(Index - 1))) Then
            Campo(Index + 1).SetFocus
          Else
            ListCampo(Index).SetFocus
          End If
        Case 3, 5
          If val(Campo(Index)) > 0 And ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(Campo(Index))) Then
            If Index = 3 Then cad = "vendedor" Else cad = "repartidor"
            If Not ComprobarActivo(ttbEmp, val(Campo(Index)), tDocPedCli, cad, CodMod_PedCli) Then
              MsgBox "El empleado seleccionado no está activo", vbExclamation, Me.Caption
              Campo(Index) = "": ListCampo(Index) = ""
              Exit Sub
            Else
              Campo(Index + 1).SetFocus
            End If
          Else
            ListCampo(Index).SetFocus
          End If
        Case 4, 7 To 8
          If ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(Campo(Index))) Then
            Campo(Index + 1).SetFocus
          Else
            ListCampo(Index).SetFocus
          End If
        Case 6, 13
          PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
      End Select
    Case vbKeyF2
      Select Case Index
        Case 1 To 5, 7 To 9: IncBusNOAct = (Shift And vbShiftMask) > 0: Buscar Index: IncBusNOAct = False
        Case 14
            IncBusNOAct = (Shift And vbShiftMask) > 0: Buscar Index: IncBusNOAct = False
            If Campo(14) <> "" Then CargarPedidoCliente Campo(14)
      End Select
    Case vbKeyF3
      Select Case Index
        Case 1 To 5, 7 To 9: IncBusNOAct = (Shift And vbShiftMask) > 0: Seleccionar Index: IncBusNOAct = False
        Case 14
            IncBusNOAct = (Shift And vbShiftMask) > 0: Seleccionar Index: IncBusNOAct = False
            If Campo(14) <> "" Then CargarPedidoCliente Campo(14)
      End Select
  End Select
  
End Sub

Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
  If KeyAscii < 32 Then Exit Sub
  Select Case Index
    Case 0 To 5, 7 To 9: If Not EsNum(KeyAscii) Then KeyAscii = 0: Beep
    Case 10: If Not EsReal(KeyAscii) Then KeyAscii = 0: Beep
    Case 11 To 13: If Not EsUReal(KeyAscii) Then KeyAscii = 0: Beep
  End Select
End Sub

Private Sub Campo_LostFocus(Index As Integer)
  If NoEjecutarLostFocus Then Exit Sub
  Dim i As Integer
  Dim cad As String
  
  Select Case Index
    Case 0 To 5, 7 To 8: If val(Campo(Index)) <= 0 Then Campo(Index) = "" Else Campo(Index) = Strim(val(Campo(Index)))
    Case 6: Campo(Index) = Trim(Campo(Index)): Campo(Index).Height = Campo(0).Height
    Case 10: Campo(Index) = FNI(val(Campo(Index)))
    Case 11 To 13: Campo(Index) = FND(val(Campo(Index)))
  End Select
  Select Case Index
    Case 0: If CodMod_PedCli = "" Then CargarPedidoCliente
    Case 1
        If CodMod_PedCli <> "" Then
            CargarDatosCliente False, False
        Else
            CargarDatosCliente True, False
        End If
        CargarDatCli
        Infor(Index).Height = 330
    Case 2
      If ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(Index - 1)), val(Campo(Index))) Then
        ListCampo(Index) = Strim(val(Campo(Index))) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(Index - 1)), val(Campo(Index)))
      Else
        Campo(Index) = "": ListCampo(Index) = ""
      End If
      If CodMod_PedCli <> "" Then
        CargarDatosSubCliente False, False: CargarDatCli
      Else
        CargarDatosSubCliente True, False: CargarDatCli
      End If
      
    Case 3 To 5, 7 To 9
      If ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(Campo(Index))) Then
        ListCampo(Index) = Strim(val(Campo(Index))) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(Campo(Index)))
      Else
        Campo(Index) = "": ListCampo(Index) = ""
      End If
      Select Case Index
        Case 4
          'If Campo(5) = "" Then  'Ruta --> calcular repartidor
            i = BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "empleado1", tcNUM, val(Campo(Index)))
            If ExistRegistro(congst, nt_Emp, "codigo", tcNUM, i) Then
              Campo(5) = Strim(i): ListCampo(5) = Strim(i) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, i)
            End If
          'End If
        Case 3, 5
          If Index = 3 Then cad = "vendedor" Else cad = "repartidor"
          If Not ComprobarActivo(ttbEmp, val(Campo(Index)), tDocPedCli, cad, CodMod_PedCli) Then
            'linAvis = "El empleado seleccionado no está activo"
            Campo(Index) = "": ListCampo(Index) = ""
          End If
      End Select
  End Select
  If Index = 3 And vendedorBLQ <> "" Then
    Campo(3).text = vendedorBLQ
    ListCampo(Index) = Campo(Index) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(Campo(Index)))
  End If
End Sub

Private Sub Consum_DblClick()
  Select Case Consum.col
    Case 0: VerFichas
    Case Else
      If Consum.Width = WidthPosicionTamaño(Consum.Tag) And Consum.Height = HeightPosicionTamaño(Consum.Tag) Then 'Está en posición normal, lo ampliamos
        Consum.Left = Lineas.Left: Consum.Top = Lineas.Top
        Consum.Height = Me.ScaleHeight - Consum.Top - stBar.Height - 200
        Consum.Width = Me.ScaleWidth - 2 * Consum.Left
        Consum.ZOrder 0
      Else 'Está ampliado, lo disminuimos a tamaño normal
        AplicarPosicionTamaño Consum, Consum.Tag
      End If
      FormatoConsum False
  End Select
End Sub

Private Sub Consum_GotFocus()
    stBar.Panels(3).text = " <A> Insertar artículo "
End Sub

Private Sub Consum_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim i           As Integer
    If UCase(Chr(KeyCode)) = "A" Then
        If cuentaRegistros(congst, basuConsum) > 0 Then
            If Consum.Columns(0) <> "" Then
                Lineas.Row = 0
                While Lineas.Columns(2) <> ""
                    Lineas.Row = Lineas.Row + 1
                Wend
                Lineas.Columns(2) = Consum.Columns(0)
                Lineas.col = 2
                Lineas.SetFocus
                DoEvents
                SendKeys "{ENTER}"
            End If
        End If
    End If
End Sub

Private Sub Consum_LostFocus()
  If Consum.Width <> WidthPosicionTamaño(Consum.Tag) Or Consum.Height <> HeightPosicionTamaño(Consum.Tag) Then 'Está en posición normal, lo ampliamos
    AplicarPosicionTamaño Consum, Consum.Tag
    FormatoConsum False
  End If
End Sub



Private Sub FchCampo_GotFocus(Index As Integer)
  SelEnt FchCampo(Index)
  stBar.Panels(2).text = "<Ins> Fecha actual "
End Sub

Private Sub FchCampo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      Select Case Index
        Case 0: ListCampo(0).SetFocus
      End Select
    Case vbKeyInsert
      Select Case Index
        Case 0: PonFecha
      End Select
  End Select
End Sub

Private Sub FchCampo_LostFocus(Index As Integer)
  If NoEjecutarLostFocus Then Exit Sub
  If FchCampo(Index) = "" Or FchCampo(Index) = Fch0 Then
    PonFecha
  Else
    Dim tmpFechaAdivinar As String
    tmpFechaAdivinar = AdivinarFecha(FchCampo(Index))
    
    If Len(Replace(FchCampo(Index), "_", "")) < 10 Then
        tmpFechaAdivinar = Replace(tmpFechaAdivinar, "-", "/")
        If CDate(tmpFechaAdivinar) < Date Then
            tmpFechaAdivinar = Format(DateAdd("m", 1, CDate(tmpFechaAdivinar)), "dd-mm-yyyy")
        End If
    End If
    
    tmpFechaAdivinar = Replace(tmpFechaAdivinar, "/", "-")
    FchCampo(Index) = tmpFechaAdivinar
    
    Dim yearDif As Integer
    yearDif = CInt(Right(tmpFechaAdivinar, 4)) - Year(Date)
    
    If yearDif > 1 Then
        MsgBox ("No se puede hacer un pedido para dentro de más de un año.")
        PonFecha
    End If
  End If
End Sub

Private Sub Form_Activate()
  Dim pa As Integer
  pa = PermisosAcceso(OpPrg): If pa = 0 Then AccesoProhibido OpPrg: Unload Me: Exit Sub
  SoloLectura = (pa = 1)
  If Inicio Then
    stBar.Panels(1).text = "<F5> Guardar | <Shift+F6> Eliminar | <F7> Nuevo | <F12> Salir "
    If CodigoEnlace <> "" And ExistRegistro(congst, nt_PedCliCab, "codigo", tcTXT, CodigoEnlace) Then
      CargarPedidoCliente CodigoEnlace
      PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
    Else
      IniciarCampos False
      Campo(1).SetFocus
    End If
    Inicio = False
  Else
    Me.Refresh: DoEvents
    Select Case ControlRetorno
      Case 1, 2, 3, 4, 5, 7, 8, 9: Campo(ControlRetorno).SetFocus
      Case 101: PosicionarDG dcReg(101).Recordset, LinPres, 2, True, cLeft, cTop, cRight, cBottom
      Case 102: PosicionarDG dcReg(102).Recordset, UltVenCliArt, 2
      Case 103: PosicionarDG dcReg(103).Recordset, UltVenCli, 2
      Case 105: PosicionarDG dcReg(105).Recordset, Consum, 2
      Case 200: ListCampo(ControlRetorno - 200).SetFocus
      Case Else: PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
    End Select
    ControlRetorno = -1
    Me.Refresh: DoEvents
  End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyF4: KeyCode = 0: VerFichas
    Case vbKeyF5: KeyCode = 0: Guardar
    Case vbKeyF6:
    If Shift = vbShiftMask Then Eliminar
    KeyCode = 0
    Case vbKeyF7: KeyCode = 0: If (Shift And vbShiftMask) = 0 Then Nuevo Else Cancelar
    Case vbKeyF9: If (Shift And vbShiftMask) = 0 Then Desplazar 2 Else Desplazar 1
    Case vbKeyF10: If (Shift And vbShiftMask) = 0 Then Desplazar 3 Else Desplazar 4
    Case vbKeyF12: KeyCode = 0: If Shift And vbCtrlMask Then VerControlActividadDocumento Else Salir
    Case vbKeyEscape: KeyCode = 0: Salir
  End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then KeyAscii = 0
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then KeyCode = 0
End Sub

Private Sub Form_Load()
  Dim cad As String
  Dim nLin As Integer
  Inicio = True
  Me.WindowState = vbMaximized
  horaSiguienteDia = BuscarCampo(congst, nt_ParamEmp, "codigo", tcNUM, "valor", tcNUM, 32)
  If horaSiguienteDia < 0 Or horaSiguienteDia > 24 Then horaSiguienteDia = 6
  DiasConsumo = BuscarCampo(congst, nt_ParamEmp, "codigo", tcNUM, "valor", tcNUM, 33)
  If DiasConsumo < 0 Or DiasConsumo > 999 Then DiasConsumo = 60
  Consum.Caption = "CONSUMOS ACUMULADOS (" + Strim(DiasConsumo) + " últimos días)"
  'Nombre del subcliente
  txtSubCli = UCase(Left(nomSCs, 1)) + Right(nomSCs, Len(nomSCs) - 1)
  'Creamos las tablas basura que emplearemos para el control de las líneas
  basuLin = nomTBasu + "PedCli_Lin_" + Strim(Me.hWnd)
  basuLinPres = nomTBasu + "PedCli_LinPres_" + Strim(Me.hWnd)
  basuLinServ = nomTBasu + "PedCli_LinServ_" + Strim(Me.hWnd)
  basuVenCli = nomTBasu + "PedCli_VenCli_" + Strim(Me.hWnd)
  basuConsum = nomTBasu + "PedCli_Consum_" + Strim(Me.hWnd)
  If ExistTabla(congst, basuLin) Then congst.Execute "DROP TABLE " + basuLin
  If ExistTabla(congst, basuLinPres) Then congst.Execute "DROP TABLE " + basuLinPres
  If ExistTabla(congst, basuLinServ) Then congst.Execute "DROP TABLE " + basuLinServ
  If ExistTabla(congst, basuVenCli) Then congst.Execute "DROP TABLE " + basuVenCli
  cad = "CREATE TABLE " + basuLin + " ("
  cad = cad + "numlin SMALLINT, "                              '00 --> 00
  cad = cad + "numord SMALLINT, "                              '01 --> 01
  cad = cad + "codart VARCHAR(13), "                           '02 --> 02
  cad = cad + "descrip VARCHAR(40), "                          '03 --> 03
  cad = cad + "cajas INTEGER, "                                '04 --> 04
  cad = cad + "unidades DECIMAL(19,5), "   '05 --> 05
  cad = cad + "kilos DECIMAL(19,5), "      '06 --> 06
  cad = cad + "precio DECIMAL(19,5), "     '07 --> 07
  cad = cad + "dtound DECIMAL(19,5), "     '08 --> 08
  cad = cad + "dtopor DECIMAL(9,2), "                          '09 --> 09
  cad = cad + "prcneto DECIMAL(19,5), "    'nn --> 10
  cad = cad + "importe MONEY, "                                '10 --> 11
  cad = cad + "tipiva TINYINT, "                               '11 --> 12
  cad = cad + "cerrado VARCHAR(1), "                           '12 --> 13
  cad = cad + "tipprec VARCHAR(1), "                           '13 --> 14
  cad = cad + "observac VARCHAR(1000), "                       '14 --> 15
  cad = cad + "undcaj DECIMAL(19,5), "                         '15 --> 16
  cad = cad + "kilcaj DECIMAL(19,5), "                         '16 --> 17
  cad = cad + "kilund DECIMAL(19,5), "                         '17 --> 18
  cad = cad + "impesp DECIMAL(19,5), "                         '18 --> 19
  cad = cad + "tipalm VARCHAR(5), "                            '19 --> 20
  cad = cad + "campo_c VARCHAR(1), "                           '20 --> 21
  cad = cad + "campo_u VARCHAR(1), "                           '21 --> 22
  cad = cad + "campo_k VARCHAR(1), "                           '22 --> 23
  cad = cad + "lote_tr VARCHAR(20), "                          '23 --> 24
  cad = cad + "fchcad_tr DATETIME, "                           '24 --> 25
  cad = cad + "codtraz_tr VARCHAR(14))"                        '25 --> 26
  congst.Execute cad
  nLin = BuscarCampo(congst, nt_ParamEmp, "codigo", tcNUM, "valor", tcNUM, 37)
  If nLin <= 0 Then nLin = 100 Else If nLin > 999 Then nLin = 100
  cad = "CREATE TABLE " + basuLinPres + " ("
  cad = cad + "numlin1 SMALLINT, "
  cad = cad + "numlin2 SMALLINT, "
  cad = cad + "codartorig VARCHAR(13), "
  cad = cad + "nomartorig VARCHAR(40), "
  cad = cad + "presprod VARCHAR(3), "
  cad = cad + "nompresprod VARCHAR(30), "
  cad = cad + "sala VARCHAR(3), "
  cad = cad + "nomsala VARCHAR(30), "
  cad = cad + "observac VARCHAR(100))"
  congst.Execute cad
  cad = "CREATE TABLE " + basuLinServ + " ("
  cad = cad + "numlin1 SMALLINT, "
  cad = cad + "numlin2 SMALLINT, "
  cad = cad + "cajas INTEGER, "
  cad = cad + "unidades DECIMAL(19,5), "
  cad = cad + "kilos DECIMAL(19,5), "
  cad = cad + "fecha DATETIME, "
  cad = cad + "codfac VARCHAR(13), "
  cad = cad + "codalb VARCHAR(14), "
  cad = cad + "nlalb SMALLINT)"
  congst.Execute cad
  cad = "CREATE TABLE " + basuVenCli + " ("
  cad = cad + "fecha DATETIME, "
  cad = cad + "dto1 DECIMAL(9,2), "
  cad = cad + "dto2 DECIMAL(9,2), "
  cad = cad + "dto3 DECIMAL(9,2), "
  cad = cad + "numlin SMALLINT, "
  cad = cad + "numord SMALLINT, "
  cad = cad + "codart VARCHAR(13), "
  cad = cad + "descrip VARCHAR(40), "
  cad = cad + "cajas INTEGER, "
  cad = cad + "unidades DECIMAL(19,5), "
  cad = cad + "kilos DECIMAL(19,5), "
  cad = cad + "precio DECIMAL(19,5), "
  cad = cad + "dtound DECIMAL(19,5), "
  cad = cad + "dtopor DECIMAL(9,2), "
  cad = cad + "importe MONEY, "
  cad = cad + "tipprec VARCHAR(1), "
  cad = cad + "prneto DECIMAL(19,5), "
  cad = cad + "lote VARCHAR(20), "
  cad = cad + "fchcad DATETIME, "
  cad = cad + "codfac VARCHAR(13), "
  cad = cad + "codalb VARCHAR(14))"
  congst.Execute cad
  cad = "CREATE TABLE " + basuConsum + " ("
  cad = cad + "codart VARCHAR(13), "
  cad = cad + "descrip VARCHAR(40), "
  cad = cad + "cajas INTEGER, "
  cad = cad + "unidades DECIMAL(19,5), "
  cad = cad + "kilos DECIMAL(19,5), "
  cad = cad + "prmedio DECIMAL(19,5), "
  cad = cad + "importe MONEY, "
  cad = cad + "tipprec VARCHAR(1))"
  congst.Execute cad
End Sub

Private Sub Form_Resize()
  'Anchos columnas
  Dim w1 As Double, w2 As Double
  Dim h1 As Double, h2 As Double, h3 As Double, h4 As Double
  
  On Error Resume Next
  If Me.WindowState = vbMinimized Then Exit Sub
  If Me.WindowState = vbNormal Then
    If Me.Height < 9700 Then Me.Height = 9700
    If Me.Width < 15200 Then Me.Width = 15200
  End If
  'Datos cliente
  DatCli.Width = Me.ScaleWidth - DatCli.Left
  'Distribuimos los anchos de las dos columnas
  w2 = Me.ScaleWidth - 300
  w1 = Int(1.9 * w2 / 3): w2 = w2 - w1
  Lineas.Width = w1
  LinPres.Width = w1
  UltVenCliArt.Width = w1
  UltVenCli.Width = w1
  LinServ.Width = w2
  Consum.Width = w2
  'Distribuimos los altos de la primera columna
  h4 = Me.ScaleHeight - Lineas.Top - 400 - stBar.Height
  If h4 < 8000 Then
    h1 = Int(3 * h4 / 6): h2 = Int(h4 / 6): h3 = h2
  ElseIf h4 < 10000 Then
    h1 = Int(7 * h4 / 14): h2 = Int(2 * h4 / 14): h3 = Int(2 * h4 / 14)
  Else
    h1 = Int(8 * h4 / 15): h2 = Int(2 * h4 / 15): h3 = Int(2 * h4 / 15)
  End If
  h4 = h4 - h1 - h2 - h3
  'Asignamos valores calculdos
  With Lineas
    .Left = 100
    .Height = h1
    .Width = w1
  End With
  With LinPres
    .Left = 100
    .Top = Lineas.Top + Lineas.Height + 100
    .Height = h2
    .Width = w1
  End With
  With UltVenCliArt
    .Left = 100: .Top = LinPres.Top + LinPres.Height + 100
    .Height = h3: .Width = w1
  End With
  With UltVenCli
    .Left = 100: .Top = UltVenCliArt.Top + UltVenCliArt.Height + 100
    .Height = h4: .Width = w1
  End With
  'Distribuimos los altos de la segunda columna
  h2 = Me.ScaleHeight - Lineas.Top - 300 - recRsgCli.Height - stBar.Height
  If h2 < 6000 Then
    h1 = Int(h2 / 4)
  Else
    h1 = Int(h2 / 5)
  End If
  h2 = h2 - h1
  'Asignamos valores calculdos
  With LinServ
    .Left = Lineas.Left + Lineas.Width + 100: .Top = Lineas.Top
    .Height = h1: .Width = w2
  End With
  With Consum
    .Left = LinServ.Left: .Top = LinServ.Top + LinServ.Height + 100
    .Height = h2: .Width = w2
  End With
  With recStkArt
    .Left = Lineas.Left + Lineas.Width + 100: .Top = Consum.Top + Consum.Height + 100
  End With
  With recRsgCli
    .Left = recStkArt.Left + recStkArt.Width + 100: .Top = recStkArt.Top
  End With
  btCargarPresCom.Top = LinPres.Top
  btCargarPresCom.Left = LinPres.Left + LinPres.Width - btCargarPresCom.Width
  Me.Refresh
  'Calculamos ancho columnas
  Select Case Me.ScaleWidth
    Case 0 To 17000: wB = 1: wA = 0
    Case 17001 To 18000: wB = 1.05: wA = 0
    Case 18001 To 19000: wB = 1.1: wA = 300
    Case 19001 To 20000: wB = 1.1: wA = 400
    Case 20001 To 21000: wB = 1.15: wA = 500
    Case 21001 To 22000: wB = 1.15: wA = 600
    Case 22001 To 23000: wB = 1.2: wA = 700
    Case 23001 To 24000: wB = 1.2: wA = 800
    Case 24001 To 26000: wB = 1.25: wA = 900
    Case Else: wB = 1.25: wA = 1000
  End Select
  FormatoLineas (Not Inicio)
  FormatoLinPres (Not Inicio)
  FormatoUltVenCliArt (Not Inicio)
  FormatoUltVenCli (Not Inicio)
  FormatoLinServ (Not Inicio)
  FormatoConsum (Not Inicio)
  If Not Inicio Then
    If Me.ActiveControl.Name = Lineas.Name Then
      MarcoCursorPosicion cLeft, cTop, cRight, cBottom, Lineas
    ElseIf Me.ActiveControl.Name = LinPres.Name Then
      MarcoCursorPosicion cLeft, cTop, cRight, cBottom, LinPres
    End If
  End If
  'Guardamos en TAG los datos de posición y tamaño para gestionar la ampliación de las listas
  UltVenCliArt.Tag = PosicionTamaño(UltVenCliArt)
  UltVenCli.Tag = PosicionTamaño(UltVenCli)
  Consum.Tag = PosicionTamaño(Consum)
  On Error GoTo 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  Dim elem As Variant
  Dim cad As String
  If CodMod_PedCli <> "" Then 'Desbloqueamos los pedidos de obtención
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  Set Lineas.DataSource = Nothing
  Set LinServ.DataSource = Nothing
  Set LinPres.DataSource = Nothing
  Set Consum.DataSource = Nothing
  Set UltVenCliArt.DataSource = Nothing
  Set UltVenCli.DataSource = Nothing
  For Each elem In dcReg: dcReg(elem.Index).Recordset.Close: Next
  If ExistTabla(congst, basuLin) Then congst.Execute "DROP TABLE " + basuLin
  If ExistTabla(congst, basuLinPres) Then congst.Execute "DROP TABLE " + basuLinPres
  If ExistTabla(congst, basuLinServ) Then congst.Execute "DROP TABLE " + basuLinServ
  If ExistTabla(congst, basuVenCli) Then congst.Execute "DROP TABLE " + basuVenCli
  If ExistTabla(congst, basuConsum) Then congst.Execute "DROP TABLE " + basuConsum
  'Mirar si se han creado archivos en la carpeta de trabajo
  On Error GoTo cont
  If Len(basuLin) > Len(nomTBasu) Then Kill basuLin + "*"
  If Len(basuLinPres) > Len(nomTBasu) Then Kill basuLinPres + "*"
  If Len(basuLinServ) > Len(nomTBasu) Then Kill basuLinServ + "*"
  If Len(basuVenCli) > Len(nomTBasu) Then Kill basuVenCli + "*"
  If Len(basuConsum) > Len(nomTBasu) Then Kill basuConsum + "*"
cont:
  On Error GoTo 0
End Sub

Private Sub Infor_GotFocus(Index As Integer)
  Select Case Index
    Case 1: Infor(Index).Height = 1140
  End Select
End Sub

Private Sub Infor_LostFocus(Index As Integer)
  If NoEjecutarLostFocus Then Exit Sub
  Select Case Index
    Case 1: Infor(Index).Height = 330
  End Select
End Sub



'Comprobar que los datos de cada columna son correcto
'************************************************************************************************************************************
'Cuando una columna lleva números con decimales, tenemos que escribirlos con la configuración regional (FormNumI,FNUI,FNKI,FNPI,FNII)
'antes que se guarden, porque si lo hacemos con el punto(.) y en la configuración regional está seleccionada la coma(,)
'como separador de miles, entonces no lee bien los decimales
'************************************************************************************************************************************
Private Sub Lineas_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  Dim cad As String
  Dim nl As Integer
  Dim mr As Boolean
  
  RellenarCampos_Linea
  'Comprobar la coherencia de los datos introducidos
  Select Case ColIndex
    Case 2 'Código artículo
      If Lineas.text <> "" Then
        If FiltraCdgAlfNum(Lineas.text) <> Lineas.text Then
          Cancel = True: Lineas.text = FiltraCdgAlfNum(Lineas.text)
        End If
        If Len(Lineas.text) > 13 Then
          Cancel = True: Lineas.text = Left(Lineas.text, 13)
        End If
      End If
    Case 4 'Cajas
      If Abs(val(Lineas.text)) > 99999 Then
        Cancel = True: Lineas.text = ""
      ElseIf Lineas.text <> Strim(val(Lineas.text)) Then
        Cancel = True: Lineas.text = Strim(val(Lineas.text))
      End If
    Case 5 'Unidades
      If Lineas.text <> FNUI(VVal(Lineas.text)) Then
        Cancel = True: Lineas.text = FNUI(VVal(Lineas.text))
      End If
    Case 6 'kilos
      If Lineas.text <> FNKI(VVal(Lineas.text)) Then
        Cancel = True: Lineas.text = FNKI(VVal(Lineas.text))
      End If
    Case 7, 8 'Precio, Dto.Und.
      If Lineas.text <> FNPI(VVal(Lineas.text)) Then
        Cancel = True: Lineas.text = FNPI(VVal(Lineas.text))
      End If
    Case 9 '%Dto
      If Lineas.text <> FNDI(VVal(Lineas.text)) Then
        Cancel = True: Lineas.text = FNDI(VVal(Lineas.text))
      End If
    Case 11 'Importe
      If Lineas.text <> FNII(VVal(Lineas.text)) Then
        Cancel = True: Lineas.text = FNII(VVal(Lineas.text))
      End If
    Case 12 'Tip.IVA
      If val(Lineas.text) < 0 Or val(Lineas.text) > 9 Then
        Cancel = True: Lineas.text = "1"
      ElseIf Lineas.text <> Strim(val(Lineas.text)) Then
        Cancel = True: Lineas.text = Strim(val(Lineas.text))
      End If
    Case 13
      If UCase(Trim(Lineas.text)) = Lineas.text Then
        Cancel = True: Lineas.text = UCase(Trim(Lineas.text))
      End If
      If Lineas.text <> "S" And Lineas.text <> "N" Then
        Cancel = True: Lineas.text = "N"
      End If
  End Select
  'Si esta linea tiene servido, pedido de obtención o transformación
  '--> no dejamos modificar el artículo, cajas, unidades, kilo --> que hagan otra línea
  Select Case ColIndex
    Case 2, 4, 5, 6
      If CodMod_PedCli <> "" Then
        nl = val(Lineas.Columns(0).text)
        Select Case ColIndex
          Case 2: cad = BuscarCampo2(congst, nt_PedCliLin, "codigo", tcTXT, "numlin", tcNUM, "codart", tcTXT, CodMod_PedCli, nl)
          Case 4: cad = Strim(BuscarCampo2(congst, nt_PedCliLin, "codigo", tcTXT, "numlin", tcNUM, "cajas", tcNUM, CodMod_PedCli, nl))
          Case 5: cad = FNUI(BuscarCampo2(congst, nt_PedCliLin, "codigo", tcTXT, "numlin", tcNUM, "unidades", tcUND, CodMod_PedCli, nl))
          Case 6: cad = FNKI(BuscarCampo2(congst, nt_PedCliLin, "codigo", tcTXT, "numlin", tcNUM, "kilos", tcKIL, CodMod_PedCli, nl))
        End Select
        If Lineas.text <> cad Then
          mr = False
          Do
            If ExistRegistro2(congst, nt_PedCliLinSer, "codigo", tcTXT, "numlin1", tcNUM, CodMod_PedCli, nl) Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, nl, "T") Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, nl, "E") Then Exit Do
            If ExistRegistro2(congst, nt_TransCab, "codpedcli", tcTXT, "nlpedcli", tcNUM, CodMod_PedCli, nl) Then Exit Do
            mr = True: Exit Do
          Loop
          If Not mr Then Cancel = True: Lineas.text = cad: Exit Sub
        End If
      End If
    Case 10 'Precio neto --> dtound = precio - prcnet * 100 / (100-dtopor)
      Lineas.Columns(8).value = RdP(VVal(Lineas.Columns(7).text) - VVal(Lineas.text) * 100 / (100 - VVal(Lineas.Columns(9).text)))
  End Select
End Sub

Private Sub Lineas_BeforeUpdate(Cancel As Integer)
  RellenarCampos_Linea
  DoEvents
End Sub


Private Sub Lineas_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, Lineas
End Sub

Private Sub Lineas_GotFocus()
  Dim i As Integer
  stBar.Panels(3).text = "<F11> Eliminar línea | <Shift><F11> Insertar línea | <Ins> Presentaciones / Manipulaciones "
  For i = Lineas.SelBookmarks.Count - 1 To 0 Step -1: Lineas.SelBookmarks.Remove i: Next
End Sub

Private Sub Lineas_KeyDown(KeyCode As Integer, Shift As Integer)

  If dcReg(100).Recordset.BOF Or dcReg(100).Recordset.EOF Then dcReg(100).Recordset.AddNew
  Dim cad As String, ArtIni As String
  Dim bm As Variant
  Dim nl As Integer, nor As Integer, i As Integer
  Dim mr As Boolean
  Dim rs As Recordset
  If KeyCode = vbKeyF9 And Shift = 4 Then
    guardarAnchosControl Lineas, Me.Name, Lineas.Name
  End If
  
  DataGridReturn = False
  Select Case KeyCode
    Case vbKeyReturn, vbKeyTab
      Select Case Lineas.col
        Case 2: ArtIni = BuscarCampo(congst, basuLin, "numlin", tcNUM, "codart", tcTXT, val(Lineas.Columns(0).text))
        Case Else: ArtIni = ""
      End Select
      Lineas.EditActive = False
      If val(Lineas.Columns(0).text) = 0 Or val(Lineas.Columns(1).text) = 0 Then RellenarCampos_Linea
      Select Case Lineas.col
        Case 2 'Artículo --> buscar datos del artículo
          '- El artículo ha cambiado --> Actualizar datos
          '- El artículo NO ha cambiado
          '     Pedido nuevo --> Actualizar datos
          '     Pedido existente --> NO actualizar datos
          If ArtIni <> Lineas.text Or CodMod_PedCli = "" Or Lineas.text = "" Then
            Lineas.text = ActualizarDatosArticulo(Lineas.text, True, mr)
            If mr Then KeyCode = 0: Exit Sub
          End If
          i = ComprobarPrecios
          If i > 0 Then KeyCode = 0: PosicionarDG dcReg(100).Recordset, Lineas, i, True, cLeft, cTop, cRight, cBottom
        Case 4 'Cajas --> calcular unidades
          If Lineas.Columns(5).text = "" Then
            If Lineas.Columns(21).text <> "N" Then 'Entra en la columna de unidades
              If VVal(Lineas.Columns(15).text) > 0 Then
                Lineas.Columns(5).value = RdU(VVal(Lineas.text) * VVal(Lineas.Columns(15).text))
              End If
            End If
            'Rober código añadido
            If Lineas.Columns(16).text <> "" Then
                If Lineas.Columns(5).text = "" Then Lineas.Columns(5).value = RdU(VVal(Lineas.Columns(4).text) * VVal(Lineas.Columns(16).text))
            End If
            'Fin código añadido
          End If
        Case 5, 6, 7, 8, 9, 10
          i = ComprobarPrecios
          If i > 0 Then KeyCode = 0: PosicionarDG dcReg(100).Recordset, Lineas, i, True, cLeft, cTop, cRight, cBottom
      End Select
      mr = False
      'Desplazamientos: dejamos que los controle el RowColChange
      'Inicalmente cuando el artículo tenía un artículo origen, se pasaba automáticamente a presentaciones
      '18-11-13 (José Luis Pina) --> Solo accederán a la zona de presentaciones cuando lo pidan con la tecla <INSERT>, nunca automáticamente
      '28-11-13 (Comerciales) -----> Acceder a la zona de presentaciones automáticamente cuando el artículo tiene origen y
      '                              el código tiene formato: xx4xx o xx5xx o xx7xx
      Select Case Lineas.col
        
 'CARLOS
        Case 15, 10 'observaciones
           
            
            cad = "SELECT * FROM " + nt_ArtOrig + " WHERE codigo = " + cadSQL(Lineas.Columns(2))
            Set rs = New Recordset
            rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
            If Not rs.EOF Then
              If CInt(rs!transautom) = 1 And _
              ExistRegistro(congst, nt_ArtOrig, "codigo", tcTXT, Lineas.Columns(2).text) Then
               mr = True
              Else
               mr = False
              End If
            End If
            rs.Close: Set rs = Nothing
            
   
          
          'If Lineas.Columns(2).Text Like "[0-9][0-9][457][0-9][0-9]" And _
          '  ExistRegistro(conGst, nt_ArtOrig, "codigo", tcTXT, Lineas.Columns(2).Text) Then 'Presentciones --> existe artículo origen
          '  mr = True
          'End If
      End Select
      If mr Then
        KeyCode = 0: PasarDeLineasAPresentacion
      Else
        If KeyCode = vbKeyReturn Then KeyCode = vbKeyTab: DataGridReturn = True
        Lineas.SetFocus
      End If
    Case vbKeyF2 'Buscar
      Lineas.EditActive = False: DoEvents
      Select Case Lineas.col
        Case 2, 3 'Artículo
          btBuscar.Titulo = "Buscar artículos"
          btBuscar.OrigenDatos = OrigenDatos
          Set btBuscar.conexion = congst
          btBuscar.Tabla = nt_Artic
          btBuscar.CampoCod0 = "codigo"
          btBuscar.CampoCod1 = ""
          btBuscar.CampoBus = "nombre"
          If (Shift And vbShiftMask) = 0 Then
            btBuscar.Condiciones = "activo = 'S'"
          Else
            btBuscar.Condiciones = ""
          End If
          btBuscar.CamposAdicionales = "anotac, pvp1"
          btBuscar.formato = "|>Código|<Nombre del artículo" + Space(40) + "|<Anotaciones" + Space(20) + "|>P.V.P. 1" + Space(5)
          btBuscar.Buscar
          If btBuscar.CodRet0 <> "" Then
            Lineas.Columns(2).value = btBuscar.CodRet0
            Lineas.Columns(3).value = btBuscar.NomCod
            Lineas.SetFocus: SendKeys "{ENTER}"
          End If
        Case 12
          btBuscar.Titulo = "Buscar tipos de IVA"
          btBuscar.OrigenDatos = OrigenDatos
          Set btBuscar.conexion = congst
          btBuscar.Tabla = nt_TipIVA
          btBuscar.CampoCod0 = "codigo"
          btBuscar.CampoCod1 = ""
          btBuscar.CampoBus = "nombre"
          btBuscar.CamposAdicionales = ""
          btBuscar.Condiciones = ""
          btBuscar.formato = "|>Código|<Tipo de I.V.A." + Space(50)
          btBuscar.Buscar
          If btBuscar.CodRet0 <> "" Then
            Lineas.Columns(12).value = btBuscar.CodRet0
            Lineas.SetFocus: SendKeys "{ENTER}"
          End If
      End Select
    Case vbKeyF3 'Seleccionar
      Lineas.EditActive = False
      Select Case Lineas.col
        Case 2, 3 'Artículo
          btSelec.OrigenDatos = origenDatosSQL
          Set btSelec.conexion = congst
          btSelec.Titulo = "Seleccione un artículo"
          btSelec.formato = "|>Código|<Nombre del artículos" + Space(30) + "|<Anotaciones|>PVP1" + Space(10)
          cad = "SELECT codigo, nombre, anotac, pvp1 FROM " + nt_Artic
          If (Shift And vbShiftMask) = 0 Then cad = cad + " WHERE activo = 'S'"
          cad = cad + " ORDER BY codigo"
          btSelec.SQLSelect = cad
          If btSelec.Buscar Then
            If btSelec.Campo(1) <> "" Then
              Lineas.Columns(2).value = btSelec.Campo(1)
              Lineas.Columns(3).value = btSelec.Campo(2)
              Lineas.SetFocus: SendKeys "{ENTER}"
            End If
          End If
          DoEvents: SendKeys "", True: DoEvents
        Case 12 'Tipo de IVA
          btSelec.OrigenDatos = origenDatosSQL
          Set btSelec.conexion = congst
          btSelec.Titulo = "Seleccione un tipo de IVA"
          btSelec.formato = "|>Código|<Tipo de I.V.A." + Space(30)
          cad = "SELECT codigo, nombre FROM " + nt_TipIVA + " ORDER BY codigo"
          btSelec.SQLSelect = cad
          If btSelec.Buscar Then
            If btSelec.Campo(1) <> "" Then
              Lineas.Columns(12).value = btSelec.Campo(1)
              Lineas.SetFocus: SendKeys "{ENTER}"
            End If
          End If
          DoEvents: SendKeys "", True: DoEvents
      End Select
    Case vbKeyF4
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      If Not LineaVacia(Lineas) Then
        bm = dcReg(100).Recordset.Bookmark
        dcReg(100).Recordset.Save
        dcReg(100).Recordset.Bookmark = bm
      End If
      Lineas.SetFocus
      VerFichas
    Case vbKeyF5
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      Guardar
    Case vbKeyF6
      If Shift = vbShiftMask Then
        Lineas.EditActive = False: DoEvents: KeyCode = 0
        Eliminar
      End If
    Case vbKeyF7
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      If (Shift And vbShiftMask) = 0 Then Nuevo Else Cancelar
    Case vbKeyF9, vbKeyF10: KeyCode = 0 'No desplazamos pedidos desde lineas para evitar errores
    Case vbKeyF11
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      If (Shift And vbShiftMask) = 0 Then 'Borrar línea
        On Error Resume Next
        nl = val(Lineas.Columns(0).text)
        If err.number > 0 Then err.Clear: On Error GoTo 0: Exit Sub
        On Error GoTo 0
        If CodMod_PedCli <> "" And nl > 0 Then
          mr = False
          Do
            If ExistRegistro2(congst, nt_PedCliLinSer, "codigo", tcTXT, "numlin1", tcNUM, CodMod_PedCli, nl) Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, nl, "T") Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, nl, "E") Then Exit Do
            If ExistRegistro2(congst, nt_TransCab, "codpedcli", tcTXT, "nlpedcli", tcNUM, CodMod_PedCli, nl) Then Exit Do
            mr = True: Exit Do
          Loop
          If Not mr Then
            cad = "No se puede anular esta línea porque tiene lineas servidas, pedidos de transformación en curso o transformaciones asociadas."
            MsgBox cad, vbExclamation, Me.Caption
            Exit Sub
          End If
        End If
        cad = "¿Desea borrar la línea?"
        If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        nor = val(Lineas.Columns(1).text)
        congst.Execute "DELETE FROM " + basuLin + " WHERE numlin = " + Strim(nl)
        congst.Execute "DELETE FROM " + basuLinPres + " WHERE numlin1 = " + Strim(nl)
        'No borramos basuLinServ porque si la podemos borrar es porque no tiene nada servido
        congst.Execute "UPDATE " + basuLin + " SET numord = numord - 1 WHERE numord > " + Strim(nor)
        dcReg(100).Refresh: Lineas.Refresh
        dcReg(101).Refresh: LinPres.Refresh
        cad = "SELECT TOP 1 numord FROM " + basuLin + " WHERE numord > " + Strim(nor) + " ORDER BY numord"
        Set rs = New Recordset
        rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
        nor = 0: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!NumOrd) Then nor = rs!NumOrd
        rs.Close: Set rs = Nothing
        If nor > 0 Then dcReg(100).Recordset.Find "numord = " + Strim(nor)
        Lineas.SetFocus: SendKeys " ", True: DoEvents: Lineas.SetFocus
      Else 'Insertar línea
        On Error Resume Next
        nor = val(Lineas.Columns(1).text)
        If err.number > 0 Then err.Clear: On Error GoTo 0: Exit Sub
        On Error GoTo 0
        cad = "¿Desea insertar una línea?"
        If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        If Not LineaVacia(Lineas) Then
          bm = dcReg(100).Recordset.Bookmark
          dcReg(100).Recordset.Save
          dcReg(100).Recordset.Bookmark = bm
        End If
        cad = "SELECT MAX(numlin) as numlin FROM " + basuLin
        Set rs = New Recordset
        rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
        nl = 1: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!numlin) Then nl = rs!numlin + 1
        rs.Close: Set rs = Nothing
        If nor = 1 Or ExistRegistro(congst, basuLin, "numord", tcNUM, nor - 1) Then
          congst.Execute "UPDATE " + basuLin + " SET numord = numord + 1 WHERE numord >= " + Strim(nor)
        Else
          nor = nor - 1
        End If
        cad = "INSERT INTO " + basuLin + " (numlin, numord) VALUES ("
        cad = cad + Strim(nl) + ", " + Strim(nor) + ")"
        congst.Execute cad
        cad = "INSERT INTO " + basuLinPres + " (numlin1, numlin2) VALUES (" + Strim(nl) + ", "
        For i = 1 To 10: congst.Execute cad + Strim(i) + ")": Next
        dcReg(100).Refresh: Lineas.Refresh
        dcReg(100).Recordset.Find "numord = " + Strim(nor)
        dcReg(101).Refresh: LinPres.Refresh
        Lineas.SetFocus: SendKeys " ", True: DoEvents: Lineas.SetFocus
      End If
    Case vbKeyF12
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      If Shift And vbCtrlMask Then VerControlActividadDocumento Else Salir
    Case vbKeyEscape
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      Salir
    Case vbKeyInsert
      Lineas.EditActive = False: DoEvents: KeyCode = 0
      PasarDeLineasAPresentacion
  End Select
End Sub

Private Sub Lineas_KeyPress(KeyAscii As Integer)
  If KeyAscii < 32 Then Exit Sub
  Select Case Lineas.col
    Case 2: KeyAscii = EsCarCdgAlfNum(KeyAscii)
    Case 4: If Not EsEntero(KeyAscii) Then Beep: KeyAscii = 0
    Case 5, 6, 7, 8, 9, 10, 11: If Not EsReal(KeyAscii) Then Beep: KeyAscii = 0
    Case 12: If Not EsNum(KeyAscii) Then Beep: KeyAscii = 0
    Case 13: KeyAscii = Asc(UCase(Chr(KeyAscii))): If Chr(KeyAscii) <> "S" Then KeyAscii = Asc("N")
  End Select
End Sub

Private Sub Lineas_LostFocus()
  If NoEjecutarLostFocus Then Exit Sub
  stBar.Panels(3).text = ""
  MarcoCursorVisible cLeft, cTop, cRight, cBottom, False
End Sub

Private Sub Lineas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

  On Error GoTo Final
  If Me.ActiveControl.Name <> Lineas.Name Then Exit Sub
  If dcReg(100).Recordset.BOF Or dcReg(100).Recordset.EOF Then Exit Sub
  On Error GoTo 0
  Dim mr As Boolean
  Dim i As Integer

  mr = False
  If DataGridReturn Then
    DataGridReturn = False
    Select Case LastCol
      Case 2 'Artículo
        If Lineas.Columns(2).text = "" Then
          Lineas.col = 3: mr = True
        ElseIf Lineas.Columns(21).text <> "N" Then
          Lineas.col = 4: mr = True
        ElseIf Lineas.Columns(22).text <> "N" Then
          Lineas.col = 5: mr = True
        ElseIf Lineas.Columns(23).text <> "N" Then
          Lineas.col = 6: mr = True
        ElseIf Lineas.Columns(7).text = "" Then
          Lineas.col = 7: mr = True
        Else
          Lineas.col = 15: mr = True
        End If
      Case 4 'Cajas
        If Lineas.Columns(22).text <> "N" Then
          Lineas.col = 5: mr = True
        ElseIf Lineas.Columns(23).text <> "N" Then
          Lineas.col = 6: mr = True
        ElseIf Lineas.Columns(7).text = "" Then
          Lineas.col = 7: mr = True
        Else
          Lineas.col = 10: mr = True
        End If
      Case 5 'Unidades
        If Lineas.Columns(23).text <> "N" Then
          Lineas.col = 6: mr = True
        ElseIf Lineas.Columns(7) = "" Then
          Lineas.col = 7: mr = True
        Else
          Lineas.col = 10: mr = True
        End If
      Case 6 'kilos
        If Lineas.Columns(7) = "" Then
          Lineas.col = 7: mr = True
        Else
          Lineas.col = 10: mr = True
        End If
      Case 7 'precio
        Lineas.col = 15: mr = True
      Case 10 'prcneto
        Lineas.col = 2
        Lineas.Row = Lineas.Row + 1: mr = True
    End Select
  End If
  If Not mr Then
    ComprobarPosCol Lineas, LastCol, 2, 15
    'Comprobar columnas de cajas, unidades y kilos si se entra o no en función de la definición del artículo
'--------------------------------------------------------------------------------------------------------
'Si queremos que los returns salten los campos pero que nos deje entrar en ellos, comentando lo siguiente
'Si dejamos activas las siguientes lineas, no nos dejará entrar

'    Do
'      Select Case Lineas.col
'        Case 4, 5, 6
'          If Lineas.Columns(16 + Lineas.col).text <> "N" Then Exit Do
'          If LastCol < Lineas.col Then Lineas.col = Lineas.col + 1 Else Lineas.col = Lineas.col - 1
'          ComprobarPosCol Lineas, LastCol, 2, 15
'        Case Else: Exit Do
'      End Select
'    Loop
'--------------------------------------------------------------------------------------------------------
  End If
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, Lineas
  'Automatizar valores
  Select Case Lineas.col
    Case 5
      On Error Resume Next
      If Lineas.Columns(5).text = "" Then Lineas.Columns(5).value = RdU(VVal(Lineas.Columns(4).text) * VVal(Lineas.Columns(16).text))
      If Error.number > 0 Then Error.Clear: On Error GoTo 0: Exit Sub
    Case 13
      Lineas.col = 14
  End Select
  Select Case Lineas.col
    Case 1: stBar.Panels(2).text = "Número de orden de la línea dentro del pedido "
    Case 2, 3: stBar.Panels(2).text = "Artículo --> <F2> Buscar activos | <F3> Seleccionar activos | <Shift><F2> Buscar todos | <Shift><F3> Seleccionar todos "
    Case 4: stBar.Panels(2).text = "Cajas "
    Case 5: stBar.Panels(2).text = "Unidades "
    Case 6: stBar.Panels(2).text = "Kilos "
    Case 7: stBar.Panels(2).text = "Precio "
    Case 8: stBar.Panels(2).text = "Descuento unitario "
    Case 9: stBar.Panels(2).text = "% Descuento "
    Case 10: stBar.Panels(2).text = "Precio neto "
    Case 11: stBar.Panels(2).text = "Importe "
    Case 12: stBar.Panels(2).text = "Tipo de IVA --> <F2> Buscar | <F3> Seleccionar "
    Case 13: stBar.Panels(2).text = "Cerrado: 'S' / 'N' "
    Case 14: stBar.Panels(2).text = "Precio por: <U>nidades / <K>ilos "
    Case 15: stBar.Panels(2).text = "Observaciones de línea "
  End Select
  On Error GoTo Final
  Lineas.SetFocus
  If Linea_Cargada <> val(Lineas.Columns(0).text) Then
    Linea_Cargada = val(Lineas.Columns(0).text)
    CargarLinPres
    CargarLinServ
    CargarUltVenCliArt
    Lineas.SetFocus
  End If
  If Articulo_Cargado <> Lineas.Columns(2).text Then
    Articulo_Cargado = Lineas.Columns(2).text
    PonStock
    CargarUltVenCliArt
    Lineas.SetFocus
  End If
Final:
  On Error GoTo 0
End Sub

Private Sub Lineas_RowResize(Cancel As Integer)
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, Lineas
End Sub

'Comprobar que los datos de cada columna son correctos
'************************************************************************************************************************************
'Cuando una columna lleva números con decimales, tenemos que escribirlos con la configuración regional (FormNumI,FNUI,FNKI,FNPI,FNII)
'antes que se guarden, porque si lo hacemos con el punto(.) y en la configuración regional está seleccionada la coma(,)
'como separador de miles, entonces no lee bien los decimales
'************************************************************************************************************************************
Private Sub LinPres_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  Dim cad As String
  Dim rs As Recordset
    
  'Comprobar la coherencia de los datos introducidos
  Select Case ColIndex
    Case 2 'Artículo
      If LinPres.text <> "" Then
        cad = FiltraCdgAlfNum(LinPres.text)
        If cad <> "" And cad = Articulo_Cargado Then
          cad = "": Cancel = True: LinPres.text = cad
          stBar.Panels(3).text = "** No se puede indicar como artículo origen el mismo artículo **"
        End If
        If cad <> LinPres.text Then Cancel = True: LinPres.text = cad
        If Len(cad) > 13 Then Cancel = True: LinPres.text = Left(cad, 13)
      End If
    Case 4, 6 'Código de presentación y de sala --> alfanumérico de 3
      If LinPres.text <> "" Then
        If FiltraCdgAlfNum(LinPres.text) <> LinPres.text Then
          Cancel = True: LinPres.text = FiltraCdgAlfNum(LinPres.text)
        End If
        If Len(LinPres.text) > 3 Then
          Cancel = True: LinPres.text = Left(LinPres.text, 3)
        End If
      End If
  End Select
  'Automatizar datos
  Select Case ColIndex
    Case 2 'Artículo
      If LinPres.text = BuscarCampo(congst, basuLin, "numlin", tcNUM, "codart", tcTXT, Linea_Cargada) Then
        Cancel = True: LinPres = ""
        LinPres.Columns(3).value = ""
      Else
        cad = "SELECT nombre FROM " + nt_Artic + " WHERE codigo = " + cadSQL(LinPres.text)
        Set rs = New Recordset
        rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
        If Not rs.BOF And Not rs.EOF Then
          LinPres.Columns(3).value = rs!Nombre
        Else
          Cancel = True: LinPres.text = ""
        End If
        rs.Close: Set rs = Nothing
      End If
    Case 4 'Presentación --> buscar datos de la presentación
      cad = "SELECT p.nombre as nompres, p.sala, s.nombre as nomsal FROM "
      cad = cad + nt_PresProd + " p INNER JOIN " + nt_SalTrab + " s ON p.sala = s.codigo WHERE "
      cad = cad + "p.codigo = " + cadSQL(LinPres.text)
      If Left(LinPres.text, 2) = "MP" Then
        LinPres.Columns(2).value = Lineas.Columns(2)
        LinPres.Columns(3).value = Lineas.Columns(3)
      End If
      Set rs = New Recordset
      rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
      If Not rs.BOF And Not rs.EOF Then
        LinPres.Columns(5).value = rs!nompres
        LinPres.Columns(6).value = rs!Sala
        LinPres.Columns(7).value = rs!nomsal
      Else
        Cancel = True: LinPres.text = ""
      End If
      rs.Close: Set rs = Nothing
    Case 6 'Sala
      cad = "SELECT * FROM " + nt_SalTrab + " WHERE codigo = " + cadSQL(LinPres.text)
      Set rs = New Recordset
      rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
      If Not rs.BOF And Not rs.EOF Then
        LinPres.Columns(7).value = rs!Nombre
      Else
        Cancel = True: LinPres.text = ""
      End If
      rs.Close: Set rs = Nothing
  End Select
End Sub

Private Sub LinPres_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, LinPres
End Sub

Private Sub LinPres_GotFocus()
  stBar.Panels(3).text = "<F11> Eliminar línea | <Shift><F11> Insertar línea | <Ins> Lineas pedido "
End Sub

Private Sub LinPres_KeyDown(KeyCode As Integer, Shift As Integer)
  Dim cad As String, c1 As String, c2 As String
  Dim bm As Variant
  Dim mr As Boolean
  Dim nl2 As Integer, i As Integer
  
  Select Case KeyCode
    Case vbKeyReturn
      Select Case LinPres.col
        Case 2
          If FiltraCdgAlfNum(LinPres.text) = Articulo_Cargado And Left(LinPres.Columns(4), 2) <> "MP" Then
            LinPres.text = "": KeyCode = 0
            MsgBox "No se puede emplear como artículo origen el mismo artículo", vbExclamation, Me.Caption
            LinPres.SetFocus
            Exit Sub
          End If
      End Select
      LinPres.EditActive = False
      Select Case LinPres.col
        Case 2
          If LinPres.text = "" Then
            KeyCode = 0
            If Not LineaVacia(LinPres) Then
              bm = dcReg(101).Recordset.Bookmark
              dcReg(101).Recordset.Save
              dcReg(101).Recordset.Bookmark = bm
            End If
            dcReg(100).Recordset.MoveLast
            Lineas.Row = Lineas.Row + 1
            PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
            Exit Sub
          End If
      End Select
      KeyCode = vbKeyTab
    Case vbKeyF2 'Buscar
      LinPres.EditActive = False
      Select Case LinPres.col
        Case 2, 3 'Artículo
          btBuscar.Titulo = "Buscar artículos"
          btBuscar.OrigenDatos = OrigenDatos
          Set btBuscar.conexion = congst
          btBuscar.Tabla = nt_Artic
          btBuscar.CampoCod0 = "codigo"
          btBuscar.CampoCod1 = ""
          btBuscar.CampoBus = "nombre"
          If (Shift And vbShiftMask) = 0 Then
            btBuscar.Condiciones = "activo = 'S'"
          Else
            btBuscar.Condiciones = ""
          End If
          btBuscar.CamposAdicionales = "anotac, pvp1"
          btBuscar.formato = "|>Código|<Nombre del artículo" + Space(40) + "|<Anotaciones" + Space(20) + "|>P.V.P. 1" + Space(5)
          btBuscar.Buscar
          If btBuscar.CodRet0 <> "" Then
            LinPres.Columns(2).value = btBuscar.CodRet0
            LinPres.Columns(3).value = btBuscar.NomCod
            LinPres.SetFocus
          End If
        Case 4, 5 'Presentaciones
          btBuscar.Titulo = "Buscar presentaciones productos"
          btBuscar.OrigenDatos = OrigenDatos
          Set btBuscar.conexion = congst
          btBuscar.Tabla = nt_PresProd
          btBuscar.CampoCod0 = "codigo"
          btBuscar.CampoCod1 = ""
          btBuscar.CampoBus = "nombre"
          btBuscar.Condiciones = ""
          btBuscar.CamposAdicionales = "sala"
          btBuscar.formato = "|>Código|<Presentación del producto" + Space(30) + "|<Sala" + Space(3)
          btBuscar.Buscar
          If btBuscar.CodRet0 <> "" Then
            LinPres.Columns(4).value = btBuscar.CodRet0
            If LinPres.col = 4 And Left(LinPres.text, 2) = "MP" Then
              LinPres.Columns(2).value = Lineas.Columns(2)
              LinPres.Columns(3).value = Lineas.Columns(3)
            End If
            LinPres.Columns(5).value = btBuscar.NomCod
            LinPres.Columns(6).value = BuscarCampo(congst, nt_PresProd, "codigo", tcTXT, "sala", tcTXT, btBuscar.CodRet0)
            LinPres.Columns(7).value = BuscarCampo(congst, nt_SalTrab, "codigo", tcTXT, "nombre", tcTXT, LinPres.Columns(4).text)
            LinPres.SetFocus
          End If
        Case 6, 7 'Salas de trabajo
          btBuscar.Titulo = "Buscar salas de trabajo"
          btBuscar.OrigenDatos = OrigenDatos
          Set btBuscar.conexion = congst
          btBuscar.Tabla = nt_SalTrab
          btBuscar.CampoCod0 = "codigo"
          btBuscar.CampoCod1 = ""
          btBuscar.CampoBus = "nombre"
          btBuscar.CamposAdicionales = ""
          btBuscar.Condiciones = ""
          btBuscar.formato = "|>Código|<Salas de trabajo" + Space(50)
          btBuscar.Buscar
          If btBuscar.CodRet0 <> "" Then
            LinPres.Columns(6).value = btBuscar.CodRet0
            LinPres.Columns(7).value = btBuscar.NomCod
            LinPres.SetFocus
          End If
      End Select
    Case vbKeyF3 'Seleccionar
      LinPres.EditActive = False
      Select Case LinPres.col
        Case 2, 3 'Artículo
          btSelec.OrigenDatos = origenDatosSQL
          Set btSelec.conexion = congst
          btSelec.Titulo = "Seleccione un artículo"
          btSelec.formato = "|>Código|<Nombre del artículos" + Space(30) + "|<Anotaciones|>PVP1" + Space(10)
          cad = "SELECT codigo, nombre, anotac, pvp1 FROM " + nt_Artic
          If (Shift And vbShiftMask) = 0 Then cad = cad + " WHERE activo = 'S'"
          cad = cad + " ORDER BY codigo"
          btSelec.SQLSelect = cad
          If btSelec.Buscar Then
            If btSelec.Campo(1) <> "" Then
              LinPres.Columns(2).value = btSelec.Campo(1)
              LinPres.Columns(3).value = btSelec.Campo(2)
              LinPres.SetFocus: SendKeys "{ENTER}"
            End If
          End If
          DoEvents: SendKeys "", True: DoEvents
        Case 4, 5 'Presentaciones productos
          btSelec.OrigenDatos = origenDatosSQL
          Set btSelec.conexion = congst
          btSelec.Titulo = "Seleccione una presentación de producto"
          btSelec.formato = "|>Código|<Presentación del producto" + Space(30) + "|<Sala" + Space(3)
          cad = "SELECT codigo, nombre, sala FROM " + nt_PresProd + " ORDER BY codigo"
          btSelec.SQLSelect = cad
          If btSelec.Buscar Then
            If btSelec.Campo(1) <> "" Then
              LinPres.Columns(4).value = btSelec.Campo(1)
              LinPres.Columns(5).value = btSelec.Campo(2)
              LinPres.Columns(6).value = btSelec.Campo(3)
              LinPres.Columns(7).value = BuscarCampo(congst, nt_SalTrab, "codigo", tcTXT, "nombre", tcTXT, btSelec.Campo(3))
              LinPres.SetFocus
            End If
          End If
          DoEvents: SendKeys "", True: DoEvents
        Case 6, 7 'Salas de trabajo
          btSelec.OrigenDatos = origenDatosSQL
          Set btSelec.conexion = congst
          btSelec.Titulo = "Seleccione una sala de trabajo"
          btSelec.formato = "|>Código|<Sala de trabajo" + Space(50)
          cad = "SELECT codigo, nombre FROM " + nt_SalTrab + " ORDER BY codigo"
          btSelec.SQLSelect = cad
          If btSelec.Buscar Then
            If btSelec.Campo(1) <> "" Then
              LinPres.Columns(6).value = btSelec.Campo(1)
              LinPres.Columns(7).value = btSelec.Campo(2)
              LinPres.SetFocus
            End If
          End If
          DoEvents: SendKeys "", True: DoEvents
      End Select
    Case vbKeyF4
      KeyCode = 0
      If Not LineaVacia(LinPres) Then
        bm = dcReg(101).Recordset.Bookmark
        dcReg(101).Recordset.Save
        dcReg(101).Recordset.Bookmark = bm
      End If
      LinPres.SetFocus
      VerFichas
    Case vbKeyF5: KeyCode = 0: Guardar
    Case vbKeyF6:
    If Shift = vbShiftMask Then Eliminar
    KeyCode = 0
    Case vbKeyF7: KeyCode = 0: If (Shift And vbShiftMask) = 0 Then Nuevo Else Cancelar
    Case vbKeyF9, vbKeyF10: KeyCode = 0 'No desplazamos pedidos desde lineas para evitar errores
    Case vbKeyF11
      KeyCode = 0
      If (Shift And vbShiftMask) = 0 Then 'Borrar línea
        nl2 = val(LinPres.Columns(1).text)
        cad = "¿Desea borrar la línea?"
        If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        
        
        'Control de la tecla F11(Borrar), para que no pueda borrar la linea de presentación de un pedido a SALA cuando esté ya preparado
        '********************************************************
        On Error Resume Next
        nl2 = val(LinPres.Columns(1).text)
        If err.number > 0 Then err.Clear: On Error GoTo 0: Exit Sub
        On Error GoTo 0
        If CodMod_PedCli <> "" And nl2 > 0 Then
          mr = False
          Do
            If ExistRegistro2(congst, nt_PedCliLinSer, "codigo", tcTXT, "numlin1", tcNUM, CodMod_PedCli, Linea_Cargada) Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, Linea_Cargada, "T") Then Exit Do
            If ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, Linea_Cargada, "E") Then Exit Do
            If ExistRegistro2(congst, nt_TransCab, "codpedcli", tcTXT, "nlpedcli", tcNUM, CodMod_PedCli, Linea_Cargada) Then Exit Do
            mr = True: Exit Do
          Loop
          If Not mr Then
            cad = "No se puede anular esta línea porque tiene lineas servidas, pedidos de transformación en curso o transformaciones asociadas."
            MsgBox cad, vbExclamation, Me.Caption
            Exit Sub
          End If
        End If
        '********************************************************
        
        
        
        
        
        For i = nl2 To 9
          c1 = "(SELECT "
          c2 = " FROM " + basuLinPres + " WHERE numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(i + 1) + ")"
          cad = "UPDATE " + basuLinPres + " SET "
          cad = cad + "codartorig = " + c1 + "codartorig" + c2 + ", "
          cad = cad + "nomartorig = " + c1 + "nomartorig" + c2 + ", "
          cad = cad + "presprod = " + c1 + "presprod" + c2 + ", "
          cad = cad + "nompresprod = " + c1 + "nompresprod" + c2 + ", "
          cad = cad + "sala = " + c1 + "sala" + c2 + ", "
          cad = cad + "nomsala = " + c1 + "nomsala" + c2 + ", "
          cad = cad + "observac = " + c1 + "observac" + c2
          cad = cad + " WHERE numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(i)
          congst.Execute cad
        Next
        cad = "UPDATE " + basuLinPres + " SET "
        cad = cad + "codartorig = null, "
        cad = cad + "nomartorig = null, "
        cad = cad + "presprod = null, "
        cad = cad + "nompresprod = null, "
        cad = cad + "sala = null, "
        cad = cad + "nomsala = null, "
        cad = cad + "observac = null WHERE "
        cad = cad + "numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = 10"
        congst.Execute cad
        dcReg(101).Refresh: LinPres.Refresh
        dcReg(101).Recordset.Find "numlin2 = " + Strim(nl2)
        LinPres.SetFocus: SendKeys " ", True
        DoEvents: LinPres.SetFocus
      Else 'Insertar línea
        nl2 = val(LinPres.Columns(1).text)
        cad = "¿Desea insertar una línea?"
        If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        For i = 10 To nl2 + 1 Step -1
          c1 = "(SELECT "
          c2 = " FROM " + basuLinPres + " WHERE numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(i - 1) + ")"
          cad = "UPDATE " + basuLinPres + " SET "
          cad = cad + "codartorig = " + c1 + "codartorig" + c2 + ", "
          cad = cad + "nomartorig = " + c1 + "nomartorig" + c2 + ", "
          cad = cad + "presprod = " + c1 + "presprod" + c2 + ", "
          cad = cad + "nompresprod = " + c1 + "nompresprod" + c2 + ", "
          cad = cad + "sala = " + c1 + "sala" + c2 + ", "
          cad = cad + "nomsala = " + c1 + "nomsala" + c2 + ", "
          cad = cad + "observac = " + c1 + "observac" + c2
          cad = cad + " WHERE numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(i)
          congst.Execute cad
        Next
        cad = "UPDATE " + basuLinPres + " SET "
        cad = cad + "codartorig = null, "
        cad = cad + "nomartorig = null, "
        cad = cad + "presprod = null, "
        cad = cad + "nompresprod = null, "
        cad = cad + "sala = null, "
        cad = cad + "nomsala = null, "
        cad = cad + "observac = null WHERE "
        cad = cad + "numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(nl2)
        congst.Execute cad
        dcReg(101).Refresh: LinPres.Refresh
        dcReg(101).Recordset.Find "numlin2 = " + Strim(nl2)
        LinPres.SetFocus: SendKeys " ", True: DoEvents: LinPres.SetFocus
      End If
    Case vbKeyF12: KeyCode = 0: If Shift And vbCtrlMask Then VerControlActividadDocumento Else Salir
    Case vbKeyEscape: KeyCode = 0: Salir
    Case vbKeyInsert
      KeyCode = 0
      If Not LineaVacia(LinPres) Then
        bm = dcReg(101).Recordset.Bookmark
        dcReg(101).Recordset.Save
        dcReg(101).Recordset.Bookmark = bm
      End If
      dcReg(100).Recordset.MoveLast
      Lineas.Row = Lineas.Row + 1
      PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
  End Select
End Sub

Private Sub LinPres_KeyPress(KeyAscii As Integer)
  If KeyAscii < 32 Then Exit Sub
  Select Case LinPres.col
    Case 2, 4, 6: KeyAscii = EsCarCdgAlfNum(KeyAscii)
  End Select
End Sub

Private Sub LinPres_LostFocus()
  If NoEjecutarLostFocus Then Exit Sub
  On Error Resume Next
  If Not LineaVacia(LinPres) Then dcReg(101).Recordset.Save
  On Error GoTo 0
  stBar.Panels(3).text = ""
End Sub

Private Sub LinPres_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  On Error GoTo Final
  If Me.ActiveControl.Name <> LinPres.Name Then Exit Sub
  If dcReg(101).Recordset.BOF Or dcReg(101).Recordset.EOF Then Exit Sub
  On Error GoTo 0
  ComprobarPosCol LinPres, LastCol, 2, 8
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, LinPres
  Select Case LinPres.col
    Case 2, 3: stBar.Panels(2).text = "Artículo origen --> <F2> Buscar | <F3> Seleccionar "
    Case 4, 5: stBar.Panels(2).text = "Presentaciones --> <F2> Buscar | <F3> Seleccionar "
    Case 6, 7: stBar.Panels(2).text = "Salas --> <F2> Buscar | <F3> Seleccionar "
    Case 8: stBar.Panels(2).text = "Observaciones de línea "
  End Select
  On Error Resume Next
  LinPres.SetFocus
Final:
  On Error GoTo 0
End Sub

Private Sub LinPres_RowResize(Cancel As Integer)
  MarcoCursorPosicion cLeft, cTop, cRight, cBottom, LinPres
End Sub

Private Sub ListCampo_GotFocus(Index As Integer)
  Select Case Index
    Case 0, 3, 4, 5, 7, 8: stBar.Panels(2).text = "<F2> Buscar | <F3> Seleccionar"
    Case 2: stBar.Panels(2).text = "<F2> Buscar activos | <Shift><F2> Buscar todos | <F3> Seleccionar activos | <Shift><F3> Seleccionar todos"
  End Select
  dcReg(Index).Refresh: ListCampo(Index).Refresh
  SelEnt ListCampo(Index)
  If Index = 3 Then
    vendedorBLQ = Campo(3).text
  End If
End Sub

Private Sub ListCampo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      Select Case Index
        Case 0: Campo(0).SetFocus
        Case 2 To 9: Campo(Index + 1).SetFocus
      End Select
    Case vbKeyF4
      Select Case Index
        Case 0: VerFicha_Almacen val(ListCampo(Index))
        Case 2: VerFicha_Cliente val(Campo(Index - 1)), val(ListCampo(Index))
        Case 3, 5: VerFicha_Empleado val(ListCampo(Index))
        Case 4: VerFicha_Ruta val(ListCampo(Index))
        Case 7: VerFicha_ForEnv val(ListCampo(Index))
        Case 8: VerFicha_Transporte val(ListCampo(Index))
        Case 9: VerFicha_NotAvis val(ListCampo(Index))
      End Select
  End Select
End Sub

Private Sub ListCampo_LostFocus(Index As Integer)
  If NoEjecutarLostFocus Then Exit Sub
  Select Case Index
    Case 0 'Almacén
      If Not ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(ListCampo(Index))) Then
        ListCampo(Index) = ""
      Else
        ListCampo(Index) = Strim(val(ListCampo(Index))) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(ListCampo(Index)))
      End If
    Case 2 'Subcliente
      If Not ExistRegistro2(congst, TabLis(Index), "codigo", tcNUM, "subcli", tcNUM, val(Campo(Index - 1)), val(ListCampo(Index))) Then
        ListCampo(Index) = ""
        If val(Campo(Index)) > 0 Then
          If ExistRegistro2(congst, TabLis(Index), "codigo", tcNUM, "subcli", tcNUM, val(Campo(Index - 1)), val(Campo(Index))) Then
            Campo(Index) = Strim(val(Campo(Index)))
            ListCampo(Index) = Campo(Index) + " - " + BuscarCampo2(congst, TabLis(Index), "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(Index - 1)), val(Campo(Index)))
          Else
            Campo(Index) = ""
          End If
        Else
          Campo(Index) = ""
        End If
      Else
        Campo(Index) = Strim(val(ListCampo(Index)))
        ListCampo(Index) = Campo(Index) + " - " + BuscarCampo2(congst, TabLis(Index), "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(Index - 1)), val(Campo(Index)))
      End If
    Case Else
      If Not ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(ListCampo(Index))) Then
        ListCampo(Index) = ""
        If val(Campo(Index)) > 0 Then
          If ExistRegistro(congst, TabLis(Index), "codigo", tcNUM, val(Campo(Index))) Then
            Campo(Index) = Strim(val(Campo(Index)))
            ListCampo(Index) = Campo(Index) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(Campo(Index)))
          Else
            Campo(Index) = ""
          End If
        Else
          Campo(Index) = ""
        End If
      Else
        Campo(Index) = Strim(val(ListCampo(Index)))
        ListCampo(Index) = Strim(val(ListCampo(Index))) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(ListCampo(Index)))
      End If
  End Select
  If Index = 3 And vendedorBLQ <> "" Then
    Campo(3) = vendedorBLQ
    ListCampo(Index) = Campo(Index) + " - " + BuscarCampo(congst, TabLis(Index), "codigo", tcNUM, "nombre", tcTXT, val(Campo(Index)))
  End If
End Sub






Private Sub UltVenCli_DblClick()
  Select Case UltVenCli.col
    Case 4, 17, 18: VerFichas
    Case Else
      If UltVenCli.Width = WidthPosicionTamaño(UltVenCli.Tag) And UltVenCli.Height = HeightPosicionTamaño(UltVenCli.Tag) Then 'Está en posición normal, lo ampliamos
        UltVenCli.Left = Lineas.Left: UltVenCli.Top = Lineas.Top
        UltVenCli.Height = Me.ScaleHeight - UltVenCli.Top - stBar.Height - 200
        UltVenCli.Width = Me.ScaleWidth - 2 * UltVenCli.Left
        UltVenCli.ZOrder 0
      Else 'Está ampliado, lo disminuimos a tamaño normal
        AplicarPosicionTamaño UltVenCli, UltVenCli.Tag
      End If
      FormatoUltVenCli False
  End Select
End Sub

Private Sub UltVenCli_LostFocus()
  If UltVenCli.Width <> WidthPosicionTamaño(UltVenCli.Tag) Or UltVenCli.Height <> HeightPosicionTamaño(UltVenCli.Tag) Then 'Está en posición normal, lo ampliamos
    AplicarPosicionTamaño UltVenCli, UltVenCli.Tag
    FormatoUltVenCli False
  End If
End Sub

Private Sub UltVenCliArt_DblClick()
  Select Case UltVenCliArt.col
    Case 15, 16: VerFichas
    Case Else
      If UltVenCliArt.Width = WidthPosicionTamaño(UltVenCliArt.Tag) And UltVenCliArt.Height = HeightPosicionTamaño(UltVenCliArt.Tag) Then 'Está en posición normal, lo ampliamos
        UltVenCliArt.Left = Lineas.Left: UltVenCliArt.Top = Lineas.Top
        UltVenCliArt.Height = Me.ScaleHeight - UltVenCliArt.Top - stBar.Height - 200
        UltVenCliArt.Width = Me.ScaleWidth - 2 * UltVenCliArt.Left
        UltVenCliArt.ZOrder 0
      Else 'Está ampliado, lo disminuimos a tamaño normal
        AplicarPosicionTamaño UltVenCliArt, UltVenCliArt.Tag
      End If
      FormatoUltVenCliArt False
  End Select
End Sub

Private Sub UltVenCliArt_LostFocus()
  If UltVenCliArt.Width <> WidthPosicionTamaño(UltVenCliArt.Tag) Or UltVenCliArt.Height <> HeightPosicionTamaño(UltVenCliArt.Tag) Then 'Está en posición normal, lo ampliamos
    AplicarPosicionTamaño UltVenCliArt, UltVenCliArt.Tag
    FormatoUltVenCliArt False
  End If
End Sub
      

Private Function ActualizarDatosArticulo(ByVal CodArt As String, ByVal Avisos As Boolean, ByRef NoActivo As Boolean) As String
  Dim cad As String
  Dim rs As Recordset
  Dim pvp As Double, dtoUnd As Double, dtoPor As Double, Und As Double
  Dim articuloalternativo As String
  Dim x As String
  
  ActualizarDatosArticulo = "": NoActivo = False
  cad = "SELECT * FROM " + nt_Artic + " WHERE codigo = " + cadSQL(CodArt)
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If rs.BOF And rs.EOF Then
    rs.Close: Set rs = Nothing
    'Buscar por referencia de proveedor
    CodArt = BuscarArticuloPorReferencia(CodArt, btSelec): If CodArt = "" Then Exit Function
    cad = "SELECT * FROM " + nt_Artic + " WHERE codigo = " + cadSQL(CodArt)
    Set rs = New Recordset
    rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  End If
  If Not rs.BOF And Not rs.EOF Then
    'Miramos si está activo
    If Not ComprobarActivo(ttbArt, CodArt, tDocPedCli, "codart", CodMod_PedCli, val(Lineas.Columns(0).text)) Then
      'rs.Close: Set rs = Nothing
      NoActivo = True
      '++++++++++++++++++++++++++++++++++++++++++++++++
      If IsNull(rs!artaltern) Then 'Carlos(Anotado):Añado control de NULL
        articuloalternativo = ""
      Else
        articuloalternativo = rs!artaltern
      End If
      rs.Close: Set rs = Nothing
      
      '------Comprobar si existe artículo alternativo
      'si no existe
      If articuloalternativo = "" Then
        'mostrar Mensaje
        cad = "El artículo " + CodArt + " no está activo"
        If Avisos Then MsgBox cad, vbInformation, Me.Caption 'Else linAvis = cad
        Exit Function
       Else 'pero si existe
         'continuar código
        cad = "SELECT * FROM " + nt_Artic + " WHERE codigo = " + cadSQL(articuloalternativo)
        Set rs = New Recordset
        rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
        CodArt = rs!Codigo ' esto sirve para que cuando haga funcion calcularprecios coja articulo alternativo
      End If
      '++++++++++++++++++++++++++++++++++++++++++++++++
      'cad = "El artículo " + CodArt + " no está activo"
      'If Avisos Then MsgBox cad, vbInformation, Me.Caption 'Else linAvis = cad
      'Exit Function
    End If
    ActualizarDatosArticulo = rs!Codigo
    Articulo_Cargado = rs!Codigo
    '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
   ' x = Lineas.Columns(2).Value
    'Lineas.Columns(2).Value = 0
    'Lineas.columnas(2).Text = rs!Codigo
    '+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
    Lineas.Columns(3).value = rs!Nombre
    Lineas.Columns(12).value = rs!TipIVA
    Lineas.Columns(14).value = rs!TipPrec
    
    '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
    'rs.Close: Set rs = Nothing
    '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
    Und = 0: On Error Resume Next
    If rs!TipPrec = "U" Then Und = VVal(Lineas.Columns(5).text) Else Und = VVal(Lineas.Columns(6).text)
    On Error GoTo 0
    CalcularPrecioDtos val(Campo(1)), val(Campo(2)), CodArt, CDate(FchCampo(0)), Und, pvp, dtoUnd, dtoPor
    Lineas.Columns(7).value = pvp
    Lineas.Columns(8).value = dtoUnd
    Lineas.Columns(9).value = dtoPor
    Lineas.Columns(10).value = RdP((pvp - dtoUnd) * (100 - dtoPor) / 100)
    If Not IsNull(rs!undCaj) Then Lineas.Columns(16).value = rs!undCaj Else Lineas.Columns(16).value = 0
    If Not IsNull(rs!kilCaj) Then Lineas.Columns(17).value = rs!kilCaj Else Lineas.Columns(17).value = 0
    If Not IsNull(rs!kilUnd) Then Lineas.Columns(18).value = rs!kilUnd Else Lineas.Columns(18).value = 0
    If Not IsNull(rs!impesp) Then Lineas.Columns(19).value = rs!impesp Else Lineas.Columns(19).value = 0
    If Not IsNull(rs!TipAlm) Then Lineas.Columns(20).value = rs!TipAlm Else Lineas.Columns(20).value = ""
    Lineas.Columns(21).value = rs!c_pedcli
    Lineas.Columns(22).value = rs!u_pedcli
    Lineas.Columns(23).value = rs!k_pedcli
  Else
    Articulo_Cargado = ""
    Lineas.Columns(12).value = 1 'Tipo de iva por defecto
    Lineas.Columns(13).value = "N"
    Lineas.Columns(14).value = "K"
    Lineas.Columns(16).value = 0
    Lineas.Columns(17).value = 0
    Lineas.Columns(18).value = 0
    Lineas.Columns(19).value = 0
    Lineas.Columns(20).value = ""
    Lineas.Columns(21).value = "S"
    Lineas.Columns(22).value = "S"
    Lineas.Columns(23).value = "S"
  End If
  rs.Close: Set rs = Nothing
  
  PonStock
  CargarUltVenCliArt
End Function

Private Sub Anular()
  Dim cad As String, Alm As Integer
  'Anotar el movimiento de eliminación
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1) SELECT "
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedObten) + ", "
  cad = cad + Strim(tmmrEliminar) + ", "
  cad = cad + "codigo FROM " + nt_PedObten1 + " WHERE "
  cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E')"
  congst.Execute cad
  'Anular los pedidos de obtención, no <T>ranformados y no <E>n curso
  cad = "(SELECT codigo FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E'))"
  congst.Execute "DELETE FROM " + nt_PedObten2 + " WHERE codigo IN " + cad
  congst.Execute "DELETE FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E')"
  'Anular las presentaciones, se van a regenerar
  congst.Execute "DELETE FROM " + nt_PedCliLinPres + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  'Actualizar el stock pendiente de entregar
  Alm = val(Mid(CodMod_PedCli, 9, 1))
  congst.Execute stkArt_PedCli_AnularPendienteEntregar(CodMod_PedCli)
  'Anular el pedido en si
  congst.Execute "DELETE FROM " + nt_PedCliLinSer + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  congst.Execute "DELETE FROM " + nt_PedCliLin + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  congst.Execute "DELETE FROM " + nt_PedCliCab + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  'Anotar el movimiento de eliminación
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1) VALUES ("
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedCli) + ", "
  cad = cad + Strim(tmmrEliminar) + ", "
  cad = cad + cadSQL(CodMod_PedCli) + ")"
  congst.Execute cad
End Sub

Private Sub Buscar(Index As Integer)
  Select Case Index
    Case 1, 2, 3, 5, 4, 7, 8, 9, 14
    Case Else: Exit Sub
  End Select
  
  Dim cad As String, c1 As String
  Dim Cli As Long
  
  btBuscar.OrigenDatos = origenDatosSQL
  Set btBuscar.conexion = congst
  btBuscar.CampoBus = "nombre"
  btBuscar.CampoCod0 = "codigo"
  btBuscar.CampoCod1 = ""
  btBuscar.CamposAdicionales = ""
  btBuscar.Condiciones = ""
  Select Case Index
    Case 1 'Clientes
      btBuscar.Titulo = "Buscar clientes"
      btBuscar.Tabla = nt_CliBasic
      btBuscar.CamposAdicionales = "pobfis"
      If Not IncBusNOAct Then btBuscar.Condiciones = "activo = 'S'"
      btBuscar.formato = "|>Código|<Nombre del cliente" + Space(50) + "|<Población" + Space(30)
    Case 2 'SubClientes
'      Cli = val(Campo(index - 1))
'      If Cli <= 0 Or Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, Cli) Then
'        cad = "Solo se puede buscar " + nomSCp + " si antes ha seleccionado un cliente existente."
'        MsgBox cad, vbExclamation, Me.Caption
'        Campo(index - 1).SetFocus: Exit Sub
'      End If
'      If Not ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, Cli) Then
'        cad = "Este cliente no tiene " + nomSCp
'        MsgBox cad, vbExclamation, Me.Caption
'        Campo(index + 1).SetFocus: Exit Sub
'      End If
'      btBuscar.Titulo = "Buscar " + nomSCp
'      btBuscar.Tabla = nt_CliSub
'      btBuscar.CampoCod0 = "subcli"
'      If IncBusNOAct Then
'        btBuscar.Condiciones = "codigo = " + Strim(val(Campo(index - 1)))
'      Else
'        btBuscar.Condiciones = "codigo = " + Strim(val(Campo(index - 1))) + " AND activo = 'S'"
'      End If
'      If nomSCm Then c1 = "del " + nomSCs Else c1 = "de la " + nomSCs
'      btBuscar.formato = "|>Código|<Nombre " + c1 + Space(50)

        Dim sinCliente As Boolean

        Cli = val(Campo(Index - 1))
        If Cli <= 0 Or Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, Cli) Then
            sinCliente = True
        Else
            sinCliente = False
        End If
        
        If Not sinCliente And Not ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, Cli) Then
            cad = "Este cliente no tiene " + nomSCp
            MsgBox cad, vbExclamation, Me.Caption
            Campo(Index + 1).SetFocus: Exit Sub
        End If
        btBuscar.Titulo = "Buscar " + nomSCp
        btBuscar.Tabla = nt_CliSub
        
        If sinCliente Then
            btBuscar.CampoCod0 = "codigo"
            btBuscar.CampoCod1 = "subcli"
        Else
            btBuscar.CampoCod0 = "subcli"
        End If
        
        If sinCliente Then
            If Not IncBusNOAct Then
                btBuscar.Condiciones = "activo = 'S'"
            End If
        Else
             If IncBusNOAct Then
                btBuscar.Condiciones = "codigo = " + Strim(val(Campo(Index - 1)))
            Else
                btBuscar.Condiciones = "codigo = " + Strim(val(Campo(Index - 1))) + " AND activo = 'S'"
            End If
        End If
       
        If nomSCm Then c1 = "del " + nomSCs Else c1 = "de la " + nomSCs
        
        If sinCliente Then
            btBuscar.formato = "|>Código cliente|>Código tienda|<Nombre " + c1 + Space(50)
        Else
            btBuscar.formato = "|>Código|<Nombre " + c1 + Space(50)
        End If
        
    Case 3 'Vendedor
      btBuscar.Titulo = "Buscar empleados"
      btBuscar.Tabla = nt_Emp
      If Not IncBusNOAct Then cad = "activo = 'S' AND " Else cad = ""
      cad = cad + "codigo IN " + Select_BuscarEmpleados(OpPrg)
      btBuscar.Condiciones = cad
      btBuscar.formato = "|>Código|<Nombre del empleado" + Space(50)
    Case 5 'Repartidor
      btBuscar.Titulo = "Buscar empleados"
      btBuscar.Tabla = nt_Emp
      If Not IncBusNOAct Then btBuscar.Condiciones = "activo = 'S'"
      btBuscar.formato = "|>Código|<Nombre del empleado" + Space(50)
    Case 4 'Ruta
      btBuscar.Titulo = "Buscar rutas"
      btBuscar.Tabla = nt_Rut
      btBuscar.formato = "|>Código|<Nombre de la ruta" + Space(50)
    Case 7 'Formas de envío
      btBuscar.Titulo = "Buscar formas de envío"
      btBuscar.Tabla = nt_ForEnv
      btBuscar.formato = "|>Código|<Nombre de la forma de envío" + Space(50)
    Case 8 'Transporte
      btBuscar.Titulo = "Buscar transportes"
      btBuscar.Tabla = nt_Trans
      btBuscar.formato = "|>Código|<Nombre del transporte" + Space(50)
    Case 9 'Notas de aviso
      btBuscar.Titulo = "Buscar empleados"
      btBuscar.Tabla = nt_NotAvis
      btBuscar.formato = "|>Código|<Nombre de la nota de aviso" + Space(50)
    Case 14 'Pedidos clientes
      cad = "(SELECT pc.codigo, pc.numpedcli, pc.cliente, c.nombre as nomcli, pc.subcli, sc.nombre as nomsubcli "
      cad = cad + "FROM EMP001_PedidosClientesCabecera pc "
      cad = cad + "LEFT JOIN EMP001_Clientes c ON pc.cliente=c.codigo "
      cad = cad + "LEFT JOIN EMP001_ClientesSub sc ON pc.cliente = sc.codigo AND pc.subcli = sc.subcli "
      cad = cad + "WHERE numpedcli is not null and numpedcli <> '') Datos "
      
      btBuscar.Titulo = "Buscar numero pedido cliente"
      btBuscar.Tabla = cad
      btBuscar.formato = "|>Código" + Space(25) + "|<Numero pedido cliente|<Nombre cliente " + Space(50) + "|<Nombre tienda" + Space(50)
      btBuscar.CampoBus = "numpedcli"
      btBuscar.CamposAdicionales = "nomcli, nomsubcli"
  End Select
  btBuscar.Buscar
  
    If Index = 2 Then
        If btBuscar.CodRet0 <> "" And btBuscar.CodRet1 <> "" Then
            Campo(Index - 1) = Strim(val(btBuscar.CodRet0))
            Campo(Index) = Strim(val(btBuscar.CodRet1))
'            Campo(index - 1).SetFocus
'            SendKeys "{ENTER}"
            CargarDatosCliente True, False
            CargarDatCli
            Campo(Index).SetFocus
            SendKeys "{ENTER}"
            PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
        ElseIf btBuscar.CodRet0 <> "" Then
            Campo(Index) = Strim(val(btBuscar.CodRet0))
            Campo(Index).SetFocus
            SendKeys "{ENTER}"
        End If
    Else
        If btBuscar.CodRet0 <> "" Then
            Campo(Index) = Strim(val(btBuscar.CodRet0))
            Campo(Index).SetFocus
            SendKeys "{ENTER}"
        End If
    End If
End Sub

Private Sub Cancelar()
  Dim cad As String
  If CodMod_PedCli <> "" Or ContarLineas > 0 Then
    cad = "¿ Está seguro de cancelar los cambios realizados y recargar el pedido ?"
    If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Exit Sub
  End If
  If CodMod_PedCli <> "" Then 'Desbloqueamos los pedidos de obtención
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  CargarPedidoCliente CodMod_PedCli
  PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
End Sub

Private Sub CargarDatCli()
  Dim cad As String, c1 As String
  Dim rs As Recordset
  Dim tc As Integer
  
  cad = "SELECT * FROM " + nt_CliBasic + " WHERE codigo = " + Strim(val(Campo(1)))
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If Not rs.BOF And Not rs.EOF Then
    c1 = ""
    If Not IsNull(rs!NomCom) Then ponTXT c1, rs!NomCom
    If Not IsNull(rs!telef1) Then ponTXT c1, rs!telef1
    If Not IsNull(rs!telef2) Then ponTXT c1, rs!telef2
    If Not IsNull(rs!fax) Then If Trim(rs!fax) <> "" Then ponTXT c1, "Fax: " + Trim(rs!fax)
    If Not IsNull(rs!movil) Then ponTXT c1, rs!movil
    rs.Close: Set rs = Nothing
    'Contactos habilitados
    tc = BuscarCampo(congst, nt_ParamEmp, "codigo", tcNUM, "valor", tcNUM, 45)
    If tc > 0 And ExistRegistro(congst, nt_TipCon, "codigo", tcNUM, tc) Then
      cad = "SELECT TOP 1 * FROM " + nt_CliCon + " WHERE codigo = " + Strim(val(Campo(1)))
      cad = cad + " AND tipcon = " + Strim(tc) + " ORDER BY codcon"
      Set rs = New Recordset
      rs.Open cad, congst, adOpenForwardOnly
      If Not rs.BOF And Not rs.EOF Then
        If Not IsNull(rs!Nombre) Then ponTXT c1, rs!Nombre
        If Not IsNull(rs!telefono) Then ponTXT c1, rs!telefono
        If Not IsNull(rs!fax) Then If Trim(rs!fax) <> "" Then ponTXT c1, "Fax: " + Trim(rs!fax)
        If Not IsNull(rs!movil) Then ponTXT c1, rs!movil
      End If
      rs.Close: Set rs = Nothing
    End If
    If val(Campo(2)) > 0 Then
      cad = "SELECT * FROM " + nt_CliSub + " WHERE codigo = " + Strim(val(Campo(1))) + " AND subcli = " + Strim(val(Campo(2)))
      Set rs = New Recordset
      rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
      If Not rs.BOF And Not rs.EOF Then
        If Not IsNull(rs!encargado) Then ponTXT c1, rs!encargado
        If Not IsNull(rs!telefono1) Then ponTXT c1, rs!telefono1
        If Not IsNull(rs!telefono2) Then ponTXT c1, rs!telefono2
      End If
      rs.Close: Set rs = Nothing
    End If
  Else
    rs.Close: Set rs = Nothing
  End If
  DatCli = "  " + c1
End Sub

Private Function CargarDatosCliente(ByVal ForzarCampos As Boolean, ByVal ListaSeleccion As Boolean) As Boolean
  Dim cad As String
  Dim rs As Recordset
  Dim i As Integer
  
  CargarDatosCliente = False
  If Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(1))) Then
    Campo(1) = "": Infor(1) = "": Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  cad = "SELECT * FROM " + nt_CliBasic + " WHERE codigo = " + Strim(val(Campo(1)))
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If rs.BOF Or rs.EOF Then
    rs.Close: Set rs = Nothing
    Campo(1) = "": Infor(1) = "": Campo(2) = "": ListCampo(2) = ""
    Exit Function
  ElseIf Not ComprobarActivo(ttbCli, val(Campo(1)), tDocPedCli, "cliente", CodMod_PedCli) Then
    rs.Close: Set rs = Nothing
    cad = "El cliente no está activo"
    If ListaSeleccion Then MsgBox cad, vbExclamation, Me.Caption 'Else linAvis = cad
    Campo(1) = "": Infor(1) = "": Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  cad = rs!Nombre + vbNewLine
  If Not IsNull(rs!NomCom) And Trim(rs!NomCom) <> "" Then cad = cad + rs!NomCom + vbNewLine
  cad = cad + ComponerDireccion(rs!Codigo, 1, 1, 1) + vbNewLine
  cad = cad + ComponerDireccion(rs!Codigo, 1, 5, 1) + vbNewLine
  If Not IsNull(rs!telef1) Then If Trim(rs!telef1) <> "" Then cad = cad + Trim(rs!telef1) + " "
  If Not IsNull(rs!telef2) Then If Trim(rs!telef2) <> "" Then cad = cad + Trim(rs!telef2) + " "
  If Not IsNull(rs!movil) Then If Trim(rs!movil) <> "" Then cad = cad + Trim(rs!movil) + " "
  If Not IsNull(rs!fax) Then If Trim(rs!fax) <> "" Then cad = cad + "Fax." + Trim(rs!fax) + " "
  Infor(1) = cad
  If Not IsNull(rs!Vendedor) And (Campo(3) = "" Or ForzarCampos) Then
    Campo(3) = Strim(rs!Vendedor)
    ListCampo(3) = Campo(3) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, rs!Vendedor)
  End If
  If Not ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, Campo(1), Campo(2)) Then
    If Not IsNull(rs!ruta) And (Campo(4) = "" Or ForzarCampos) And CodMod_PedCli = "" Then
      Campo(4) = Strim(rs!ruta)
      ListCampo(4) = Campo(4) + " - " + BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "nombre", tcTXT, rs!ruta)
      If Campo(5) = "" Or ForzarCampos Then
        i = BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "empleado1", tcNUM, rs!ruta)
        If i > 0 Then
          Campo(5) = Strim(i)
          ListCampo(5) = Campo(5) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, i)
        End If
      End If
    End If
  End If
  If Not IsNull(rs!forenv) And (Campo(7) = "" Or ForzarCampos) Then
    Campo(7) = Strim(rs!forenv)
    ListCampo(7) = Campo(7) + " - " + BuscarCampo(congst, nt_ForEnv, "codigo", tcNUM, "nombre", tcTXT, rs!forenv)
  End If
  If Not IsNull(rs!Transp) And (Campo(8) = "" Or ForzarCampos) Then
    Campo(8) = Strim(rs!Transp)
    ListCampo(8) = Campo(8) + " - " + BuscarCampo(congst, nt_Trans, "codigo", tcNUM, "nombre", tcTXT, rs!Transp)
  End If
  For i = 1 To 3
    If Not IsNull(rs.Fields("dto" + Strim(i))) And (Campo(10 + i) = "" Or ForzarCampos) Then
      If rs.Fields("dto" + Strim(i)) > 0 Then Campo(10 + i) = FND(rs.Fields("dto" + Strim(i)))
    End If
  Next
  'Notas de aviso del cliente
  If Not IsNull(rs!notpan) And Not IsNull(rs!notas) Then
    If rs!notpan = "S" And Trim(rs!notas) <> "" Then
      MsgBox "Notas cliente: " + vbNewLine + rs!notas, vbInformation, Me.Caption
    End If
  End If
  
  'Dias de reparto:
    DiaRepLun = 0
    If Not IsNull(rs.Fields("diareplun")) Then
        If rs.Fields("diareplun") = "S" Then DiaRepLun = 1
    End If
    
    DiaRepMar = 0
    If Not IsNull(rs.Fields("diarepmar")) Then
        If rs.Fields("diarepmar") = "S" Then DiaRepMar = 1
    End If
    
    DiaRepMie = 0
    If Not IsNull(rs.Fields("diarepmie")) Then
        If rs.Fields("diarepmie") = "S" Then DiaRepMie = 1
    End If
    
    DiaRepJue = 0
    If Not IsNull(rs.Fields("diarepjue")) Then
        If rs.Fields("diarepjue") = "S" Then DiaRepJue = 1
    End If
    
    DiaRepVie = 0
    If Not IsNull(rs.Fields("diarepvie")) Then
        If rs.Fields("diarepvie") = "S" Then DiaRepVie = 1
    End If
    
    DiaRepSab = 0
    If Not IsNull(rs.Fields("diarepsab")) Then
        If rs.Fields("diarepsab") = "S" Then DiaRepSab = 1
    End If
  
  rs.Close: Set rs = Nothing
  CargarDatosCliente = True
  CargarListaSubClientes
  'Cargar consumos
  CargarVentasCliente
  FormatoUltVenCliArt True
  FormatoUltVenCli True
  FormatoConsum True
  If ListaSeleccion Then
    'Seleccionar subclientes
    If Campo(2) = "" And val(Campo(1)) > 0 And _
       ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, val(Campo(1))) Then
      Seleccionar 2
      
      ComprobarPedidosCliente
    Else
      'Cargar lista de pedidos abiertos
      ComprobarPedidosCliente
    End If
  End If
End Function

Private Sub CargarDatosRuta(ByVal ForzarCampos As Boolean)
  Dim i As Integer
  If Not ExistRegistro(congst, nt_Rut, "codigo", tcNUM, val(Campo(4))) Then Exit Sub
  If Campo(5) = "" Or ForzarCampos Then
    i = BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "empleado1", tcNUM, val(Campo(4)))
    If i > 0 Then
      Campo(5) = Strim(i)
      ListCampo(5) = Campo(5) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, i)
    End If
  End If
End Sub

Private Function CargarDatosSubCliente(ByVal ForzarCampos As Boolean, ByVal ListaSeleccion As Boolean) As Boolean
  Dim cad As String
  Dim rs1 As Recordset, rs2 As Recordset
  Dim i As Integer, d As Double
  
  CargarDatosSubCliente = False
  If Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(1))) Then
    Campo(1) = "": Infor(1) = "": Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  If Not ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(1)), val(Campo(2))) Then
    Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  
  cad = "SELECT * FROM " + nt_CliBasic + " WHERE codigo = " + Strim(val(Campo(1)))
  Set rs1 = New Recordset
  rs1.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If rs1.BOF Or rs1.EOF Then
    rs1.Close: Set rs1 = Nothing
    Campo(1) = "": Infor(1) = "": Campo(2) = "": ListCampo(2) = ""
    Exit Function
  ElseIf Not ComprobarActivo2(ttbSubCli, val(Campo(1)), val(Campo(2)), tDocPedCli, "cliente", "subcli", CodMod_PedCli) Then
    rs1.Close: Set rs1 = Nothing
    If nomSCm Then cad = "El " + nomSCs + " no está activo" Else cad = "La " + nomSCs + " no está activa"
    If ListaSeleccion Then MsgBox cad, vbExclamation, Me.Caption 'Else linAvis = cad
    Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  cad = "SELECT * FROM " + nt_CliSub + " WHERE codigo = " + Strim(val(Campo(1))) + " AND subcli = " + Strim(val(Campo(2)))
  Set rs2 = New Recordset
  rs2.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If rs2.BOF Or rs2.EOF Then
    rs1.Close: Set rs1 = Nothing
    rs2.Close: Set rs2 = Nothing
    Campo(2) = "": ListCampo(2) = ""
    Exit Function
  End If
  i = -1: If Not IsNull(rs1!Vendedor) Then i = rs1!Vendedor
  If Not IsNull(rs2!Vendedor) And (Campo(3) = "" Or ForzarCampos Or val(Campo(3)) = i) Then
    Campo(3) = Strim(rs2!Vendedor)
    ListCampo(3) = Campo(3) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, rs2!Vendedor)
  End If
  i = -1: If Not IsNull(rs1!ruta) Then i = rs1!ruta
  If Not IsNull(rs2!ruta) And (Campo(4) = "" Or ForzarCampos Or val(Campo(4)) = i) And CodMod_PedCli = "" Then
    Campo(4) = Strim(rs2!ruta)
    ListCampo(4) = Campo(4) + " - " + BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "nombre", tcTXT, rs2!ruta)
    i = BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "empleado1", tcNUM, i)
    If Campo(5) = "" Or ForzarCampos Or val(Campo(5)) = i Then
      i = BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "empleado1", tcNUM, rs2!ruta)
      If i > 0 Then
        Campo(5) = Strim(i)
        ListCampo(5) = Campo(5) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, i)
      End If
    End If
  End If
  i = -1: If Not IsNull(rs1!forenv) Then i = rs1!forenv
  If Not IsNull(rs2!forenv) And (Campo(7) = "" Or ForzarCampos Or val(Campo(7)) = i) Then
    Campo(7) = Strim(rs2!forenv)
    ListCampo(7) = Campo(7) + " - " + BuscarCampo(congst, nt_ForEnv, "codigo", tcNUM, "nombre", tcTXT, rs2!forenv)
  End If
  i = -1: If Not IsNull(rs1!Transp) Then i = rs1!Transp
  If Not IsNull(rs2!Transp) And (Campo(8) = "" Or ForzarCampos Or val(Campo(8)) = i) Then
    Campo(8) = Strim(rs2!Transp)
    ListCampo(8) = Campo(8) + " - " + BuscarCampo(congst, nt_Trans, "codigo", tcNUM, "nombre", tcTXT, rs2!Transp)
  End If
  For i = 1 To 3
    d = 0: If Not IsNull(rs1.Fields("dto" + Strim(i))) Then d = rs1.Fields("dto" + Strim(i))
    If Not IsNull(rs2.Fields("dto" + Strim(i))) And (Campo(10 + i) = "" Or ForzarCampos Or val(Campo(10 + i)) = d) Then
      If rs2.Fields("dto" + Strim(i)) > 0 Then Campo(10 + i) = FND(rs2.Fields("dto" + Strim(i)))
    End If
  Next
  
    'Dias de reparto:
    DiaRepLun = 0
    If Not IsNull(rs2.Fields("diareplun")) Then
        If rs2.Fields("diareplun") = "S" Then DiaRepLun = 1 Else DiaRepLun = 0
    Else
        If Not IsNull(rs1.Fields("diareplun")) Then
            If rs1.Fields("diareplun") = "S" Then DiaRepLun = 1 Else DiaRepLun = 0
        End If
    End If
    
    DiaRepMar = 0
    If Not IsNull(rs2.Fields("diarepmar")) Then
        If rs2.Fields("diarepmar") = "S" Then DiaRepMar = 1 Else DiaRepMar = 0
    Else
        If Not IsNull(rs1.Fields("diarepmar")) Then
            If rs1.Fields("diarepmar") = "S" Then DiaRepMar = 1 Else DiaRepMar = 0
        End If
    End If
    
    DiaRepMie = 0
    If Not IsNull(rs2.Fields("diarepmie")) Then
        If rs2.Fields("diarepmie") = "S" Then DiaRepMie = 1 Else DiaRepMie = 0
    Else
        If Not IsNull(rs1.Fields("diarepmie")) Then
            If rs1.Fields("diarepmie") = "S" Then DiaRepMie = 1 Else DiaRepMie = 0
        End If
    End If
    
    DiaRepJue = 0
    If Not IsNull(rs2.Fields("diarepjue")) Then
        If rs2.Fields("diarepjue") = "S" Then DiaRepJue = 1 Else DiaRepJue = 0
    Else
        If Not IsNull(rs1.Fields("diarepjue")) Then
            If rs1.Fields("diarepjue") = "S" Then DiaRepJue = 1 Else DiaRepJue = 0
        End If
    End If
    
    DiaRepVie = 0
    If Not IsNull(rs2.Fields("diarepvie")) Then
        If rs2.Fields("diarepvie") = "S" Then DiaRepVie = 1 Else DiaRepVie = 0
    Else
        If Not IsNull(rs1.Fields("diarepvie")) Then
            If rs1.Fields("diarepvie") = "S" Then DiaRepVie = 1 Else DiaRepVie = 0
        End If
    End If
    
    DiaRepSab = 0
    If Not IsNull(rs2.Fields("diarepsab")) Then
        If rs2.Fields("diarepsab") = "S" Then DiaRepSab = 1 Else DiaRepSab = 0
    Else
        If Not IsNull(rs1.Fields("diarepsab")) Then
            If rs1.Fields("diarepsab") = "S" Then DiaRepSab = 1 Else DiaRepSab = 0
        End If
    End If
  
  rs1.Close: Set rs1 = Nothing
  rs2.Close: Set rs2 = Nothing
  CargarDatosSubCliente = True
  'Cargar consumos
  CargarVentasCliente
  FormatoUltVenCliArt True
  FormatoUltVenCli True
  FormatoConsum True
  'Cargar lista de pedidos abiertos de este cliente
  If ListaSeleccion Then ComprobarPedidosCliente
End Function

Private Sub CargarLinPres(Optional ByVal CodArt As String = "", Optional SoloUltimoNivel As Boolean = True)
  If Linea_Cargada <= 0 And Not ExistRegistro(congst, basuLin, "numlin", tcNUM, Linea_Cargada) Then
    LinPres.AllowAddNew = False
    LinPres.AllowDelete = False
    LinPres.AllowUpdate = False
    Exit Sub
  End If
  Dim cad As String, c1 As String
  Dim rs As Recordset
  Dim i1 As Integer, i2 As Integer, Num As Integer
  c1 = "PRESENTACIÓN/MANIPULACIÓN"
  cad = "SELECT * FROM " + basuLin + " WHERE numlin = " + Strim(Linea_Cargada)
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If Not rs.BOF And Not rs.EOF Then
    c1 = c1 + ":    NºL=" + Strim(rs!numlin) + "  /  " + EsNul(rs!CodArt, "") + " " + EsNul(rs!Descrip, "")
    c1 = c1 + Space(5) + "/  Und=" + FNU(rs!Unidades) + " / Kg=" + FNK(rs!Kilos)
  End If
  '---------------------
  'si es línea1, guardar código artículo
  '---------------------------
  rs.Close: Set rs = Nothing
  LinPres.Caption = c1
  cad = "SELECT COUNT(*) as num FROM " + basuLinPres + " WHERE numlin1 = " + Strim(Linea_Cargada)
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  Num = 0: If rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then Num = rs!Num
  rs.Close: Set rs = Nothing

  If Num < 10 Then
    For Num = 1 To 10
      If Not ExistRegistro2(congst, basuLinPres, "numlin1", tcNUM, "numlin2", tcNUM, Linea_Cargada, Num) Then
        cad = "INSERT INTO " + basuLinPres + " (numlin1, numlin2) VALUES ("
        cad = cad + Strim(Linea_Cargada) + ", " + Strim(Num) + ")"
        congst.Execute cad
      End If
    Next
  End If
  'Si viene a las lineas de presentación con el <Ins> (nos pasará como parámetro el artículo final) y no hay presentaciones anotadas,
  'cargar automáticamente los artículos origen (búsqueda recursiva) y las presentaciones
  
  If CodArt <> "" Then
    cad = "SELECT COUNT(*) as num FROM " + basuLinPres + " WHERE "
    cad = cad + "(codartorig IS NULL OR codartorig = '') AND "
    cad = cad + "(presprod IS NULL OR presprod = '') AND "
    cad = cad + "(sala IS NULL OR sala = '') AND "
    cad = cad + "numlin1 = " + Strim(Linea_Cargada) + " AND "
    cad = cad + "numlin2 BETWEEN 1 AND 10"
    Set rs = New Recordset
    rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
    i1 = 0: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then i1 = rs!Num
    rs.Close: Set rs = Nothing
    If i1 = 10 Then 'No hay presentaciones, cargamos las que hay por defecto
      Dim ca As String, Art() As String, Pres() As String
      Dim nao As Integer
      Dim rs1 As Recordset
      ca = CodArt: nao = 0
      Do While ca <> ""
        cad = "SELECT * FROM " + nt_ArtOrig + " WHERE codigo = " + cadSQL(ca)
        Set rs = New Recordset
        rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
        If Not rs.BOF And Not rs.EOF Then
        
        'Rober cambio para que salga del bucle si el código de origen es igual al de artículo y no hay transformación automática marcada.
        'Nunca se da el select sin resultados en ese caso y por tanto nunca ca será igual a "". Bucle infinito
        If rs!origen = rs!Codigo And rs!transautom = 0 Then Exit Do
        
          nao = nao + 1
          ReDim Preserve Art(nao) As String
          ReDim Preserve Pres(nao) As String
          Art(nao) = rs!origen

          'If rs!codpres = "***" And ca Like "[0-9][0-9][45][0-9][0-9]" Then 'Embandejado
          '  ComprobarPresentacionProducto "BJ", "Embandejar", "EMB"
          '  Pres(nao) = "BJ"
          'ElseIf rs!codpres = "***" And ca Like "[0-9][0-9]7[0-9][0-9]" Then 'Fileteado
          '  ComprobarPresentacionProducto "FI", "Filetear", "FIL"
          '  Pres(nao) = "FI"
          'Else
            Pres(nao) = rs!codpres
          'End If
          ca = rs!origen
        Else
          ca = ""
        End If
        rs.Close: Set rs = Nothing
    'Hernando, tras permitir origen=destino
        If ca = CodArt Then Exit Do
   '     rs1.Close: Set rs1 = Nothing
      Loop
      i2 = 0
      If nao > 0 And SoloUltimoNivel Then nao = 1
      For i1 = nao To 1 Step -1
        i2 = i2 + 1
        cad = "UPDATE " + basuLinPres + " SET "
        cad = cad + "codartorig = " + cadSQL(Art(i1)) + ", "
        cad = cad + "nomartorig = " + cadSQL(BuscarCampo(congst, nt_Artic, "codigo", tcTXT, "nombre", tcTXT, Art(i1))) + ", "
        cad = cad + "presprod = " + cadSQL(Pres(i1)) + ", "
        cad = cad + "nompresprod = " + cadSQL(BuscarCampo(congst, nt_PresProd, "codigo", tcTXT, "nombre", tcTXT, Pres(i1))) + ", "
        ca = BuscarCampo(congst, nt_PresProd, "codigo", tcTXT, "sala", tcTXT, Pres(i1))
        cad = cad + "sala = " + cadSQL(ca) + ", "
        cad = cad + "nomsala = " + cadSQL(BuscarCampo(congst, nt_SalTrab, "codigo", tcTXT, "nombre", tcTXT, ca))
        cad = cad + " WHERE numlin1 = " + Strim(Linea_Cargada) + " AND numlin2 = " + Strim(i2)
        congst.Execute cad
      Next
    End If
  End If
  dcReg(101).RecordSource = basuLinPres + " WHERE numlin1 = " + Strim(Linea_Cargada) + " ORDER BY numlin2"
  LinPres.AllowAddNew = False
  LinPres.AllowDelete = False
  LinPres.AllowUpdate = True
  'Si la linea tiene servidos, pedidos de obtención o transformaciones, no la dejaremos modificar, eliminar o añadir presentaciones
  If CodMod_PedCli <> "" Then
    If ExistRegistro2(congst, nt_PedCliLinSer, "codigo", tcTXT, "numlin1", tcNUM, CodMod_PedCli, Linea_Cargada) Or _
       ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, Linea_Cargada, "T") Or _
       ExistRegistro3(congst, nt_PedObten1, "codpedcli", tcTXT, "nlpedcli", tcNUM, "estado", tcTXT, CodMod_PedCli, Linea_Cargada, "E") Or _
       ExistRegistro2(congst, nt_TransCab, "codpedcli", tcTXT, "nlpedcli", tcTXT, CodMod_PedCli, Linea_Cargada) Then
      LinPres.AllowAddNew = False
      LinPres.AllowDelete = False
      LinPres.AllowUpdate = False
    End If
  End If
  FormatoLinPres True
End Sub

Private Sub CargarLinServ()
  Dim cad As String
  cad = "SELECT numlin2, fecha, cajas, unidades, kilos, codfac, codalb, nlalb "
  cad = cad + "FROM " + basuLinServ + " WHERE numlin1 = " + Strim(Linea_Cargada) + " ORDER BY numlin2"
  dcReg(104).RecordSource = cad
  FormatoLinServ True
End Sub

Private Sub CargarListaSubClientes()
  Dim cad As String
  cad = "SELECT dbo.FormatoNumero(subcli,0,0,1)+' - '+nombre as nom FROM " + nt_CliSub
  cad = cad + " WHERE codigo = " + Strim(val(Campo(1))) + " AND activo = 'S' ORDER BY codigo"
  dcReg(2).RecordSource = cad
  Set ListCampo(2).RowSource = dcReg(2)
  ListCampo(2).ListField = "nom"
  dcReg(2).Refresh: ListCampo(2).Refresh
End Sub

Private Sub CargarPedidoCliente(Optional ByVal Cod As String = "")
  Dim cad As String
  Dim rs As Recordset
  Dim i As Integer
  
  'Si tenemos cargado un pedido, nos aseguramos que desbloqueamos los pedidos de trasnformación
  'por modificación del pedido de cliente (estado='M')
  If CodMod_PedCli <> "" Then
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  
  If Cod = "" Then Cod = CodPedidoCliente(CDate(FchCampo(0)), val(ListCampo(0)), val(Campo(0)))
  pedObtIni = False
  If pedidoObtencionEmpezado(congst, Cod) Then
    cad = "Un pedido de obtención enlazado a este pedido ya ha comenzado por lo que "
    cad = cad + "ya no es posible realizar modificaciones del pedido."
    Call MsgBox(cad, vbInformation Or vbSystemModal, App.Title)
    pedObtIni = True
  End If
  cad = "SELECT * FROM " + nt_PedCliCab + " WHERE codigo = " + cadSQL(Cod)
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If rs.BOF Or rs.EOF Then rs.Close: Set rs = Nothing: Exit Sub
  
  IniciarCampos False
  CodMod_PedCli = Cod
  FchCampo(0) = FechaSTR(rs!Fecha)
  ListCampo(0) = Strim(rs!Almacen) + " - " + BuscarCampo(congst, nt_Almac, "codigo", tcNUM, "nombre", tcTXT, rs!Almacen)
  Campo(0) = Strim(rs!Numero)
  Campo(1) = Strim(rs!Cliente)
  If CodMod_PedCli <> "" Then
    CargarDatosCliente False, False
  Else
    CargarDatosCliente True, False
  End If
  
  If IsNull(rs!SubCli) Then
    Campo(2) = "": ListCampo(2) = ""
  Else
    Campo(2) = Strim(rs!SubCli)
    ListCampo(2) = Campo(2) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, rs!Cliente, rs!SubCli)
  End If
  Campo(3) = Strim(rs!Empleado)
  ListCampo(3) = Campo(3) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, rs!Empleado)
  Campo(4) = Strim(rs!ruta)
  ListCampo(4) = Campo(4) + " - " + BuscarCampo(congst, nt_Rut, "codigo", tcNUM, "nombre", tcTXT, rs!ruta)
  Campo(5) = Strim(rs!Repartidor)
  ListCampo(5) = Campo(5) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, rs!Repartidor)
  If IsNull(rs!Observac) Then
    Campo(6) = ""
  Else
    Campo(6) = rs!Observac
  End If
  If IsNull(rs!forenv) Then
    Campo(7) = "": ListCampo(7) = ""
  Else
    Campo(7) = Strim(rs!forenv)
    ListCampo(7) = Campo(7) + " - " + BuscarCampo(congst, nt_ForEnv, "codigo", tcNUM, "nombre", tcTXT, rs!forenv)
  End If
  If IsNull(rs!transporte) Then
    Campo(8) = "": ListCampo(8) = ""
  Else
    Campo(8) = Strim(rs!transporte)
    ListCampo(8) = Campo(8) + " - " + BuscarCampo(congst, nt_Trans, "codigo", tcNUM, "nombre", tcTXT, rs!transporte)
  End If
  If IsNull(rs!notavis) Then
    Campo(9) = "": ListCampo(9) = ""
  Else
    Campo(9) = Strim(rs!notavis)
    ListCampo(9) = Campo(9) + " - " + BuscarCampo(congst, nt_NotAvis, "codigo", tcNUM, "nombre", tcTXT, rs!notavis)
  End If
  If IsNull(rs!gastrans) Then Campo(10) = "" Else Campo(10) = FNI(rs!gastrans)
  For i = 1 To 3
    If IsNull(rs.Fields("dto" + Strim(i))) Then Campo(10 + i) = "" Else Campo(10 + i) = FND(rs.Fields("dto" + Strim(i)))
  Next
  If Not IsNull(rs!cerrado) Then If rs!cerrado = "S" Then opCampo(0) = 1 Else opCampo(0) = 0
  If IsNull(rs!NumPedCli) Then Campo(14) = "" Else Campo(14) = rs!NumPedCli
  
  rs.Close: Set rs = Nothing
  'Borrar lineas previas
  congst.Execute "DELETE FROM " + basuLin
  congst.Execute "DELETE FROM " + basuLinPres
  congst.Execute "DELETE FROM " + basuLinServ
  'Cargar líneas
  cad = "INSERT INTO " + basuLin + " (numlin, numord, codart, descrip, "
  cad = cad + "cajas, unidades, kilos, precio, dtound, dtopor, prcneto, "
  cad = cad + "importe, tipiva, tipprec, kilcaj, kilund, impesp, tipalm, "
  cad = cad + "lote_tr, fchcad_tr, codtraz_tr, cerrado, observac, "
  cad = cad + "undcaj, campo_c, campo_u, campo_k) "
  cad = cad + "SELECT l.numlin, l.numord, l.codart, l.descrip, "
  cad = cad + "l.cajas, l.unidades, l.kilos, l.precio, l.dtound, l.dtopor, "
  cad = cad + "ROUND((l.precio-l.dtound)*(100-l.dtopor)/100," + Strim(DecPrc) + "), "
  cad = cad + "l.importe, l.tipiva, l.tipprec, l.kilcaj, l.kilund, l.impesp, l.tipalm, "
  cad = cad + "l.lote_tr, l.fchcad_tr, l.codtraz_tr, l.cerrado, l.observac, "
  cad = cad + "a.undcaj, c_pedcli, u_pedcli, k_pedcli "
  cad = cad + "FROM " + nt_PedCliLin + " l LEFT JOIN " + nt_Artic + " a ON l.codart = a.codigo "
  cad = cad + "WHERE l.codigo = " + cadSQL(CodMod_PedCli)
  cad = cad + " ORDER BY l.numord, l.numlin"
  congst.Execute cad
  cad = "INSERT INTO " + basuLinPres + " (numlin1, numlin2, codartorig, nomartorig, presprod, nompresprod, sala, nomsala, observac) "
  cad = cad + "SELECT l.numlin1, l.numlin2, l.codartorig, a.nombre, l.presprod, p.nombre, l.sala, s.nombre, l.observac "
  cad = cad + "FROM (((" + nt_PedCliLinPres + " l "
  cad = cad + "INNER JOIN " + nt_Artic + " a ON l.codartorig = a.codigo) "
  cad = cad + "INNER JOIN " + nt_PresProd + " p ON l.presprod = p.codigo) "
  cad = cad + "INNER JOIN " + nt_SalTrab + " s ON l.sala = s.codigo) "
  cad = cad + " WHERE l.codigo = " + cadSQL(CodMod_PedCli)
  cad = cad + " ORDER BY l.numlin1, l.numlin2"
  congst.Execute cad
  cad = "INSERT INTO " + basuLinServ + " (numlin1, numlin2, fecha, cajas, unidades, kilos, codfac, codalb, nlalb) "
  cad = cad + "SELECT numlin1, numlin2, fecha, cajas, unidades, kilos, codfac, codalb, nlalb "
  cad = cad + "FROM " + nt_PedCliLinSer + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  cad = cad + " ORDER BY numlin1, numlin2"
  congst.Execute cad
  'Poner los pedidos de obtención a estado='M' para indicar que están modificando el pedido y que de momento no se pueden hacer
  cad = "UPDATE " + nt_PedObten1 + " SET "
  cad = cad + "estado = 'M', modcodpt = " + Strim(CodPT) + ", modcoduser = " + Strim(CodUser)
  cad = cad + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E','C')"
  congst.Execute cad
  RenumerarOrdenLineas basuLin, True
  FormatoLineas True
  FormatoLinPres True
  FormatoLinServ True
  cad = "SELECT TOP 1 numlin, codart FROM " + basuLin + " ORDER BY numord, numlin"
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If Not rs.BOF And Not rs.EOF Then
    Linea_Cargada = rs!numlin
    If IsNull(rs!CodArt) Then Articulo_Cargado = "" Else Articulo_Cargado = rs!CodArt
  Else
    Linea_Cargada = 0: Articulo_Cargado = ""
  End If
  rs.Close: Set rs = Nothing
  CargarLinPres
  CargarLinServ
  PonStock
  CargarVentasCliente
  FormatoConsum True
  CargarUltVenCliArt
  'Anotar el movimiento de ver, cargar documento
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1) VALUES ("
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedCli) + ", "
  cad = cad + Strim(tmmrVer) + ", "
  cad = cad + cadSQL(CodMod_PedCli) + ")"
  congst.Execute cad
End Sub

Private Sub CargarUltVenCliArt()
  Dim cad As String
  cad = "Ultimas ventas. Artículo: " + Articulo_Cargado + " " + BuscarCampo(congst, nt_Artic, "codigo", tcTXT, "nombre", tcTXT, Articulo_Cargado)
  cad = cad + "  /  Cliente: " + Strim(val(Campo(1))) + " " + BuscarCampo(congst, nt_CliBasic, "codigo", tcNUM, "nombre", tcTXT, val(Campo(1)))
  If ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(1)), val(Campo(2))) Then
    cad = cad + " / " + Strim(val(Campo(2))) + " " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(1)), val(Campo(2)))
  End If
  UltVenCliArt.Caption = cad
  cad = "SELECT fecha, dto1, dto2, dto3, cajas, unidades, kilos, "
  cad = cad + "precio, dtound, dtopor, importe, tipprec, prneto, lote, fchcad codfac, codalb, numord "
  cad = cad + "FROM " + basuVenCli + " WHERE codart = " + cadSQL(Articulo_Cargado)
  cad = cad + " ORDER BY fecha DESC, ISNULL(codfac, '') DESC, codalb DESC, numord"
  dcReg(102).RecordSource = cad
  FormatoUltVenCliArt True
End Sub

Private Sub CargarVentasCliente()
  If Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(1))) Then Exit Sub
  Dim cad As String
  
  'Si el cliente es el mismo que ya hemos cargado con anterioridad, no recargamos
  If val(Campo(1)) = CliConsum And val(Campo(2)) = SubCliConsum Then Exit Sub
  CliConsum = val(Campo(1)): SubCliConsum = val(Campo(2))
  If SubCliConsum <= 0 Or Not ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, CliConsum, SubCliConsum) Then SubCliConsum = 0
  congst.Execute "DELETE FROM " + basuConsum
  congst.Execute "DELETE FROM " + basuVenCli
  'Cargamos los registros de albaranes pendientes de facturar
  cad = "INSERT INTO " + basuVenCli + " (fecha, dto1, dto2, dto3, NumLin, numord, "
  cad = cad + "codart, Descrip, cajas, Unidades, kilos, precio, dtoUnd, dtoPor, Importe, "
  cad = cad + "TipPrec, prneto, lote, fchcad, CodFac, codalb) "
  cad = cad + "SELECT ca.fecha, ca.dto1, ca.dto2, ca.dto3, la.numlin, la.numord, "
  cad = cad + "la.codart, la.descrip, la.cajas, la.unidades, la.kilos, la.precio, "
  cad = cad + "la.dtound, la.dtopor, la.importe, la.tipprec, null, "
  cad = cad + "(SELECT TOP 1 lote FROM " + nt_TrazLinAlb + " WHERE codigo = la.codigo AND numlin1 = la.numlin ORDER BY numlin2), "
  cad = cad + "(SELECT TOP 1 fchcad FROM " + nt_TrazLinAlb + " WHERE codigo = la.codigo AND numlin1 = la.numlin ORDER BY numlin2), "
  cad = cad + "null, ca.codigo FROM "
  cad = cad + nt_LinAlb + " la INNER JOIN " + nt_CabAlb + " ca ON la.codigo = ca.codigo WHERE "
  cad = cad + "ca.cliente = " + Strim(CliConsum)
  If SubCliConsum > 0 Then cad = cad + " AND ca.subcli = " + Strim(SubCliConsum)
  cad = cad + " AND ABS(DATEDIFF(""d""," + FchSQL(Date) + ",ca.fecha)) <= " + Strim(DiasConsumo)
  cad = cad + " ORDER BY ca.fecha, ca.codigo, la.numlin"
  congst.Execute cad
  'Cargamos los registros de facturas
  cad = "INSERT INTO " + basuVenCli + " (fecha, dto1, dto2, dto3, NumLin, numord, "
  cad = cad + "codart, Descrip, cajas, Unidades, kilos, precio, dtoUnd, dtoPor, Importe, "
  cad = cad + "TipPrec, prneto, lote, fchcad, CodFac, codalb) "
  cad = cad + "SELECT ca.fecha, ca.dto1, ca.dto2, ca.dto3, la.numlin, la.numord, "
  cad = cad + "la.codart, la.descrip, la.cajas, la.unidades, la.kilos, la.precio, "
  cad = cad + "la.dtound, la.dtopor, la.importe, la.tipprec, null, "
  cad = cad + "(SELECT TOP 1 lote FROM " + nt_TrazLinAlbFac + " WHERE codfac = la.codfac AND codalb = la.codalb AND numlin1 = la.numlin ORDER BY numlin2), "
  cad = cad + "(SELECT TOP 1 fchcad FROM " + nt_TrazLinAlbFac + " WHERE codfac = la.codfac AND codalb = la.codalb AND numlin1 = la.numlin ORDER BY numlin2), "
  cad = cad + "ca.codfac, ca.codalb FROM "
  cad = cad + nt_LinAlbFac + " la INNER JOIN " + nt_CabAlbFac + " ca ON la.codfac = ca.codfac AND la.codalb = ca.codalb WHERE "
  cad = cad + "ca.cliente = " + Strim(CliConsum)
  If SubCliConsum > 0 Then cad = cad + " AND ca.subcli = " + Strim(SubCliConsum)
  cad = cad + " AND ABS(DATEDIFF(""d""," + FchSQL(Date) + ",ca.fecha)) <= " + Strim(DiasConsumo)
  cad = cad + " ORDER BY ca.fecha, ca.codfac, ca.codalb, la.numlin"
  congst.Execute cad
  'Calculamos el precio neto
  congst.Execute "UPDATE " + basuVenCli + " SET importe = importe * (100 - dto1) / 100"
  congst.Execute "UPDATE " + basuVenCli + " SET importe = importe * (100 - dto2) / 100"
  congst.Execute "UPDATE " + basuVenCli + " SET importe = importe * (100 - dto3) / 100"
  congst.Execute "UPDATE " + basuVenCli + " SET importe = ROUND(importe, " + Strim(DecImp) + ")"
  congst.Execute "UPDATE " + basuVenCli + " SET prneto = ROUND(importe / unidades, " + Strim(DecPrc) + ") WHERE tipprec = 'U' AND unidades <> 0"
  congst.Execute "UPDATE " + basuVenCli + " SET prneto = ROUND(importe / kilos, " + Strim(DecPrc) + ") WHERE tipprec <> 'U' AND kilos <> 0"
  'Acumulamos por artículo
  cad = "INSERT INTO " + basuConsum + " (codart, cajas, unidades, kilos, importe) "
  cad = cad + "SELECT codart, SUM(cajas), SUM(unidades), SUM(kilos), SUM(importe) "
  cad = cad + "FROM " + basuVenCli + " GROUP BY codart"
  congst.Execute cad
  cad = "UPDATE " + basuConsum + " SET "
  cad = cad + "descrip = a.nombre, tipprec = a.tipprec FROM "
  cad = cad + basuConsum + " b, " + nt_Artic + " a WHERE "
  cad = cad + "b.codart = a.codigo"
  congst.Execute cad
  congst.Execute "UPDATE " + basuConsum + " SET prmedio = ROUND(importe / unidades, " + Strim(DecPrc) + ") WHERE tipprec = 'U' AND unidades <> 0"
  congst.Execute "UPDATE " + basuConsum + " SET prmedio = ROUND(importe / kilos, " + Strim(DecPrc) + ") WHERE tipprec <> 'U' AND kilos <> 0"
  'Poner los títulos de las listas
  cad = "ÚLTIMAS VENTAS. "
  If SubCliConsum > 0 Then
    cad = cad + UCase(Left(nomSCs, 1)) + Right(nomSCs, Len(nomSCs) - 1) + ": "
    cad = cad + Strim(CliConsum) + " - " + BuscarCampo(congst, nt_CliBasic, "codigo", tcNUM, "nombre", tcTXT, CliConsum)
    cad = cad + " / " + Strim(SubCliConsum) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, CliConsum, SubCliConsum)
  Else
    cad = cad + "Cliente: " + Strim(CliConsum) + " - " + BuscarCampo(congst, nt_CliBasic, "codigo", tcNUM, "nombre", tcTXT, CliConsum)
  End If
  UltVenCli.Caption = cad
  cad = "SELECT fecha, dto1, dto2, dto3, codart, descrip, cajas, unidades, kilos, "
  cad = cad + "precio, dtound, dtopor, importe, tipprec, prneto, lote, fchcad, codfac, codalb, numord "
  cad = cad + "FROM " + basuVenCli + " ORDER BY fecha DESC, ISNULL(codfac, '') DESC, codalb DESC, numord"
  dcReg(103).RecordSource = cad
  FormatoUltVenCli True
End Sub

Private Sub ComprobarPedidosCliente()
  Dim cad As String
  
  'Mirar si hay pedidos abiertos de este cliente / subcliente
  If CodMod_PedCli = "" And _
     ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(1))) Then
    'Comprobar subcliente
    If val(Campo(2)) > 0 And ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(1)), val(Campo(2))) Then
      Campo(2) = Strim(val(Campo(2)))
      ListCampo(2) = Campo(2) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(1)), val(Campo(2)))
    ElseIf val(ListCampo(2)) > 0 And ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(1)), val(ListCampo(2))) Then
      Campo(2) = Strim(val(ListCampo(2)))
      ListCampo(2) = Campo(2) + " - " + BuscarCampo2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, "nombre", tcTXT, val(Campo(1)), val(Campo(2)))
    Else
      Campo(2) = "": ListCampo(2) = ""
    End If
    btSelPed.OrigenDatos = origenDatosSQL
    Set btSelPed.conexion = congst
    If Campo(2) = "" Then
      btSelPed.Titulo = "Pedidos abiertos del cliente: " + Campo(1)
      If nomSCm Then cad = "Nombre del " + nomSCs Else cad = "Nombre de la " + nomSCs
      cad = "|^Fecha" + Space(8) + "|^A|>Número|>Cdg." + Space(4) + "|" + cad
      cad = cad + "|>Cajas" + Space(5) + "|>Unidades" + Space(3) + "|>Kilos" + Space(8) + "|^Cdg.Ped.Cli." + Space(10)
      cad = cad + "|^Num.Ped.Cliente" + "|<Observaciones"
      btSelPed.formato = cad
      cad = "SELECT dbo.Formatofecha(c.fecha,2,'-'), c.almacen, c.numero, c.subcli, s.nombre, "
      cad = cad + "SUM(ISNULL(l.cajas,0)), "
      cad = cad + "CAST(SUM(ISNULL(l.unidades,0)) AS DECIMAL(19,5)), "
      cad = cad + "CAST(SUM(ISNULL(l.kilos,0)) AS DECIMAL(19,5)), c.codigo, c.numpedcli as numpedcliente, c.observac as observaciones "
      cad = cad + "FROM ((" + nt_PedCliLin + " l "
      cad = cad + "INNER JOIN " + nt_PedCliCab + " c ON l.codigo = c.codigo) "
      cad = cad + "LEFT JOIN " + nt_CliSub + " s ON c.cliente = s.codigo AND c.subcli = s.subcli) "
      cad = cad + "WHERE c.cliente = " + Strim(val(Campo(1))) + " AND c.cerrado <> 'S' "
      cad = cad + "GROUP BY c.codigo, c.fecha, c.almacen, c.numero, c.subcli, s.nombre, c.observac, c.numpedcli "
      cad = cad + "ORDER BY c.codigo DESC"
      btSelPed.SQLSelect = cad
      If btSelPed.Buscar Then
        If btSelPed.Campo(9) <> "" Then
          CargarPedidoCliente btSelPed.Campo(9)
          PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
        End If
      End If
    Else
      If nomSCm Then cad = "del " + nomSCs Else cad = "de la " + nomSCs
      btSelPed.Titulo = "Pedidos abiertos " + cad + ": " + Campo(1) + "/" + Campo(2)
      cad = "|^Fecha" + Space(8) + "|^A|>Número|>Cajas" + Space(5) + "|>Unidades" + Space(3)
      cad = cad + "|>Kilos" + Space(8) + "|^Cdg.Ped.Cli." + Space(10)
      cad = cad + "|^Num.Ped.Cliente" + "|<Observaciones"
      btSelPed.formato = cad
      cad = "SELECT dbo.FormatoFecha(c.fecha,2,'-'), c.almacen, c.numero, "
      cad = cad + "SUM(ISNULL(l.cajas,0)), "
      cad = cad + "CAST(SUM(ISNULL(l.unidades,0)) AS DECIMAL(19,5)), "
      cad = cad + "CAST(SUM(ISNULL(l.kilos,0)) AS DECIMAL(19,5)), c.codigo, c.numpedcli as numpedcliente, c.observac as observaciones "
      cad = cad + "FROM " + nt_PedCliLin + " l INNER JOIN " + nt_PedCliCab + " c ON l.codigo = c.codigo "
      cad = cad + "WHERE c.cliente = " + Strim(val(Campo(1))) + " AND "
      cad = cad + "c.subcli = " + Strim(val(Campo(2))) + " AND c.cerrado <> 'S' "
      cad = cad + "GROUP BY c.codigo, c.fecha, c.almacen, c.numero, c.observac, c.numpedcli "
      cad = cad + "ORDER BY c.codigo DESC"
      btSelPed.SQLSelect = cad
      If btSelPed.Buscar Then
        If btSelPed.Campo(7) <> "" Then
          CargarPedidoCliente btSelPed.Campo(7)
          PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
        End If
      End If
    End If
    DoEvents
    SendKeys "", True
    DoEvents
  End If
  
End Sub

Private Function ComprobarPrecios() As Integer
  Dim u As Double, p As Double, du As Double, dp As Double
  
  ComprobarPrecios = 0
  On Error Resume Next
  u = VVal(Lineas.Columns(6).text): If err.number > 0 Then u = 0: err.Clear
  If Lineas.Columns(14).text = "U" Then u = VVal(Lineas.Columns(5).text)
  p = VVal(Lineas.Columns(7).text): If err.number > 0 Then p = 0: err.Clear
  du = VVal(Lineas.Columns(8).text): If err.number > 0 Then du = 0: err.Clear
  dp = VVal(Lineas.Columns(9).text): If err.number > 0 Then dp = 0: err.Clear
  On Error GoTo 0
  If dp > 0 Then
    If ComprobarDescuentoMaximoLinea(tDocPedCli, dp) Then
      Lineas.Columns(9).value = 0: dp = 0
      ComprobarPrecios = 9
    End If
  End If
  Lineas.Columns(10).value = RdP((p - du) * (100 - dp) / 100)
  If p <> 0 Then
    Lineas.Columns(11).value = CalcularImporteLinea(u, p, du, dp)
    If ComprobarVariacionPrecio(tDocPedCli, Lineas.Columns(2).text, p, du, dp) Then
      Lineas.Columns(7).value = 0
      Lineas.Columns(8).value = 0
      Lineas.Columns(9).value = 0
      Lineas.Columns(10).value = 0
      Lineas.Columns(11).value = 0
      ComprobarPrecios = 7
    End If
  End If
End Function

Private Function ContarLineas() As Integer
  Dim cad As String
  Dim rs As Recordset
  ContarLineas = 0
  cad = "SELECT COUNT(*) as num FROM " + basuLin + " WHERE descrip IS NOT NULL AND descrip <> ''"
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then ContarLineas = rs!Num
  rs.Close: Set rs = Nothing
End Function

Private Sub CrearPedidosObtencion(ByVal Cod As String)
  Dim cad As String, cpt As String, c1 As String
  Dim rs As Recordset
  Dim Num As Long
  
  cad = "SELECT MAX(numero) as num FROM " + nt_PedObten1 + " WHERE "
  cad = cad + "fecha = " + FchSQL(CDate(FchCampo(0))) + " AND almacen = " + Strim(val(ListCampo(0)))
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  Num = 0: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then Num = rs!Num
  rs.Close: Set rs = Nothing
  cad = "SELECT l.numlin FROM " + nt_PedCliLin + " l WHERE "
  cad = cad + "l.codigo = " + cadSQL(Cod) + " AND "
  c1 = "(SELECT COUNT(*) FROM " + nt_PedCliLinPres + " WHERE codigo = " + cadSQL(Cod) + " AND numlin1 = l.numlin)"
  cad = cad + "ISNULL(" + c1 + ",0) > 0 AND " 'La línea tiene presentaciones
  c1 = "(SELECT COUNT(*) FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(Cod) + " AND nlpedcli = l.numlin)"
  cad = cad + "ISNULL(" + c1 + ",0) = 0" 'No se han creado pedidos de obtención de esta línea
  Set rs = New Recordset
  rs.CursorLocation = adUseClient
  rs.Open cad, congst, adOpenStatic, adLockReadOnly
  While Not rs.EOF
    'Crear cabecera pedido obtención
    Num = Num + 1: cpt = codPedObten(CDate(FchCampo(0)), val(ListCampo(0)), Num)
    cad = "INSERT INTO " + nt_PedObten1 + " (codigo, fecha, almacen, numero, estado, empleado, "
    cad = cad + "codart, cajas, unidades, kilos, observac, codpedcli, nlpedcli, "
    cad = cad + "fechahora, coduser, codpt) "
    cad = cad + "SELECT "
    cad = cad + cadSQL(cpt) + ", "
    cad = cad + FchSQL(CDate(FchCampo(0))) + ", "
    cad = cad + Strim(val(ListCampo(0))) + ", "
    cad = cad + Strim(Num) + ", "
    cad = cad + cadSQL("") + ", " 'Estado
    cad = cad + Strim(val(Campo(3))) + ", "
    cad = cad + "codart, cajas, unidades, kilos, "
    cad = cad + "observac , " + cadSQL(Cod) + ", numlin, "
    cad = cad + FchHrSQL(Date, Time) + ", "
    cad = cad + Strim(CodUser) + ", "
    cad = cad + Strim(CodPT)
    cad = cad + " FROM " + nt_PedCliLin + " WHERE "
    cad = cad + "codigo = " + cadSQL(Cod) + " AND numlin = " + Strim(rs!numlin)
    congst.Execute cad
    'Anotar el movimiento de creación
    cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1) VALUES ("
    cad = cad + FchSQL(Date) + ", "
    cad = cad + HrSQL(Time) + ", "
    cad = cad + Strim(CodPT) + ", "
    cad = cad + Strim(CodUser) + ", "
    cad = cad + Strim(OpPrg) + ", "
    cad = cad + Strim(tdmrPedObten) + ", "
    cad = cad + Strim(tmmrCrear) + ", "
    cad = cad + cadSQL(Cod) + ")"
    congst.Execute cad
    'Lineas del pedido de obtención
    cad = "INSERT INTO " + nt_PedObten2 + " (codigo, numlin, codartorig, presprod, sala, observac, estado) "
    cad = cad + "SELECT " + cadSQL(cpt) + ", numlin2, codartorig, presprod, sala, observac, '' "
    cad = cad + "FROM " + nt_PedCliLinPres + " WHERE "
    cad = cad + "codigo = " + cadSQL(Cod) + " AND numlin1 = " + Strim(rs!numlin)
    congst.Execute cad
    rs.MoveNext
  Wend
  rs.Close: Set rs = Nothing
End Sub

'Tipo: 1 - Primero
'      2 - Anterior
'      3 - Siguiente
'      4 - Último
Private Sub Desplazar(ByVal Tipo As Integer)
  Dim con As String, cad As String, Cod As String, men As String
  Dim rs As Recordset
  Dim ControlDesplaz As Variant
  
  con = "": men = ""
  NoEjecutarLostFocus = True
  Set ControlDesplaz = Campo(0)
  On Error Resume Next
    cad = Me.ActiveControl.Name
    If err.number > 0 Then Espera 500: cad = Me.ActiveControl.Name
  On Error GoTo 0
  Select Case cad
    Case Campo(0).Name, ListCampo(0).Name
      Select Case Me.ActiveControl.Index
        Case 0 'Almacén
          If Me.ActiveControl = ListCampo(0).Name Then
            If ExistRegistro(congst, nt_Almac, "codigo", tcNUM, val(ListCampo(Me.ActiveControl.Index))) Then
              con = "almacen = " + Strim(val(ListCampo(Me.ActiveControl.Index)))
              Set ControlDesplaz = ListCampo(Me.ActiveControl.Index)
              men = " de este almacén"
            End If
          End If
        Case 1 'Cliente
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "cliente = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de este cliente"
          End If
        Case 2 'Subcliente
          If val(Campo(Me.ActiveControl.Index - 1)) > 0 And val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(Me.ActiveControl.Index - 1)), val(Campo(Me.ActiveControl.Index))) Then
            con = "cliente = " + Strim(val(Campo(Me.ActiveControl.Index - 1))) + " AND subcli = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de este subcliente"
          End If
        Case 3 'Vendedor
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_Emp, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "empleado = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de este vendedor"
          End If
        Case 4 'Ruta
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_Rut, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "ruta = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de esta ruta"
          End If
        Case 5 'Repartidor
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_Emp, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "repartidor = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de este repartidor"
          End If
        Case 7 'Forma de envío
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_ForEnv, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "forenv = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de esta forma de envío"
          End If
        Case 8 'Transporte
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_Trans, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "transporte = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de este transporte"
          End If
        Case 9 'Nota de aviso
          If val(Campo(Me.ActiveControl.Index)) > 0 And _
             ExistRegistro(congst, nt_NotAvis, "codigo", tcNUM, val(Campo(Me.ActiveControl.Index))) Then
            con = "notavis = " + Strim(val(Campo(Me.ActiveControl.Index)))
            Set ControlDesplaz = Campo(Me.ActiveControl.Index)
            men = " de esta nota de aviso"
          End If
      End Select
    Case FchCampo(0).Name
      Select Case Me.ActiveControl.Index
        Case 0 'Fecha
          If IsDate(FchCampo(Me.ActiveControl.Index)) Then
            con = "fecha = " + FchSQL(CDate(FchCampo(Me.ActiveControl.Index)))
            Set ControlDesplaz = FchCampo(Me.ActiveControl.Index)
            men = " de esta fecha"
          End If
      End Select
  End Select
  Cod = CodPedidoCliente(CDate(FchCampo(0)), val(ListCampo(0)), val(Campo(0)))
  If Not ExistRegistro(congst, nt_PedCliCab, "codigo", tcTXT, Cod) Then Cod = ""
  Select Case Tipo
    Case 1 'Primero
      cad = "SELECT TOP 1 * FROM " + nt_PedCliCab
      If con <> "" And Cod <> "" Then
        cad = cad + " WHERE " + con + " AND codigo < " + cadSQL(Cod)
      ElseIf con <> "" Then
        cad = cad + " WHERE " + con
      ElseIf Cod <> "" Then
        cad = cad + " WHERE codigo < " + cadSQL(Cod)
      End If
      cad = cad + " ORDER BY codigo"
    Case 2 'Anterior
      cad = "SELECT TOP 1 * FROM " + nt_PedCliCab
      If con <> "" And Cod <> "" Then
        cad = cad + " WHERE " + con + " AND codigo < " + cadSQL(Cod)
      ElseIf con <> "" Then
        cad = cad + " WHERE " + con
      ElseIf Cod <> "" Then
        cad = cad + " WHERE codigo < " + cadSQL(Cod)
      End If
      cad = cad + " ORDER BY codigo DESC"
    Case 3 'Siguiente
      cad = "SELECT TOP 1 * FROM " + nt_PedCliCab
      If con <> "" And Cod <> "" Then
        cad = cad + " WHERE " + con + " AND codigo > " + cadSQL(Cod)
      ElseIf con <> "" Then
        cad = cad + " WHERE " + con
      ElseIf Cod <> "" Then
        cad = cad + " WHERE codigo > " + cadSQL(Cod)
      End If
      cad = cad + " ORDER BY codigo"
    Case 4 'Último
      cad = "SELECT TOP 1 * FROM " + nt_PedCliCab
      If con <> "" And Cod <> "" Then
        cad = cad + " WHERE " + con + " AND codigo > " + cadSQL(Cod)
      ElseIf con <> "" Then
        cad = cad + " WHERE " + con
      ElseIf Cod <> "" Then
        cad = cad + " WHERE codigo > " + cadSQL(Cod)
      End If
      cad = cad + " ORDER BY codigo DESC"
  End Select
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  Cod = "": If Not rs.BOF And Not rs.EOF Then Cod = rs!Codigo
  rs.Close: Set rs = Nothing
  If Cod <> "" Then
    CargarPedidoCliente Cod
  Else
    Select Case Tipo
      Case 1: cad = "Este es el primer registro" + men
      Case 2: cad = "No hay registros anteriores" + men
      Case 3: cad = "No hay registros posteriores" + men
      Case 4: cad = "Este es el último registro" + men
    End Select
    MsgBox cad, vbInformation, Me.Caption
  End If
  'Si hemos realizado desplazamientos desde un control, ese control debe ponerse en foco para mantener la misma acotación de desplazamiento
  On Error Resume Next
  DoEvents: If ControlDesplaz.Enabled Then ControlDesplaz.SetFocus: DoEvents: ControlDesplaz.SetFocus
  On Error GoTo 0
  NoEjecutarLostFocus = False
End Sub

Private Sub Eliminar()
  If SoloLectura Then AccesoSoloLectura OpPrg: Exit Sub
  Dim cad As String
  Dim i As Integer
  
  If CodMod_PedCli = "" And ContarLineas = 0 Then IniciarCampos True: Campo(1).SetFocus: Exit Sub
  If CodMod_PedCli = "" Then
    cad = "¿ Está seguro de cancelar este pedido que está introduciendo ?"
    If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbYes Then
      IniciarCampos True
      Campo(1).SetFocus
    Else
      PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
    End If
    Exit Sub
  End If
  'Pedido ya grabado, comprobamos datos
  If ExistRegistro(congst, nt_PedCliLinSer, "codigo", tcTXT, CodMod_PedCli) Then
    cad = "No se puede eliminar este pedido porque tiene líneas servidas"
    MsgBox cad, vbExclamation, Me.Caption
    Exit Sub
  End If
  If ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "T") Or _
     ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "E") Then
    cad = "No se puede eliminar este pedido porque tiene pedidos de obtención completados o en curso."
    MsgBox cad, vbExclamation, Me.Caption
    Exit Sub
  End If
  If ExistRegistro(congst, nt_TransCab, "codpedcli", tcTXT, CodMod_PedCli) Then
    cad = "No se puede eliminar este pedido porque tiene transformaciones asociadas."
    MsgBox cad, vbExclamation, Me.Caption
    Exit Sub
  End If
  cad = "¿ Está seguro de anular este pedido ?"
  If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
  On Error GoTo TrError
  congst.BeginTrans
    cad = ""
    If ExistRegistro(congst, nt_PedCliLinSer, "codigo", tcTXT, CodMod_PedCli) Or _
       ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "T") Or _
       ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "E") Or _
       ExistRegistro(congst, nt_TransCab, "codpedcli", tcTXT, CodMod_PedCli) Then
      cad = "No se puede anular este pedido porque:" + vbNewLine
      cad = cad + " - Se han servido líneas o" + vbNewLine
      cad = cad + " - Se han asociado pedidos de obtención (completados o en curso) o " + vbNewLine
      cad = cad + " - Se han asociado transformaciones." + vbNewLine
    Else
      Anular
    End If
  congst.CommitTrans
  On Error GoTo 0
  If cad <> "" Then MsgBox cad, vbExclamation, Me.Caption: Exit Sub
  IniciarCampos True
  Campo(1).SetFocus
  Exit Sub
TrError:
  congst.RollbackTrans
  cad = "ERROR: No se ha podido completar la anulación." + vbNewLine
  cad = cad + vbNewLine + vbTab + Strim(err.number) + " " + err.Description
  For i = 0 To congst.Errors.Count - 1
    cad = cad + vbNewLine + vbTab + Strim(congst.Errors(i).number) + " " + congst.Errors(i).Description
  Next
  MsgBox cad, vbCritical, Me.Caption
End Sub

Private Sub FormatoConsum(ByVal Actualizar As Boolean)
  Dim i As Integer
  Dim bm As Variant
  If Actualizar Then
    On Error Resume Next
    bm = dcReg(105).Recordset.Bookmark
    dcReg(105).Refresh: Consum.Refresh
    dcReg(105).Recordset.Bookmark = bm
    On Error GoTo 0
  End If
  i = -1
  With Consum
    i = i + 1
    .Columns(i).Caption = "Código"
    .Columns(i).DataField = "codart"
    .Columns(i).Width = 800 * wB
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Descripción artículo"
    .Columns(i).DataField = "descrip"
    .Columns(i).Width = 2000 * wB + wA
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Cajas"
    .Columns(i).DataField = "cajas"
    .Columns(i).Width = 600 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(0, False, False)
    i = i + 1
    .Columns(i).Caption = "Unidades"
    .Columns(i).DataField = "unidades"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecUnd, False, False)
    i = i + 1
    .Columns(i).Caption = "Kilos"
    .Columns(i).DataField = "kilos"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecKil, False, False)
    i = i + 1
    .Columns(i).Caption = "TP"
    .Columns(i).DataField = "tipprec"
    .Columns(i).Width = 250 * wB
    .Columns(i).Alignment = dbgCenter
    i = i + 1
    .Columns(i).Caption = "Prc.Medio"
    .Columns(i).DataField = "prmedio"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "Importe"
    .Columns(i).DataField = "importe"
    .Columns(i).Width = 1000 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecImp, True, False)
  End With
End Sub

Private Sub FormatoLineas(ByVal Actualizar As Boolean)
  Dim i1 As Integer, i2 As Integer, pos(1) As Integer
  Dim bm As Variant
  Dim WAcum As Double
  Dim l As Single
  
  If Actualizar Then
    On Error Resume Next
    bm = dcReg(100).Recordset.Bookmark
    dcReg(100).Refresh: Lineas.Refresh
    dcReg(100).Recordset.Bookmark = bm
    On Error GoTo 0
  End If
  i1 = -1: WAcum = 0
  With Lineas
    i1 = i1 + 1
    .Columns(i1).Caption = "NºL"
    .Columns(i1).DataField = "numlin"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).Caption = "Nº"
    .Columns(i1).DataField = "numord"
    .Columns(i1).Width = 300 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).Locked = True
    i1 = i1 + 1: pos(0) = i1
    .Columns(i1).Caption = "Código"
    .Columns(i1).DataField = "codart"
    .Columns(i1).Width = 800 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgLeft
    i1 = i1 + 1
    .Columns(i1).Caption = "Descripción artículo"
    .Columns(i1).DataField = "descrip"
    .Columns(i1).Width = 2000 * wB + wA: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgLeft
    i1 = i1 + 1: pos(1) = i1
    .Columns(i1).Caption = "Cjs."
    .Columns(i1).DataField = "cajas"
    .Columns(i1).Width = 600 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(0, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Und."
    .Columns(i1).DataField = "unidades"
    .Columns(i1).Width = 900 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(DecUnd, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Kg."
    .Columns(i1).DataField = "kilos"
    .Columns(i1).Width = 900 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(DecKil, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Precio"
    .Columns(i1).DataField = "precio"
    .Columns(i1).Width = 900 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(DecPrc, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Dt.Un."
    .Columns(i1).DataField = "dtound"
    .Columns(i1).Width = 700 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(DecPrc, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "% Dt."
    .Columns(i1).DataField = "dtopor"
    .Columns(i1).Width = 500 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    .Columns(i1).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Prc.Neto"
    .Columns(i1).DataField = "prcneto"
    .Columns(i1).Width = 800 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgRight
    '.Columns(i1).Locked = True
    .Columns(i1).NumberFormat = FormatoNumero(DecPrc, False, False)
    i1 = i1 + 1
    .Columns(i1).Caption = "Importe"
    .Columns(i1).DataField = "importe"
    .Columns(i1).Visible = False 'No valoramos los pedidos, porque en la mayoria de los casos no sabemos el peso final
    i1 = i1 + 1
    .Columns(i1).Caption = "TI"
    .Columns(i1).DataField = "tipiva"
    .Columns(i1).Width = 250 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgCenter
    i1 = i1 + 1
    .Columns(i1).Caption = "C"
    .Columns(i1).DataField = "cerrado"
    .Columns(i1).Width = 250 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgCenter
    i1 = i1 + 1
    .Columns(i1).Caption = "TP"
    .Columns(i1).DataField = "tipprec"
    .Columns(i1).Width = 250 * wB: WAcum = WAcum + .Columns(i1).Width
    .Columns(i1).Alignment = dbgCenter
    .Columns(i1).Locked = True
    i1 = i1 + 1
    .Columns(i1).Caption = "Observaciones"
    .Columns(i1).DataField = "observac"
    If .Width - WAcum - 650 > 1000 Then
      .Columns(i1).Width = .Width - WAcum - 650
    Else
      .Columns(i1).Width = 2000 * wB
    End If
    .Columns(i1).Alignment = dbgLeft
    i1 = i1 + 1
    .Columns(i1).DataField = "undcaj"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "kilcaj"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "kilund"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "impesp"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "tipalm"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "campo_c"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "campo_u"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "campo_k"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "lote_tr"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "fchcad_tr"
    .Columns(i1).Visible = False
    i1 = i1 + 1
    .Columns(i1).DataField = "codtraz_tr"
    .Columns(i1).Visible = False
    For i2 = 0 To 1
      l = 325
      For i1 = 0 To pos(i2) - 1
        If .Columns(i1).Visible Then l = l + .Columns(i1).Width
      Next
      txtLin(i2).Left = .Left + l
      txtLin(i2).Top = Lineas.Top - txtLin(i2).Height
      l = 0
      For i1 = pos(i2) To pos(i2) + 2 + (i2 = 0)
        If .Columns(i1).Visible Then l = l + .Columns(i1).Width
      Next
      txtLin(i2).Width = l
    Next
  End With
  cargarAnchosControl Lineas, Me.Name, Lineas.Name
End Sub

Private Sub FormatoLinPres(ByVal Actualizar As Boolean)
  Dim i As Integer
  Dim bm As Variant
  Dim WAcum As Double
  If Actualizar Then
    On Error Resume Next
    bm = dcReg(101).Recordset.Bookmark
    dcReg(101).Refresh: LinPres.Refresh
    dcReg(101).Recordset.Bookmark = bm
    On Error GoTo 0
  End If
  i = -1: WAcum = 0
  With LinPres
    i = i + 1
    .Columns(i).Caption = "NL1"
    .Columns(i).DataField = "numlin1"
    .Columns(i).Visible = False
    i = i + 1
    .Columns(i).Caption = "NL2"
    .Columns(i).DataField = "numlin2"
    .Columns(i).Visible = False
    i = i + 1
    .Columns(i).Caption = "Cdg"
    .Columns(i).DataField = "codartorig"
    .Columns(i).Width = 1000 * wB: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Artículo origen"
    .Columns(i).DataField = "nomartorig"
    .Columns(i).Width = 2000 * wB + wA: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    .Columns(i).Locked = True
    i = i + 1
    .Columns(i).Caption = "Cdg"
    .Columns(i).DataField = "presprod"
    .Columns(i).Width = 600 * wB: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Presentación / Manipulación"
    .Columns(i).DataField = "nompresprod"
    .Columns(i).Width = 2000 * wB + wA: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    .Columns(i).Locked = True
    i = i + 1
    .Columns(i).Caption = "Cdg."
    .Columns(i).DataField = "sala"
    .Columns(i).Width = 600 * wB: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Sala"
    .Columns(i).DataField = "nomsala"
    .Columns(i).Width = 1500 * wB: WAcum = WAcum + .Columns(i).Width
    .Columns(i).Alignment = dbgLeft
    .Columns(i).Locked = True
    i = i + 1
    .Columns(i).Caption = "Observaciones"
    .Columns(i).DataField = "observac"
    If .Width - WAcum - 650 > 1000 Then
      .Columns(i).Width = .Width - WAcum - 650
    Else
      .Columns(i).Width = 2000 * wB
    End If
    .Columns(i).Alignment = dbgLeft
  End With
End Sub

Private Sub FormatoLinServ(ByVal Actualizar As Boolean)
  Dim i As Integer
  Dim bm As Variant
  If Actualizar Then
    On Error Resume Next
    bm = dcReg(104).Recordset.Bookmark
    dcReg(104).Refresh: LinServ.Refresh
    dcReg(104).Recordset.Bookmark = bm
    On Error GoTo 0
  End If
  i = -1
  With LinServ
    i = i + 1
    .Columns(i).Caption = "NºL"
    .Columns(i).DataField = "numlin2"
    .Columns(i).Width = 400 * wB
    .Columns(i).Alignment = dbgRight
    i = i + 1
    .Columns(i).Caption = "Fecha"
    .Columns(i).DataField = "fecha"
    .Columns(i).Width = 750 * wB
    .Columns(i).Alignment = dbgCenter
    .Columns(i).NumberFormat = Fch8Format
    i = i + 1
    .Columns(i).Caption = "Cajas"
    .Columns(i).DataField = "cajas"
    .Columns(i).Width = 600 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(0, False, False)
    i = i + 1
    .Columns(i).Caption = "Unidades"
    .Columns(i).DataField = "unidades"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecUnd, False, False)
    i = i + 1
    .Columns(i).Caption = "Kilos"
    .Columns(i).DataField = "kilos"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecKil, False, False)
    i = i + 1
    .Columns(i).Caption = "Cdg.Fac."
    .Columns(i).DataField = "codfac"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Cdg.Alb."
    .Columns(i).DataField = "codalb"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "NºL"
    .Columns(i).DataField = "nlalb"
    .Columns(i).Width = 400 * wB
    .Columns(i).Alignment = dbgRight
  End With
End Sub

Private Sub FormatoUltVenCli(ByVal Actualizar As Boolean)
  Dim i As Integer
  i = -1
  Dim bm As Variant
  If Actualizar Then dcReg(103).Refresh: UltVenCli.Refresh
  With UltVenCli
    i = i + 1
    .Columns(i).Caption = "Fecha"
    .Columns(i).DataField = "fecha"
    .Columns(i).Width = 750 * wB
    .Columns(i).Alignment = dbgCenter
    .Columns(i).NumberFormat = Fch8Format
    i = i + 1
    .Columns(i).Caption = "%Dt1"
    .Columns(i).DataField = "dto1"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "%Dt2"
    .Columns(i).DataField = "dto2"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "%Dt3"
    .Columns(i).DataField = "dto3"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "Código"
    .Columns(i).DataField = "codart"
    .Columns(i).Width = 800 * wB
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Descripción artículo"
    .Columns(i).DataField = "descrip"
    .Columns(i).Width = 2000 * wB + wA
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Cajas"
    .Columns(i).DataField = "cajas"
    .Columns(i).Width = 600 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(0, False, False)
    i = i + 1
    .Columns(i).Caption = "Unidades"
    .Columns(i).DataField = "unidades"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecUnd, False, False)
    i = i + 1
    .Columns(i).Caption = "Kilos"
    .Columns(i).DataField = "kilos"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecKil, False, False)
    i = i + 1
    .Columns(i).Caption = "Precio"
    .Columns(i).DataField = "precio"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "Dt.Un."
    .Columns(i).DataField = "dtound"
    .Columns(i).Width = 700 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "% Dt."
    .Columns(i).DataField = "dtopor"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "Importe"
    .Columns(i).DataField = "importe"
    .Columns(i).Width = 1000 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecImp, False, False)
    i = i + 1
    .Columns(i).Caption = "TP"
    .Columns(i).DataField = "tipprec"
    .Columns(i).Width = 250 * wB
    .Columns(i).Alignment = dbgCenter
    i = i + 1
    .Columns(i).Caption = "Prc.Neto"
    .Columns(i).DataField = "prneto"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "LOTE"
    .Columns(i).DataField = "lote"
    .Columns(i).Width = 1000 * wB
    i = i + 1
    .Columns(i).Caption = "Caduc."
    .Columns(i).DataField = "fchcad"
    .Columns(i).Width = 750 * wB
    .Columns(i).Alignment = dbgCenter
    .Columns(i).NumberFormat = Fch8Format
    i = i + 1
    .Columns(i).Caption = "Cdg.Fac."
    .Columns(i).DataField = "codfac"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgCenter
    i = i + 1
    .Columns(i).Caption = "Cdg.Alb."
    .Columns(i).DataField = "codalb"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgCenter
    i = i + 1
    .Columns(i).Caption = "Nº"
    .Columns(i).DataField = "numord"
    .Columns(i).Width = 300 * wB
    .Columns(i).Alignment = dbgRight
  End With
End Sub

Private Sub FormatoUltVenCliArt(ByVal Actualizar As Boolean)
  Dim i As Integer
  i = -1
  If Actualizar Then dcReg(102).Refresh: UltVenCliArt.Refresh
  With UltVenCliArt
    i = i + 1
    .Columns(i).Caption = "Fecha"
    .Columns(i).DataField = "fecha"
    .Columns(i).Width = 750 * wB
    .Columns(i).Alignment = dbgCenter
    .Columns(i).NumberFormat = Fch8Format
    i = i + 1
    .Columns(i).Caption = "%Dt1"
    .Columns(i).DataField = "dto1"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "%Dt2"
    .Columns(i).DataField = "dto2"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "%Dt3"
    .Columns(i).DataField = "dto3"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "Cajas"
    .Columns(i).DataField = "cajas"
    .Columns(i).Width = 600 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(0, False, False)
    i = i + 1
    .Columns(i).Caption = "Unidades"
    .Columns(i).DataField = "unidades"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecUnd, False, False)
    i = i + 1
    .Columns(i).Caption = "Kilos"
    .Columns(i).DataField = "kilos"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecKil, False, False)
    i = i + 1
    .Columns(i).Caption = "Precio"
    .Columns(i).DataField = "precio"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "Dt.Un."
    .Columns(i).DataField = "dtound"
    .Columns(i).Width = 700 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "% Dt."
    .Columns(i).DataField = "dtopor"
    .Columns(i).Width = 500 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPorDto, False, False)
    i = i + 1
    .Columns(i).Caption = "Importe"
    .Columns(i).DataField = "importe"
    .Columns(i).Width = 1000 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecImp, False, False)
    i = i + 1
    .Columns(i).Caption = "TP"
    .Columns(i).DataField = "tipprec"
    .Columns(i).Width = 250 * wB
    .Columns(i).Alignment = dbgCenter
    i = i + 1
    .Columns(i).Caption = "Prc.Neto"
    .Columns(i).DataField = "prneto"
    .Columns(i).Width = 900 * wB
    .Columns(i).Alignment = dbgRight
    .Columns(i).NumberFormat = FormatoNumero(DecPrc, False, False)
    i = i + 1
    .Columns(i).Caption = "LOTE"
    .Columns(i).DataField = "lote"
    .Columns(i).Width = 1000 * wB
    i = i + 1
    .Columns(i).Caption = "Caducidad"
    .Columns(i).DataField = "fchcad"
    .Columns(i).Width = 750 * wB
    .Columns(i).Alignment = dbgCenter
    .Columns(i).NumberFormat = Fch8Format
    i = i + 1
    .Columns(i).Caption = "Cdg.Fac."
    .Columns(i).DataField = "codfac"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgLeft
    i = i + 1
    .Columns(i).Caption = "Cdg.Alb."
    .Columns(i).DataField = "codalb"
    .Columns(i).Width = 1500 * wB
    .Columns(i).Alignment = dbgLeft
  End With
End Sub

Private Sub Guardar()
  If SoloLectura Then AccesoSoloLectura OpPrg: Exit Sub
  Dim cad As String, Cod As String, c1 As String
  Dim rs As Recordset
  Dim i1 As Integer, i2 As Integer
  Dim nl As Integer, no As Integer, opImp As Integer
  Dim bm As Variant
  
  Dim blqRiesgo As String
  blqRiesgo = BuscarCampo(congst, nt_CliBasic, "codigo", tcTXT, "blqRiesgo", tcTXT, Campo(1))
  
  'Comprobación riesgo
  If blqRiesgo = "S" Then
    If valriesgo(1) + valriesgo(2) + valriesgo(3) + valriesgo(5) - valriesgo(6) > 0 And valriesgo(6) > 0 Then
        MsgBox "AVISO: Este cliente ha excedido el riesgo concedido. No se puede crear el pedido.", vbExclamation
        Exit Sub
    End If
  End If
  
  'Comprobación numero pedido EDI
  Dim needNumPedCli As Boolean
  needNumPedCli = False
  
  If cuentaRegistrosCond(congst, nt_CliBasic, "codigo=" + Campo(1) + " AND (envAlbaran=1 OR envFactura=1) AND tipoFactura=0") > 0 Then
    Dim Cond As String
    
    Cond = "codigo=" + Campo(1) + " AND subcli=" + Campo(2) + " AND poprincipal IS NOT NULL"
    If cuentaRegistrosCond(congst, nt_CliSub, Cond) > 0 Then
        needNumPedCli = True
    End If
  End If
  
  If Campo(14) = "" And needNumPedCli And BuscarCampo(congst, nt_CliBasic, "codigo", tcTXT, "necNumPed", tcTXT, Campo(1)) = "N" Then
    Campo(14) = "TELF."
  End If
  
  If Campo(14) = "" And needNumPedCli Then
    Campo(14).BackColor = &HC0C0FF
    Campo(14).SetFocus
    
    cad = "El cliente necesita tener un numero de pedido EDI. Si es un pedido telefónico ponga TELF."
    MsgBox cad
    Exit Sub
  End If
  
  If Not opCampo(0).value = 1 And (Me.CodigoEnlace = "" And CDate(FchCampo(0)) < Date) Then
    MsgBox "La fecha del pedido es anterior a la actual", vbExclamation, Me.Caption
    Exit Sub
  End If
  
  If Not opCampo(0).value = 1 And (Me.CodigoEnlace = "" And CDate(FchCampo(0)) = Date) And Campo(4) <> 100 Then
    If MsgBox("Se está creando un pedido para el día de hoy. ¿Desea continuar?", vbYesNo) = vbNo Then
        Exit Sub
    End If
  End If
      
  On Error Resume Next
  DoEvents
  If Not LineaVacia(Lineas) Then
    bm = dcReg(100).Recordset.Bookmark
    dcReg(100).Recordset.Save
    dcReg(100).Recordset.Bookmark = bm
  End If
  If Not LineaVacia(LinPres) Then
    bm = dcReg(101).Recordset.Bookmark
    dcReg(101).Recordset.Save
    dcReg(101).Recordset.Bookmark = bm
  End If
  On Error GoTo 0
  If Not IsDate(FchCampo(0)) Then
    cad = "Debe especificar una fecha correcta"
    MsgBox cad, vbExclamation, Me.Caption
    FchCampo(0).SetFocus: Exit Sub
  End If
  If Not ExistRegistro(congst, nt_Almac, "codigo", tcNUM, val(ListCampo(0))) Then
    cad = "Debe especificar un almacén existente."
    MsgBox cad, vbExclamation, Me.Caption
    ListCampo(0).SetFocus: Exit Sub
  End If
  If CodMod_PedCli <> "" Then
    'Comprobar cambio de fecha
    If Year(CDate(FchCampo(0))) <> val(Mid(CodMod_PedCli, 1, 4)) Or _
       Month(CDate(FchCampo(0))) <> val(Mid(CodMod_PedCli, 5, 2)) Or _
       Day(CDate(FchCampo(0))) <> val(Mid(CodMod_PedCli, 7, 2)) Then
      'Solo dejamos cambiar la fecha si no hay unidades servidas
      If ExistRegistro(congst, nt_PedCliLinSer, "codigo", tcTXT, CodMod_PedCli) Then
        cad = "No puede modificar la fecha de este pedido porque ya ha sido servido (todo o parte)"
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      If ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "T") Or _
         ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "E") Then
        cad = "No puede modificar la fecha de este pedido porque se han generado pedidos de obtención ya tratados."
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      If ExistRegistro(congst, nt_TransCab, "codpedcli", tcTXT, CodMod_PedCli) Then
        cad = "No puede modificar la fecha de este pedido porque ya se han realizado transformaciones asociadas."
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      cad = "Ha modificado la fecha del pedido, si confirma el cambio el pedido se renumerará." + vbNewLine
      cad = cad + "Esto se puede hacer porque todavía no se ha servido ni transformado nada de este pedido." + vbNewLine + vbNewLine
      cad = cad + "¿ Está seguro de renumerar el pedido ?"
      If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Exit Sub
    End If
    'Comprobar cambio de almacén
    If val(ListCampo(0)) <> val(Mid(CodMod_PedCli, 9, 1)) Then
      If ExistRegistro(congst, nt_PedCliLinSer, "codigo", tcTXT, CodMod_PedCli) Then
        cad = "No puede modificar el almacén de este pedido porque ya ha sido servido (todo o parte)"
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      If ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "T") Or _
         ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "E") Then
        cad = "No puede modificar el almacén de este pedido porque se han generado pedidos de obtención ya tratados."
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      If ExistRegistro(congst, nt_TransCab, "codpedcli", tcTXT, CodMod_PedCli) Then
        cad = "No puede modificar el almacén de este pedido porque ya se han realizado transformaciones asociadas."
        MsgBox cad, vbExclamation, Me.Caption
        Exit Sub
      End If
      cad = "Ha modificado el almacén del pedido, si confirma el cambio el pedido se renumerará." + vbNewLine
      cad = cad + "Esto se puede hacer porque todavía no se ha servido ni transformado nada de este pedido." + vbNewLine + vbNewLine
      cad = cad + "¿ Está seguro de renumerar el pedido ?"
      If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Exit Sub
    End If
    If val(Campo(0)) <> val(Mid(CodMod_PedCli, 10, 4)) Then
      cad = "No puede modificar el número de este pedido."
      MsgBox cad, vbExclamation, Me.Caption
      Exit Sub
    End If
  End If
  If Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, val(Campo(1))) Then
    cad = "No puede grabar un pedido sin cliente."
    MsgBox cad, vbExclamation, Me.Caption
    Campo(1).SetFocus: Exit Sub
  End If
  If Campo(2).text = "" Then
   'Buscar si hay subcliente
    'If ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, val(Campo(1))) Then
    If ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "activo", tcTXT, val(Campo(1)), "S") Then
      MsgBox "Debe seleccionar una tienda para poder vender a este cliente"
      Exit Sub
    End If
  End If
  
  'Carlos(Anotado): Miramos si hay algun precio negativo y no dejamos guardar 09/02/2015
  cad = "select * from " + basuLin + " where precio < 0"
  Set rs = New Recordset
  rs.CursorLocation = adUseClient
  rs.Open cad, congst, adOpenStatic, adLockReadOnly
  nl = 0
  If Not rs.EOF Then
    Call MsgBox("Hay precios en negativo, corrija los precios y guarde otra vez.", vbInformation Or vbSystemModal, App.Title)
    Exit Sub
  End If
  rs.Close: Set rs = Nothing
  
  
  If Not ComprobarActivo(ttbCli, val(Campo(1)), tDocPedCli, "cliente", CodMod_PedCli) Then
    cad = "El cliente no está activo"
    MsgBox cad, vbExclamation, Me.Caption
    Campo(1).SetFocus: Exit Sub
  End If
  If val(Campo(2)) <= 0 Or Not ExistRegistro2(congst, nt_CliSub, "codigo", tcNUM, "subcli", tcNUM, val(Campo(1)), val(Campo(2))) Then
    Campo(2) = "": ListCampo(2) = ""
  Else
    If Not ComprobarActivo2(ttbSubCli, val(Campo(1)), val(Campo(2)), tDocPedCli, "cliente", "subcli", CodMod_PedCli) Then
      If nomSCm Then cad = "El " + nomSCs + " no está activo" Else cad = "La " + nomSCs + " no está activa"
      MsgBox cad, vbExclamation, Me.Caption
      Campo(2).SetFocus: Exit Sub
    End If
  End If
  If Not ExistRegistro(congst, nt_Emp, "codigo", tcNUM, val(Campo(3))) Then
    cad = "No puede grabar un pedido sin vendedor."
    MsgBox cad, vbExclamation, Me.Caption
    Campo(3).SetFocus: Exit Sub
  End If
  If Not ComprobarActivo(ttbEmp, val(Campo(3)), tDocPedCli, "empleado", CodMod_PedCli) Then
    cad = "El empleado indicado como vendedor no está activo"
    MsgBox cad, vbExclamation, Me.Caption
    Campo(3).SetFocus: Exit Sub
  End If
  If Not ExistRegistro(congst, nt_Rut, "codigo", tcNUM, val(Campo(4))) Then
    cad = "No puede grabar un pedido sin ruta."
    MsgBox cad, vbExclamation, Me.Caption
    Campo(4).SetFocus: Exit Sub
  End If
  If Not ExistRegistro(congst, nt_Emp, "codigo", tcNUM, val(Campo(5))) Then
    cad = "No puede grabar un pedido sin repartidor."
    MsgBox cad, vbExclamation, Me.Caption
    Campo(5).SetFocus: Exit Sub
  End If
  If Not ComprobarActivo(ttbEmp, val(Campo(5)), tDocPedCli, "repartidor", CodMod_PedCli) Then
    cad = "El empleado indicado como repartidor no está activo"
    MsgBox cad, vbExclamation, Me.Caption
    Campo(5).SetFocus: Exit Sub
  End If
  Campo(6) = Trim(Campo(6))
  If Not ExistRegistro(congst, nt_ForEnv, "codigo", tcNUM, val(Campo(7))) Then Campo(7) = "": ListCampo(7) = ""
  If Not ExistRegistro(congst, nt_Trans, "codigo", tcNUM, val(Campo(8))) Then Campo(8) = "": ListCampo(8) = ""
  If Not ExistRegistro(congst, nt_NotAvis, "codigo", tcNUM, val(Campo(9))) Then Campo(9) = "": ListCampo(9) = ""
  Campo(10) = FNI(val(Campo(10)))
  For i1 = 11 To 13: Campo(i1) = FND(val(Campo(i1))): Next
  'Eliminar líneas vacias
  cad = "DELETE FROM " + basuLin + " WHERE "
  cad = cad + "ISNULL(codart,'') = '' AND "
  cad = cad + "ISNULL(descrip,'') = '' AND "
  cad = cad + "ISNULL(cajas,0) = 0 AND "
  cad = cad + "ISNULL(unidades,0) = 0 AND "
  cad = cad + "ISNULL(dtound,0) = 0 AND "
  cad = cad + "ISNULL(dtopor,0) = 0 AND "
  cad = cad + "ISNULL(importe,0) = 0"
  congst.Execute cad
  cad = "DELETE FROM " + basuLinPres + " WHERE numlin1 NOT IN (SELECT numlin FROM " + basuLin + ")"
  congst.Execute cad
  RenumerarOrdenLineas basuLin, True
  'Comprobar que haya líneas
  cad = "SELECT COUNT(*) as num FROM " + basuLin
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  i1 = 0: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then i1 = rs!Num
  rs.Close: Set rs = Nothing
  cad = "SELECT COUNT(*) as num FROM " + basuLin + " WHERE ISNULL(cajas,0) <> 0 OR ISNULL(unidades,0) <> 0 OR ISNULL(kilos,0) <> 0"
  Set rs = New Recordset
  rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
  i2 = 0: If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then i2 = rs!Num
  rs.Close: Set rs = Nothing
  If i1 = 0 Then
    cad = "No puede grabar un pedido sin líneas"
    MsgBox cad, vbExclamation, Me.Caption
    PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
    Exit Sub
  ElseIf i2 = 0 And i1 > 0 Then
    cad = "Este pedido tiene líneas pero no ha se han anotado ni cajas, ni unidades, ni kilos." + vbNewLine
    cad = cad + "¿ Es correcto ?"
    If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then
      PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom
      Exit Sub
    End If
  End If
  RenumerarOrdenLineas basuLin, True
  
  'Asegurarnos que las lineas de pedido que tengan algo servido están cerradas
  c1 = "(SELECT COUNT(*) FROM " + basuLinServ + " WHERE numlin1 = bl.numlin)"
  cad = "UPDATE " + basuLin + " SET cerrado = 'S' FROM " + basuLin + " bl "
  cad = cad + "WHERE ISNULL(" + c1 + ",0) > 0"
  congst.Execute cad
  'Mirar si hay números de línea incorrectos y actualizarlos
  cad = "SELECT numord FROM " + basuLin + " WHERE numlin IS NULL OR numlin <=0"
  Set rs = New Recordset
  rs.CursorLocation = adUseClient
  rs.Open cad, congst, adOpenStatic, adLockReadOnly
  nl = 0
  While Not rs.EOF
    Do
      nl = nl + 1
    Loop While ExistRegistro(congst, basuLin, "numlin", tcNUM, nl) Or _
               ExistRegistro2(congst, nt_PedCliLin, "codigo", tcTXT, "numlin", tcNUM, CodMod_PedCli, nl)
    cad = "UPDATE " + basuLin + " SET numlin = " + Strim(nl) + " WHERE numord = " + Strim(rs!NumOrd)
    congst.Execute cad
    rs.MoveNext
  Wend
  rs.Close: Set rs = Nothing
  'Comprobar los tipos de almacenaje de las lineas
  cad = "UPDATE " + basuLin + " SET tipalm = a.tipalm FROM "
  cad = cad + basuLin + " b, " + nt_Artic + " a WHERE "
  cad = cad + "ISNULL(b.codart,'') <> '' AND b.codart = a.codigo AND a.tipalm IS NOT NULL"
  congst.Execute cad
  cad = "UPDATE " + basuLin + " SET tipalm = NULL WHERE "
  cad = cad + "tipalm IS NOT NULL AND tipalm NOT IN (SELECT codigo FROM " + nt_TipAlm + ")"
  congst.Execute cad
  If prgProfe Then
    'Comprobar que el empleado anotado tenga acceso a esta opción de programa
    If Not AccesoTotalEmpleado(val(Campo(3)), OpPrg) Then
      cad = "El empleado / usuario indicado no tiene acceso a este programa.  " + vbNewLine
      cad = cad + "¿ Está seguro que quiere guardarlo con este empleado ?" + vbNewLine + vbNewLine
      cad = cad + "Empleado: " + Strim(val(Campo(3))) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, val(Campo(3))) + vbNewLine
      cad = cad + "Usuario: " + Strim(val(Campo(3))) + " - " + BuscarCampo(congst, nt_Usuarios, "codigo", tcNUM, "nombre", tcTXT, val(Campo(3)))
      If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Campo(3).SetFocus: Exit Sub
    End If
  End If
  'CARLOS
  If (Trim(BuscarCampo(congst, nt_PedCliCab, "codigo", tcTXT, "cerrado", tcTXT, CStr(CodMod_PedCli))) = "N" Or CodMod_PedCli = "") And opCampo(0) = 1 Then
    Select Case MsgBox("¿Guardar el pedido como cerrado?", vbYesNo Or vbQuestion Or vbSystemModal Or vbDefaultButton1, App.Title)
        Case vbNo
            Exit Sub
    End Select
  End If
  
  FormatoLineas True
  FormatoLinPres True
  FormatoLinServ True
  DoEvents
  congst.Execute "DELETE FROM " + basuLinPres + " WHERE codartorig IS NULL"
  If cuentaRegistros(congst, basuLinPres) > 0 Then
    Dim recF As New recogerFecha
    recF.Caption = "Servir en fecha"
    recF.lblTexto = "Servir en fecha:"
    recF.FchCampo(0) = FechaSTR(CDate(FchCampo(0)))
    recF.Show vbModal
    FchCampo(0) = FechaSTR(recF.Fecha)
    DoEvents
  End If
  Dim po As New PedidosOpciones
  po.Caption = "Guardar pedido de cliente"
  po.Show vbModal
  Select Case po.Opcion
    Case 1, 2, 3, 4: opImp = po.Opcion
    Case Else: PosicionarDG dcReg(100).Recordset, Lineas, 2, True, cLeft, cTop, cRight, cBottom: Exit Sub
  End Select
  
  On Error GoTo TrError
  congst.BeginTrans
    If CodMod_PedCli <> "" And Not ExistRegistro(congst, nt_PedCliCab, "codigo", tcTXT, CodMod_PedCli) Then
      congst.RollbackTrans
      cad = "Mientras editaba este pedido, alguien lo ha eliminado." + vbNewLine
      cad = cad + "¿ Desea continuar con la grabación ?"
      If MsgBox(cad, vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
      congst.BeginTrans 'Volvemos a iniciar la transacción y se guardará como nuevo
    End If
    If CodMod_PedCli <> "" And ExistRegistro(congst, nt_PedCliCab, "codigo", tcTXT, CodMod_PedCli) Then
      Cod = CodPedidoCliente(CDate(FchCampo(0)), val(ListCampo(0)), val(Campo(0)))
      If Cod = CodMod_PedCli Then
        'No anulamos, modificamos datos
        GuardarModificando
        Cod = CodMod_PedCli
      Else
        'Comprobar que no está servido o transformado, en caso contrario no podemos guardarlo con otro código
        If ExistRegistro(congst, nt_PedCliLinSer, "codigo", tcTXT, CodMod_PedCli) Or _
           ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "T") Or _
           ExistRegistro2(congst, nt_PedObten1, "codpedcli", tcTXT, "estado", tcTXT, CodMod_PedCli, "E") Or _
           ExistRegistro(congst, nt_TransCab, "codpedcli", tcTXT, CodMod_PedCli) Then
          'Se ha servido algo o transformado, volvemos a dejar el código inicial
          FchCampo(0) = FechaSTR(CDate(Mid(CodMod_PedCli, 7, 2) + csFch + Mid(CodMod_PedCli, 5, 2) + csFch + Mid(CodMod_PedCli, 1, 4)))
          ListCampo(0) = Strim(val(Mid(CodMod_PedCli, 9, 1))) + " - " + BuscarCampo(congst, nt_Almac, "codigo", tcNUM, "nombre", tcTXT, val(Mid(CodMod_PedCli, 9, 1)))
          Campo(0) = Strim(val(Mid(CodMod_PedCli, 10, 4)))
          GuardarModificando
          Cod = CodMod_PedCli
        Else
          Anular
          If Not GuardarNuevo(Cod) Then
            On Error Resume Next
            congst.RollbackTrans
            On Error GoTo 0
            Exit Sub
          End If
        End If
      End If
    Else
      If Not GuardarNuevo(Cod) Then
        On Error Resume Next
        congst.RollbackTrans
        On Error GoTo 0
        Exit Sub
      End If
    End If
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null "
    cad = cad + "WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  congst.CommitTrans
  On Error GoTo 0
  IniciarCampos True
  Campo(1).SetFocus
  Select Case opImp
    Case 2: ImprimirPedidoCliente Cod, False, False
    Case 3: PedidoClientePDFyMostrar Cod
    Case 4: PedidoClientePDFyEnviar Cod
  End Select
  Exit Sub
TrError:
  congst.RollbackTrans
  cad = "ERROR: No se ha podido completar la grabación." + vbNewLine
  cad = cad + vbNewLine + vbTab + Strim(err.number) + " " + err.Description
  For i1 = 0 To congst.Errors.Count - 1
    cad = cad + vbNewLine + vbTab + Strim(congst.Errors(i1).number) + " " + congst.Errors(i1).Description
  Next
  MsgBox cad, vbCritical, Me.Caption
End Sub

Private Sub GuardarModificando()
  Dim cad As String
  Dim estadoANT As String
  
'  If pedidoObtencionEmpezado(congst, CodMod_PedCli) Then
'    Exit Sub
'  End If
  estadoANT = BuscarCampo(congst, nt_PedCliCab, "codigo", tcTXT, "cerrado", tcTXT, CStr(CodMod_PedCli))
  'Antes de modificar el pedido, anulamos los stocks
  congst.Execute stkArt_PedCli_AnularPendienteEntregar(CodMod_PedCli)
  'Modificar la cabecera
  cad = "UPDATE " + nt_PedCliCab + " SET "
  cad = cad + "cliente = " + Strim(val(Campo(1))) + ", "
  If Campo(2) = "" Then cad = cad + "subcli = null, " Else cad = cad + "subcli = " + Strim(val(Campo(2))) + ", "
  cad = cad + "empleado = " + Strim(val(Campo(3))) + ", "
  If Campo(4) = "" Then cad = cad + "ruta = null, " Else cad = cad + "ruta = " + Strim(val(Campo(4))) + ", "
  cad = cad + "repartidor = " + Strim(val(Campo(5))) + ", "
  cad = cad + "observac = " + cadSQL(Campo(6)) + ", "
  If Campo(7) = "" Then cad = cad + "forenv = null, " Else cad = cad + "forenv = " + Strim(val(Campo(7))) + ", "
  If Campo(8) = "" Then cad = cad + "transporte = null, " Else cad = cad + "transporte = " + Strim(val(Campo(8))) + ", "
  If Campo(9) = "" Then cad = cad + "notavis = null, " Else cad = cad + "notavis = " + Strim(val(Campo(9))) + ", "
  cad = cad + "gastrans = " + FNI(val(Campo(10)), , False, True) + ", "
  cad = cad + "dto1 = " + FND(val(Campo(11)), , False, True) + ", "
  cad = cad + "dto2 = " + FND(val(Campo(12)), , False, True) + ", "
  cad = cad + "dto3 = " + FND(val(Campo(13)), , False, True) + ", "
  cad = cad + "cerrado = ": If opCampo(0) = 1 Then cad = cad + cadSQL("S") + ", " Else cad = cad + cadSQL("N") + ", "
  cad = cad + "numpedcli = " + cadSQL(Campo(14))
  cad = cad + " WHERE codigo = " + cadSQL(CodMod_PedCli)
  congst.Execute cad
  'Anotar el movimiento de modificación
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1,observac) VALUES ("
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedCli) + ", "
  cad = cad + Strim(tmmrModificar) + ", "
  cad = cad + cadSQL(CodMod_PedCli) + ", "
  If Trim(estadoANT) = "N" And opCampo(0) = 1 Then
    cad = cad + "'Se cierra el pedido.'"
  Else
    cad = cad + "NULL"
  End If
  cad = cad + ")"
  congst.Execute cad
  'Nos aseguramos que no han modificado (artículo, cajas, unidades, kilos)
  'las lineas que han sido servidas, con pedidos de obtención (estado 'T' o 'E') o transformadas
  cad = "UPDATE " + basuLin + " SET "
  cad = cad + "codart = pcl.codart, "
  cad = cad + "cajas = pcl.cajas, "
  cad = cad + "unidades = pcl.unidades, "
  cad = cad + "kilos = pcl.kilos "
  cad = cad + "FROM " + basuLin + " b, " + nt_PedCliLin + " pcl WHERE "
  cad = cad + "pcl.codigo = " + cadSQL(CodMod_PedCli) + " AND "
  cad = cad + "b.numlin = pcl.numlin AND ("
  cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_PedCliLinSer + " WHERE codigo = pcl.codigo AND numlin1 = pcl.numlin),0) > 0 OR "
  cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_PedObten1 + " WHERE codpedcli = pcl.codigo AND nlpedcli = pcl.numlin AND estado IN ('T','E')),0) > 0 OR "
  cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_TransCab + " WHERE codpedcli = pcl.codigo AND nlpedcli = pcl.numlin),0) > 0) "
  congst.Execute cad
  'Anotar el movimiento de eliminación de pedidos de obtención, no <T>ranformados y no <E>n curso
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1 ) SELECT "
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedObten) + ", "
  cad = cad + Strim(tmmrEliminar) + ", "
  cad = cad + "codigo FROM " + nt_PedObten1 + " WHERE "
  cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E')"
  congst.Execute cad
  'Anular los pedidos de obtención, no <T>ranformados y no <E>n curso
  cad = "(SELECT codigo FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E') AND fase <> 1)"
  congst.Execute "DELETE FROM " + nt_PedObten2 + " WHERE codigo IN " + cad
  congst.Execute "DELETE FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E') AND fase <> 1"
  'Eliminamos las líneas de presentación que no tengan pedidos de obtención, el resto no se han modificado
  cad = "DELETE FROM " + nt_PedCliLinPres + " WHERE codigo = " + cadSQL(CodMod_PedCli) + " AND "
  cad = cad + "numlin1 NOT IN (SELECT nlpedcli FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + ")"
  congst.Execute cad
  If Not pedObtIni Then
    'Eliminar las líneas que no estén en el BasuLin y que no estén servidas ni transformadas
    cad = "DELETE FROM " + nt_PedCliLin + " WHERE "
    cad = cad + "codigo = " + cadSQL(CodMod_PedCli) + " AND "
    cad = cad + "numlin NOT IN (SELECT numlin FROM " + basuLin + ") AND "
    cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_PedCliLinSer + " WHERE codigo = " + nt_PedCliLin + ".codigo AND numlin1 = " + nt_PedCliLin + ".numlin),0) = 0 AND "
    cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_PedObten1 + " WHERE codpedcli = " + nt_PedCliLin + ".codigo AND nlpedcli = " + nt_PedCliLin + ".numlin AND estado IN ('T','E')),0) = 0 AND "
    cad = cad + "ISNULL((SELECT COUNT(*) FROM " + nt_TransCab + " WHERE codpedcli = " + nt_PedCliLin + ".codigo AND nlpedcli = " + nt_PedCliLin + ".numlin),0) = 0 "
    congst.Execute cad
    'Actualizamos la línea existentes
    cad = "UPDATE " + nt_PedCliLin + " SET "
    cad = cad + "numord = b.numord, "
    cad = cad + "codart = b.codart, "
    cad = cad + "descrip = ISNULL(b.descrip,''), "
    cad = cad + "cajas = ISNULL(b.cajas,0), "
    cad = cad + "unidades = ISNULL(b.unidades,0), "
    cad = cad + "kilos = ISNULL(b.kilos,0), "
    cad = cad + "precio = ISNULL(b.precio,0), "
    cad = cad + "dtound = ISNULL(b.dtound,0), "
    cad = cad + "dtopor = ISNULL(b.dtopor,0), "
    cad = cad + "importe = ISNULL(b.importe,0), "
    cad = cad + "tipiva = ISNULL(b.tipiva,1), "
    cad = cad + "tipprec = ISNULL(b.tipprec,'K'), "
    cad = cad + "kilcaj = ISNULL(b.kilcaj,0), "
    cad = cad + "kilund = ISNULL(b.kilund,0), "
    cad = cad + "impesp = ISNULL(b.impesp,0), "
    cad = cad + "tipalm = b.tipalm, "
    'Si el pedido está cerrado, cerramos todas las líneas
    If opCampo(0) = 1 Then cad = cad + "cerrado = 'S', " Else cad = cad + "cerrado = ISNULL(b.cerrado,'N'), "
    cad = cad + "observac = b.observac, "
    cad = cad + "lote_tr = b.lote_tr, "
    cad = cad + "fchcad_tr = b.fchcad_tr, "
    cad = cad + "codtraz_tr = b.codtraz_tr "
    cad = cad + "FROM " + nt_PedCliLin + " pcl, " + basuLin + " b WHERE "
    cad = cad + "pcl.codigo = " + cadSQL(CodMod_PedCli) + " AND "
    cad = cad + "pcl.numlin = b.numlin"
    congst.Execute cad
  End If
  'Creamos las líneas nuevas
  cad = "INSERT INTO " + nt_PedCliLin + " (codigo, numlin, numord, "
  cad = cad + "codart, descrip, cajas, unidades, kilos, precio, dtound, dtopor, "
  cad = cad + "importe, tipiva, tipprec, kilcaj, kilund, impesp, tipalm, cerrado, observac, "
  cad = cad + "lote_tr, fchcad_tr, codtraz_tr) "
  cad = cad + "SELECT " + cadSQL(CodMod_PedCli) + ", numlin, numord, "
  cad = cad + "codart, ISNULL(descrip,''), ISNULL(cajas,0), ISNULL(unidades,0), ISNULL(kilos,0), ISNULL(precio,0), "
  cad = cad + "ISNULL(dtound,0), ISNULL(dtopor,0), ISNULL(importe,0), ISNULL(tipiva,1), ISNULL(tipprec,'K'), "
  cad = cad + "ISNULL(kilcaj,0), ISNULL(kilund,0), ISNULL(impesp,0), tipalm, "
  'Si el pedido está cerrado, cerramos todas las líneas
  If opCampo(0) = 1 Then cad = cad + "'S', " Else cad = cad + "ISNULL(cerrado,'N'), "
  cad = cad + "observac, lote_tr, fchcad_tr, codtraz_tr FROM " + basuLin + " WHERE numlin NOT IN "
  cad = cad + "(SELECT numlin FROM " + nt_PedCliLin + " WHERE codigo = " + cadSQL(CodMod_PedCli) + ")"
  congst.Execute cad
  'Después de guardar el pedido, guardamos los stocks
  congst.Execute stkArt_PedCli_GuardarPendienteEntregar(CodMod_PedCli)
  'Creamos las líneas de presentación que no tenían pedidos de obtención
  cad = "INSERT INTO " + nt_PedCliLinPres + " (codigo, numlin1, numlin2, codartorig, presprod, sala, observac) "
  cad = cad + "SELECT " + cadSQL(CodMod_PedCli) + ", numlin1, numlin2, codartorig, presprod, sala, observac FROM " + basuLinPres
  cad = cad + " WHERE presprod IS NOT NULL AND sala IS NOT NULL AND "
  cad = cad + "numlin1 NOT IN (SELECT numlin1 FROM " + nt_PedCliLinPres + " WHERE codigo = " + cadSQL(CodMod_PedCli) + ")"
  congst.Execute cad
  'Regeneramos los pedidos de obtención
  CrearPedidosObtencion CodMod_PedCli
  
  'Si el pedido está cerrado, anulamos los pedidos de obtención.
  If opCampo(0) = 1 Then
    cad = "(SELECT codigo FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E') AND fase <> 1)"
    congst.Execute "DELETE FROM " + nt_PedObten2 + " WHERE codigo IN " + cad
    congst.Execute "DELETE FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado NOT IN ('T','E') AND fase <> 1"
  End If
End Sub

Private Function GuardarNuevo(ByRef Cod As String) As Boolean
  GuardarNuevo = False
  Dim cad As String
  Dim rs As Recordset
  Dim i As Integer
  Dim Num As Long
  
  Num = val(Campo(0))
'  If Num < 1 Or Num > 9999 Then
    Num = 1
    cad = "SELECT MAX(numero) as num FROM " + nt_PedCliCab + " WHERE "
    cad = cad + "fecha = " + FchSQL(CDate(FchCampo(0))) + " AND "
    cad = cad + "almacen = " + Strim(val(ListCampo(0)))
    Set rs = New Recordset
    rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
    If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!Num) Then Num = rs!Num + 1
    rs.Close: Set rs = Nothing
'  End If
  Do
    Cod = CodPedidoCliente(CDate(FchCampo(0)), val(ListCampo(0)), Num)
    If Not ExistRegistro(congst, nt_PedCliCab, "codigo", tcTXT, Cod) And Not ExisteMov(congst, "codigo", nt_MovReal, Cod, OpPrg, tdmrPedCli) Then Exit Do
    Num = Num + 1: If Num > 9999 Then Cod = "": Exit Do
  Loop
  If Cod = "" Then
    congst.RollbackTrans
    cad = "No se puede guardar el pedido, se han agotado los números para este día y almacén"
    MsgBox cad, vbCritical, Me.Caption
    Exit Function
  End If
  
  Campo(0) = Strim(Num)
  Cod = CodPedidoCliente(CDate(FchCampo(0)), val(ListCampo(0)), val(Campo(0)))
  cad = "INSERT INTO " + nt_PedCliCab + " (codigo, fecha, almacen, numero, cliente, subcli, "
  cad = cad + "empleado, ruta, repartidor, dto1, dto2, dto3, forenv, transporte, notavis, "
  cad = cad + "gastrans, observac, cerrado, fechahora, coduser, codpt, numpedcli) VALUES ("
  cad = cad + cadSQL(Cod) + ", "
  cad = cad + FchSQL(CDate(FchCampo(0))) + ", "
  cad = cad + Strim(val(ListCampo(0))) + ", "
  cad = cad + Strim(val(Campo(0))) + ", "
  cad = cad + Strim(val(Campo(1))) + ", "
  If Campo(2) = "" Then cad = cad + "null, " Else cad = cad + Strim(val(Campo(2))) + ", "
  cad = cad + Strim(val(Campo(3))) + ", "
  If Campo(4) = "" Then cad = cad + "null, " Else cad = cad + Strim(val(Campo(4))) + ", "
  cad = cad + Strim(val(Campo(5))) + ", "
  For i = 11 To 13
    cad = cad + FND(val(Campo(i)), , False, True) + ", "
  Next
  For i = 7 To 9
    If Campo(i) = "" Then cad = cad + "null, " Else cad = cad + Strim(val(Campo(i))) + ", "
  Next
  cad = cad + FNI(val(Campo(10)), , , True) + ", "
  cad = cad + cadSQL(Campo(6)) + ", "
  If opCampo(0) = 1 Then cad = cad + cadSQL("S") + ", " Else cad = cad + cadSQL("N") + ", "
  cad = cad + FchHrSQL(Date, Time) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + cadSQL(Campo(14)) + ")"
  congst.Execute cad
  'Anotar el movimiento de creación
  cad = "INSERT INTO " + nt_MovReal + " (fecha, hora, codpt, coduser, opprg, tipdat, tipmov, codalf1,observac) VALUES ("
  cad = cad + FchSQL(Date) + ", "
  cad = cad + HrSQL(Time) + ", "
  cad = cad + Strim(CodPT) + ", "
  cad = cad + Strim(CodUser) + ", "
  cad = cad + Strim(OpPrg) + ", "
  cad = cad + Strim(tdmrPedCli) + ", "
  cad = cad + Strim(tmmrCrear) + ", "
  cad = cad + cadSQL(Cod) + ", "
  If opCampo(0) = 1 Then
    cad = cad + "'Se cierra el pedido.'"
  Else
    cad = cad + "NULL"
  End If
  cad = cad + ")"
  congst.Execute cad
  'Insert las líneas
  cad = "INSERT INTO " + nt_PedCliLin + " (codigo, numlin, numord, "
  cad = cad + "codart, descrip, cajas, unidades, kilos, precio, dtound, dtopor, "
  cad = cad + "importe, tipiva, tipprec, kilcaj, kilund, impesp, tipalm, cerrado, observac, "
  cad = cad + "lote_tr, fchcad_tr, codtraz_tr) "
  cad = cad + "SELECT " + cadSQL(Cod) + ", numlin, numord, "
  cad = cad + "codart, ISNULL(descrip,''), ISNULL(cajas,0), ISNULL(unidades,0), ISNULL(kilos,0), ISNULL(precio,0), "
  cad = cad + "ISNULL(dtound,0), ISNULL(dtopor,0), ISNULL(importe,0), ISNULL(tipiva,1), ISNULL(tipprec,'K'), "
  cad = cad + "ISNULL(kilcaj,0), ISNULL(kilund,0), ISNULL(impesp,0), tipalm, "
  'Si el pedido está cerrado, cerramos todas las líneas
  If opCampo(0) = 1 Then cad = cad + "'S', " Else cad = cad + "ISNULL(cerrado,'N'), "
  cad = cad + "observac, lote_tr, fchcad_tr, codtraz_tr FROM " + basuLin + " WHERE numlin IS NOT NULL"
  congst.Execute cad
  'Actualizar stocks pendientes de entregar
  congst.Execute stkArt_PedCli_GuardarPendienteEntregar(Cod)
  'Insertar las lineas de presentació
  cad = "INSERT INTO " + nt_PedCliLinPres + " (codigo, numlin1, numlin2, codartorig, presprod, sala, observac) "
  cad = cad + "SELECT " + cadSQL(Cod) + ", numlin1, numlin2, codartorig, presprod, sala, observac FROM " + basuLinPres
  cad = cad + " WHERE presprod IS NOT NULL AND sala IS NOT NULL"
  congst.Execute cad
  'Generamos los pedidos de obtención
  CrearPedidosObtencion Cod
  
  'Si el pedido está cerrado, anulamos los pedidos de obtención.
  If opCampo(0) = 1 Then
    cad = "(SELECT codigo FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(Cod) + " AND estado NOT IN ('T','E') AND fase <> 1)"
    congst.Execute "DELETE FROM " + nt_PedObten2 + " WHERE codigo IN " + cad
    congst.Execute "DELETE FROM " + nt_PedObten1 + " WHERE codpedcli = " + cadSQL(Cod) + " AND estado NOT IN ('T','E') AND fase <> 1"
  End If
  
  GuardarNuevo = True
End Function

Private Sub IniciarCampos(ByVal Refrescar As Boolean)
  Dim elem As Variant
  Dim cad As String
  Dim i As Integer
  
  Campo(14).BackColor = &H80000005
  
  If CodMod_PedCli <> "" Then 'Desbloqueamos los pedidos de obtención
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  pedObtIni = False
  CodMod_PedCli = ""
  CliConsum = 0: SubCliConsum = 0
  ControlRetorno = -1
  For Each elem In Campo
    Select Case elem.Index
      Case 0, 2, 3, 5: Campo(elem.Index).MaxLength = 4
      Case 1, 11 To 13: Campo(elem.Index).MaxLength = 5
      Case 4, 7, 8, 9: Campo(elem.Index).MaxLength = 3
      Case 6: Campo(elem.Index).MaxLength = 1000
      Case 10: Campo(elem.Index).MaxLength = 15
    End Select
    Campo(elem.Index) = ""
  Next
  For Each elem In FchCampo
    FchCampo(elem.Index).Mask = FchMask
    FchCampo(elem.Index) = FechaSTR(Date)
  Next
  PonFecha
  For Each elem In ListCampo: ListCampo(elem.Index) = "": Next
  For Each elem In opCampo: opCampo(elem.Index) = 0: Next
  For Each elem In Infor: Infor(elem.Index) = "": Next
  Infor(1).Height = 330
  TabLis(0) = nt_Almac
  TabLis(2) = nt_CliSub
  TabLis(3) = nt_Emp
  TabLis(4) = nt_Rut
  TabLis(5) = nt_Emp
  TabLis(7) = nt_ForEnv
  TabLis(8) = nt_Trans
  TabLis(9) = nt_NotAvis
  'Borrar los datos de las tablas basura
  congst.Execute "DELETE FROM " + basuConsum
  congst.Execute "DELETE FROM " + basuVenCli
  congst.Execute "DELETE FROM " + basuLinPres
  congst.Execute "DELETE FROM " + basuLinServ
  congst.Execute "DELETE FROM " + basuLin
  If Refrescar Then
    For i = 100 To 105: dcReg(i).Refresh: Next
    Lineas.Refresh
    LinPres.Refresh
    UltVenCliArt.Refresh
    UltVenCli.Refresh
    LinServ.Refresh
    Consum.Refresh
  End If
  'Almacén por defecto --> el asignado al puesto de trabajo
  i = BuscarCampo(congst, nt_OrdEsp, "codigo", tcNUM, "almacen", tcNUM, CodPT)
  If i < 0 Or i > 9 Then i = 0
  If Not ExistRegistro(congst, nt_Almac, "codigo", tcNUM, i) Then i = 0
  ListCampo(0) = Strim(i) + " - " + BuscarCampo(congst, nt_Almac, "codigo", tcNUM, "nombre", tcTXT, i)
  'Cargar accesos a datos
  For Each elem In dcReg
    dcReg(elem.Index).ConnectionString = congst.ConnectionString
    Select Case elem.Index
      Case 2
        cad = "SELECT dbo.FormatoNumero(subcli,0,0,1)+' - '+nombre as nom FROM " + nt_CliSub
        cad = cad + " WHERE codigo = " + Strim(val(Campo(1))) + " ORDER BY codigo"
        dcReg(elem.Index).RecordSource = cad
        Set ListCampo(elem.Index).RowSource = dcReg(elem.Index)
        ListCampo(elem.Index).ListField = "nom"
        dcReg(elem.Index).Refresh: ListCampo(elem.Index).Refresh
      Case 0, 4, 5, 7, 8, 9
        cad = "SELECT dbo.FormatoNumero(codigo,0,0,1)+' - '+nombre as nom FROM "
        cad = cad + TabLis(elem.Index) + " ORDER BY codigo"
        dcReg(elem.Index).RecordSource = cad
        Set ListCampo(elem.Index).RowSource = dcReg(elem.Index)
        ListCampo(elem.Index).ListField = "nom"
        dcReg(elem.Index).Refresh: ListCampo(elem.Index).Refresh
      Case 3
        dcReg(elem.Index).RecordSource = Select_ListEmpleados(OpPrg)
        Set ListCampo(elem.Index).RowSource = dcReg(elem.Index)
        ListCampo(elem.Index).ListField = "nom"
        dcReg(elem.Index).Refresh: ListCampo(elem.Index).Refresh
      Case 100
        dcReg(elem.Index).CommandType = adCmdTable
        dcReg(elem.Index).RecordSource = basuLin + " ORDER BY numord"
        Set Lineas.DataSource = dcReg(elem.Index)
        Lineas.TabAction = dbgGridNavigation
        Lineas.WrapCellPointer = True
        Lineas.AllowAddNew = True
        Lineas.AllowDelete = False
        Lineas.AllowUpdate = True
        FormatoLineas True
      Case 101
        dcReg(elem.Index).CommandType = adCmdTable
        dcReg(elem.Index).RecordSource = basuLinPres + " WHERE numlin1 = -1 ORDER BY numlin2"
        Set LinPres.DataSource = dcReg(elem.Index)
        LinPres.TabAction = dbgGridNavigation
        LinPres.WrapCellPointer = True
        LinPres.AllowAddNew = False
        LinPres.AllowDelete = False
        LinPres.AllowUpdate = True
        FormatoLinPres True
      Case 102
        cad = "SELECT fecha, dto1, dto2, dto3, cajas, unidades, kilos, "
        cad = cad + "precio, dtound, dtopor, importe, tipprec, prneto, lote, fchcad, codfac, codalb, numlin "
        cad = cad + "FROM " + basuVenCli + " WHERE codart = '' ORDER BY fecha DESC, ISNULL(codfac, ''), codalb, numord"
        dcReg(elem.Index).RecordSource = cad
        Set UltVenCliArt.DataSource = dcReg(elem.Index)
        UltVenCliArt.AllowAddNew = False
        UltVenCliArt.AllowDelete = False
        UltVenCliArt.AllowUpdate = False
        FormatoUltVenCliArt True
      Case 103
        cad = "SELECT fecha, dto1, dto2, dto3, codart, descrip, cajas, unidades, kilos, "
        cad = cad + "precio, dtound, dtopor, importe, tipprec, prneto, lote, fchcad, codfac, codalb, numlin "
        cad = cad + "FROM " + basuVenCli + " ORDER BY fecha DESC, ISNULL(codfac, ''), codalb, numord"
        dcReg(elem.Index).RecordSource = cad
        Set UltVenCli.DataSource = dcReg(elem.Index)
        UltVenCli.AllowAddNew = False
        UltVenCli.AllowDelete = False
        UltVenCli.AllowUpdate = False
        FormatoUltVenCli True
      Case 104
        cad = "SELECT numlin2, fecha, cajas, unidades, kilos, codfac, codalb, nlalb "
        cad = cad + "FROM " + basuLinServ + " WHERE numlin1 = -1 ORDER BY numlin2"
        dcReg(elem.Index).RecordSource = cad
        Set LinServ.DataSource = dcReg(elem.Index)
        LinServ.AllowAddNew = False
        LinServ.AllowDelete = False
        LinServ.AllowUpdate = False
        FormatoLinServ True
      Case 105
        cad = "SELECT codart, descrip, cajas, unidades, kilos, tipprec, prmedio, importe "
        cad = cad + "FROM " + basuConsum + " ORDER BY CASE WHEN tipprec = 'U' THEN unidades ELSE kilos END DESC"
        dcReg(elem.Index).RecordSource = cad
        Set Consum.DataSource = dcReg(elem.Index)
        Consum.AllowAddNew = False
        Consum.AllowDelete = False
        Consum.AllowUpdate = False
        FormatoConsum True
    End Select
  Next
  'Vendedor = coduser
  If ExistRegistro(congst, nt_Emp, "codigo", tcNUM, CodUser) Then
    Campo(3) = Strim(CodUser)
    ListCampo(3) = Campo(3) + " - " + BuscarCampo(congst, nt_Emp, "codigo", tcNUM, "nombre", tcTXT, CodUser)
  End If
End Sub

Private Sub Nuevo()
  Dim cad As String
  If CodMod_PedCli <> "" Or ContarLineas > 0 Then
    cad = "¿ Está seguro de cancelar los cambios realizados y crear un pedido nuevo ?"
    If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Exit Sub
  End If
  If CodMod_PedCli <> "" Then 'Desbloqueamos los pedidos de obtención
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  IniciarCampos True
  Campo(1).SetFocus
End Sub

Private Sub PasarDeLineasAPresentacion()
  Dim bm As Variant
  Dim c1 As String
  
  On Error GoTo FinalInsert
  c1 = Lineas.Columns(2).text
  If ExistRegistro(congst, nt_Artic, "codigo", tcTXT, c1) Then
    bm = dcReg(100).Recordset.Bookmark
    dcReg(100).Recordset.Save
    dcReg(100).Recordset.Bookmark = bm
    Lineas.SelBookmarks.Add bm
    CargarLinPres c1
    PosicionarDG dcReg(101).Recordset, LinPres, 2, True, cLeft, cTop, cRight, cBottom
   End If
FinalInsert:
  On Error GoTo 0
End Sub

Private Sub PedidoClientePDFyEnviar(ByVal Cod As String)
  Dim cad As String
  If Not ImprimirPedidoCliente(Cod, False, True) Then
    MsgBox "El pedido no se ha generado correctamente en pdf", vbExclamation, Me.Caption
    Exit Sub
  End If
  cad = Ruta_PEDCLI + Left(Cod, 4) + "\" + Cod + ".pdf"
  If dir(cad) <> "" Then
    On Error GoTo TrError
    'Preparar el correo electronico
    Dim myOlApp As New Outlook.Application, myItem As MailItem
    Set myItem = myOlApp.CreateItem(olMailItem)
    myItem.To = BuscarCampo(congst, nt_CliBasic, "codigo", tcNUM, "email", tcTXT, _
                            BuscarCampo(congst, nt_PedCliCab, "codigo", tcTXT, "cliente", tcNUM, Cod))
    cad = Trim(NomEmp(0)): If cad <> "" Then cad = cad + ". "
    myItem.Subject = cad + "Pedido cliente: " + FormatoCodPedCli(Cod)
    myItem.BodyFormat = olFormatHTML
    myItem.Attachments.Add Ruta_PEDCLI + Left(Cod, 4) + "\" + Cod + ".pdf"
    myItem.Display
    On Error GoTo 0
  End If
  Exit Sub
TrError:
  cad = "ERROR: No se ha completado el envio del pedido por email: " + vbNewLine + vbNewLine
  cad = cad + Strim(err.number) + " " + err.Description
  MsgBox cad, vbCritical, Me.Caption
End Sub

Private Sub PedidoClientePDFyMostrar(ByVal Cod As String)
  Dim cad As String
  If Not ImprimirPedidoCliente(Cod, False, True) Then GoTo Final
  cad = Ruta_PEDCLI + Left(Cod, 4) + "\" + Cod + ".pdf"
  If dir(cad) <> "" Then
    Dim mpdf As New MostrarPDF7
    mpdf.ArchivoPDF = cad
    cad = Trim(NomEmp(0)): If cad <> "" Then cad = cad + ". "
    mpdf.Caption = cad + "Pedido cliente: " + FormatoCodPedCli(Cod)
    mpdf.Show
  End If
  Exit Sub
Final:
  MsgBox "El pedido no se ha generado correctamente en pdf", vbExclamation, Me.Caption
End Sub

Private Sub PonFecha()
  Dim f As Date
  If Hour(Time) >= horaSiguienteDia Then
    f = DateAdd("d", 1, Date)
    If Weekday(f) = vbSunday Then f = DateAdd("d", 1, f)
    'Carlos(Anotado): Conteplar festivos:
    While ExistRegistro(congst, nt_DiasFiesta, "fecha", tcFCH, f) Or Weekday(f) = vbSunday
        f = DateAdd("d", 1, f)
    Wend
    '--------------------------
    FchCampo(0) = FechaSTR(f)
  Else
    FchCampo(0) = FechaSTR(Date)
  End If
End Sub

Private Sub ponTXT(ByRef cad As String, ByVal c As String)
  If Trim(c) <> "" Then
    If cad <> "" Then cad = cad + " / "
    cad = cad + Trim(c)
  End If
End Sub

Private Sub RellenarCampos_Linea()
  Dim cad As String
  Dim rs As Recordset
  Dim n As Integer
  'Calcular próximo número de línea
  If Lineas.Columns(0).text = "" Then
    n = 1
    cad = "SELECT MAX(numlin) as numlin FROM " + basuLin
    Set rs = New Recordset
    rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
    If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!numlin) Then n = rs!numlin + 1
    rs.Close: Set rs = Nothing
    'Si el pedido de cliente ya existe, comprobamos que no haya números posteriores
    If CodMod_PedCli <> "" Then
      cad = "SELECT MAX(numlin) as numlin FROM " + nt_PedCliLin + " WHERE codigo = " + cadSQL(CodMod_PedCli)
      Set rs = New Recordset
      rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
      If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!numlin) Then If rs!numlin >= n Then n = rs!numlin + 1
      rs.Close: Set rs = Nothing
    End If
    Lineas.Columns(0).value = n
    Linea_Cargada = n
    CargarLinPres
    CargarLinServ
    CargarUltVenCliArt
  End If
  'Calcular próximo número de orden
  If Lineas.Columns(1).text = "" Then
    n = 1
    cad = "SELECT MAX(numord) as numord FROM " + basuLin
    Set rs = New Recordset
    rs.Open cad, congst, adOpenForwardOnly, adLockReadOnly
    If Not rs.BOF And Not rs.EOF Then If Not IsNull(rs!NumOrd) Then n = rs!NumOrd + 1
    rs.Close: Set rs = Nothing
    Lineas.Columns(1).value = n
  End If
  Lineas.SetFocus
End Sub

Private Sub Salir()
  Dim cad As String
  If CodMod_PedCli <> "" Or ContarLineas > 0 Then
    cad = "¿ Está seguro de cancelar los cambios realizados y salir ?"
    If MsgBox(cad, vbQuestion + vbYesNo + vbDefaultButton2, Me.Caption) = vbNo Then Exit Sub
  End If
  If CodMod_PedCli <> "" Then 'Desbloqueamos los pedidos de obtención
    cad = "UPDATE " + nt_PedObten1 + " SET estado = '', modcodpt = null, modcoduser = null WHERE "
    cad = cad + "codpedcli = " + cadSQL(CodMod_PedCli) + " AND estado = 'M'"
    congst.Execute cad
  End If
  Unload Me
End Sub

Private Sub Seleccionar(Index As Integer)
  Select Case Index
    Case 1, 2, 3, 5, 4, 7, 8, 9
    Case Else: Exit Sub
  End Select

  Dim cad As String, c1 As String
  Dim Cli As Long
  
  btSelec.OrigenDatos = origenDatosSQL
  Set btSelec.conexion = congst
  Select Case Index
    Case 1 'Clientes
      btSelec.Titulo = "Seleccione un cliente"
      btSelec.formato = "|>Código|<Nombre del cliente" + Space(50) + "|<Población" + Space(20)
      cad = "SELECT codigo, nombre, pobfis FROM " + nt_CliBasic
      If Not IncBusNOAct Then cad = cad + " WHERE activo = 'S'"
      cad = cad + " ORDER BY codigo"
      btSelec.SQLSelect = cad
    Case 2 'SubCliente
      Cli = val(Campo(1))
      If Cli <= 0 Or Not ExistRegistro(congst, nt_CliBasic, "codigo", tcNUM, Cli) Then
        cad = "Solo se puede buscar " + nomSCp + " si antes ha seleccionado un cliente existente."
        MsgBox cad, vbExclamation, Me.Caption
        Campo(Index - 1).SetFocus: Exit Sub
      End If
      If Not ExistRegistro(congst, nt_CliSub, "codigo", tcNUM, Cli) Then
        cad = "Este cliente no tiene " + nomSCp
        MsgBox cad, vbExclamation, Me.Caption
        Campo(Index + 1).SetFocus: Exit Sub
      End If
      If nomSCm Then c1 = "un " + nomSCs Else c1 = "una " + nomSCs
      btSelec.Titulo = "Seleccione " + c1
      If nomSCm Then c1 = "de " + nomSCs Else c1 = "de la " + nomSCp
      btSelec.formato = "|>Código|<Nombre " + c1 + Space(50) + "|<Población" + Space(20)
      cad = "SELECT subcli, nombre, poblacion FROM " + nt_CliSub + " WHERE codigo = " + Strim(Cli)
      If Not IncBusNOAct Then cad = cad + " AND activo = 'S'"
      cad = cad + " ORDER BY subcli"
      btSelec.SQLSelect = cad
    Case 3 'Vendedor
      btSelec.Titulo = "Seleccione un empleado"
      btSelec.formato = "|>Código|<Nombre del empleado" + Space(50)
      btSelec.SQLSelect = Select_SeleccionarEmpleados(OpPrg)
    Case 5 'Repartidor
      btSelec.Titulo = "Seleccione un empleado"
      btSelec.formato = "|>Código|<Nombre del empleado" + Space(50)
      cad = "SELECT codigo, nombre FROM " + nt_Emp + " ORDER BY codigo"
      btSelec.SQLSelect = cad
    Case 4 'Ruta
      btSelec.Titulo = "Seleccione una ruta"
      btSelec.formato = "|>Código|<Nombre de la ruta" + Space(50)
      cad = "SELECT codigo, nombre FROM " + nt_Rut + " ORDER BY codigo"
      btSelec.SQLSelect = cad
    Case 7 'Forma de envío
      btSelec.Titulo = "Seleccione una forma de envío"
      btSelec.formato = "|>Código|<Nombre de la forma de envío" + Space(50)
      cad = "SELECT codigo, nombre FROM " + nt_ForEnv + " ORDER BY codigo"
      btSelec.SQLSelect = cad
    Case 8 'Transportes
      btSelec.Titulo = "Seleccione un transporte"
      btSelec.formato = "|>Código|<Nombre del transporte" + Space(50)
      cad = "SELECT codigo, nombre FROM " + nt_Trans + " ORDER BY codigo"
      btSelec.SQLSelect = cad
    Case 9 'Nota de aviso
      btSelec.Titulo = "Seleccione una nota de aviso"
      btSelec.formato = "|>Código|<Nombre de la nota de aviso" + Space(50)
      cad = "SELECT codigo, nombre FROM " + nt_NotAvis + " ORDER BY codigo"
      btSelec.SQLSelect = cad
  End Select
  If btSelec.Buscar Then
    If btSelec.Campo(1) <> "" Then
      Campo(Index) = Strim(val(btSelec.Campo(1)))
      Campo(Index).SetFocus
      SendKeys "{ENTER}"
    End If
  End If
  DoEvents:
  SendKeys "", True
  DoEvents
End Sub

Private Sub VerControlActividadDocumento()
  Dim cad As String
  If CodMod_PedCli = "" Then
    cad = "No puede ver el control de actividad de un documento no creado"
    MsgBox cad, vbExclamation, Me.Caption
    Exit Sub
  End If
  Dim vcad As New VerControlActividadDocumento
  vcad.tdmr = tdmrPedCli
  vcad.codAlf1 = CodMod_PedCli
  vcad.Show vbModal
End Sub

Private Sub VerFichas()
  Select Case Me.ActiveControl.Name
    Case Campo(0).Name, ListCampo(0).Name, Infor(1).Name
      ControlRetorno = Me.ActiveControl.Index
      Select Case Me.ActiveControl.Index
        Case 0: ControlRetorno = 200: VerFicha_Almacen val(ListCampo(Me.ActiveControl.Index))
        Case 1: VerFicha_Cliente val(Campo(Me.ActiveControl.Index))
        Case 2: VerFicha_Cliente val(Campo(Me.ActiveControl.Index - 1)), val(Campo(Me.ActiveControl.Index))
        Case 3, 5: VerFicha_Empleado val(Campo(Me.ActiveControl.Index))
        Case 4: VerFicha_Ruta val(Campo(Me.ActiveControl.Index))
        Case 7: VerFicha_ForEnv val(Campo(Me.ActiveControl.Index))
        Case 8: VerFicha_Transporte val(Campo(Me.ActiveControl.Index))
        Case 9: VerFicha_NotAvis val(Campo(Me.ActiveControl.Index))
        Case Else: ControlRetorno = -1
      End Select
    Case Lineas.Name
      If dcReg(100).Recordset.BOF Or dcReg(100).Recordset.EOF Then Exit Sub
      ControlRetorno = 100
      VerFicha_Articulo Lineas.Columns(2).text
    Case LinPres.Name
      If dcReg(101).Recordset.BOF Or dcReg(101).Recordset.EOF Then Exit Sub
      ControlRetorno = 101
      Select Case LinPres.col
        Case 2, 3: VerFicha_Articulo LinPres.Columns(2).text
        Case 4, 5: VerFicha_PresProd LinPres.Columns(4).text
        Case 6, 7: VerFicha_SalTrab LinPres.Columns(6).text
        Case Else: ControlRetorno = -1
      End Select
    Case UltVenCliArt.Name
      If dcReg(102).Recordset.BOF Or dcReg(102).Recordset.EOF Then Exit Sub
      ControlRetorno = 102
      Select Case UltVenCliArt.col
        Case 15, 16 'Código factura, Código albarán
          If UltVenCliArt.Columns(15).text <> "" Then
            MostrarFactura UltVenCliArt.Columns(15).text
          ElseIf UltVenCliArt.Columns(16).text <> "" Then
            MostrarAlbaran UltVenCliArt.Columns(16).text
          End If
      End Select
    Case UltVenCli.Name
      If dcReg(103).Recordset.BOF Or dcReg(103).Recordset.EOF Then Exit Sub
      ControlRetorno = 103
      Select Case UltVenCli.col
        Case 4: VerFicha_Articulo UltVenCli.Columns(4).text
        Case 17, 18 'Código factura, Código albarán
          If UltVenCli.Columns(17).text <> "" Then
            MostrarFactura UltVenCli.Columns(17).text
          ElseIf UltVenCli.Columns(18).text <> "" Then
            MostrarAlbaran UltVenCli.Columns(18).text
          End If
      End Select
    Case Consum.Name
      If dcReg(105).Recordset.BOF Or dcReg(105).Recordset.EOF Then Exit Sub
      ControlRetorno = 105
      Select Case Consum.col
        Case 0: VerFicha_Articulo Consum.Columns(0).text
      End Select
  End Select
End Sub

Private Sub PonStock()
  Dim s(11) As String
  Dim i As Integer
  For i = 0 To 11: Stock(i) = "": Stock(i).BackColor = vbWhite: Next
  If Articulo_Cargado <> "" Then
    If ExistRegistro(congst, nt_Artic, "codigo", tcTXT, Articulo_Cargado) Then
      'CargarStocks Articulo_Cargado, recStkArt, s()
      CargarStocksAlmacen Articulo_Cargado, recStkArt, s(), val(ListCampo(0))
      For i = 0 To 11: Stock(i) = s(i): Next
      If BuscarCampo(congst, nt_Artic, "codigo", tcTXT, "tipprec", tcTXT, Articulo_Cargado) = "U" Then
        For i = 1 To 10 Step 3
          Stock(i).BackColor = colAzulClaro
          Stock(i + 1).BackColor = vbWhite
        Next
      Else
        For i = 1 To 10 Step 3
          Stock(i).BackColor = vbWhite
          Stock(i + 1).BackColor = colAzulClaro
        Next
      End If
    End If
  End If
End Sub

Private Function pedidoObtencionEmpezado(ByRef congst As Connection, _
                                         ByVal codPedCli As String) As Boolean
    pedidoObtencionEmpezado = ExistRegistro2(congst, nt_PedObten1, "codpedcli", _
                                             tcTXT, "fase", tcNUM, codPedCli, 1)
End Function

