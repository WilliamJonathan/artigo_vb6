VERSION 5.00
Begin VB.Form frmFlutterHost
   Caption         =   "NomeApp - Módulo Flutter"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrWatchdog
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   11400
      Top             =   120
   End
   Begin VB.Frame fraControles
      Caption         =   "Controles VB6"
      Height          =   1575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11775
      Begin VB.CommandButton btnEncerrar
         Caption         =   "Encerrar Flutter"
         Enabled         =   0   'False
         Height          =   375
         Left            =   8640
         TabIndex        =   9
         Top             =   1080
         Width           =   1575
      End
      Begin VB.TextBox txtMensagem
         Height          =   285
         Left            =   1320
         TabIndex        =   7
         Top             =   720
         Width           =   5415
      End
      Begin VB.CommandButton btnEnviarMensagem
         Caption         =   "Enviar Mensagem"
         Enabled         =   0   'False
         Height          =   375
         Left            =   6840
         TabIndex        =   6
         Top             =   680
         Width           =   1695
      End
      Begin VB.CommandButton btnEnviarComando
         Caption         =   "Enviar Comando JSON"
         Enabled         =   0   'False
         Height          =   375
         Left            =   6840
         TabIndex        =   5
         Top             =   1080
         Width           =   1695
      End
      Begin VB.CommandButton btnIniciar
         Caption         =   "Iniciar Flutter"
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   1575
      End
      Begin VB.TextBox txtEmpresa
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Text            =   "01"
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtUsuario
         Height          =   285
         Left            =   3360
         TabIndex        =   2
         Text            =   "ADMIN"
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label lblStatus
         AutoSize        =   -1  'True
         Caption         =   "Status: Aguardando inicialização..."
         Height          =   195
         Left            =   2040
         TabIndex        =   10
         Top             =   1170
         Width           =   2550
      End
      Begin VB.Label Label3
         AutoSize        =   -1  'True
         Caption         =   "Mensagem:"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   780
         Width           =   840
      End
      Begin VB.Label Label2
         AutoSize        =   -1  'True
         Caption         =   "Usuário:"
         Height          =   195
         Left            =   2640
         TabIndex        =   11
         Top             =   420
         Width           =   600
      End
      Begin VB.Label Label1
         AutoSize        =   -1  'True
         Caption         =   "Empresa:"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   420
         Width           =   690
      End
   End
   Begin VB.PictureBox picFlutterContainer
      BackColor       =   &H00E0E0E0&
      Height          =   5295
      Left            =   120
      ScaleHeight     =   5235
      ScaleWidth      =   11715
      TabIndex        =   12
      Top             =   1800
      Width           =   11775
   End
End
Attribute VB_Name = "frmFlutterHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ============================================================================
' FORM: frmFlutterHost
' DESCRIÇÃO: Formulário host para aplicação Flutter (NomeApp)
' ============================================================================

Private Const FLUTTER_EXE_PATH As String = "NomeApp.exe"

' === EVENTO: LOAD ===

Private Sub Form_Load()
    ' Centralizar form
    Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2

    ' Inicializar mensagem padrão
    txtMensagem.Text = "Olá do VB6!"

    lblStatus.Caption = "Status: Pronto para iniciar"
End Sub

' === EVENTO: RESIZE ===

Private Sub Form_Resize()
    On Error Resume Next

    ' Redimensionar container Flutter
    If Me.WindowState <> vbMinimized Then
        picFlutterContainer.Move 120, fraControles.Top + fraControles.Height + 120, _
                                  Me.ScaleWidth - 240, Me.ScaleHeight - (fraControles.Top + fraControles.Height + 240)

        ' Redimensionar Flutter se estiver ativo
        If FlutterEstaAtivo() Then
            RedimensionarFlutter picFlutterContainer.ScaleWidth, picFlutterContainer.ScaleHeight
        End If
    End If
End Sub

' === EVENTO: UNLOAD ===

Private Sub Form_Unload(Cancel As Integer)
    ' Encerrar Flutter antes de fechar
    If FlutterEstaAtivo() Then
        EncerrarFlutter
    End If

    tmrWatchdog.Enabled = False
End Sub

' === BOTÃO: INICIAR FLUTTER ===

Private Sub btnIniciar_Click()
    On Error GoTo ErrorHandler

    Dim sucesso As Boolean

    lblStatus.Caption = "Status: Inicializando Flutter..."
    lblStatus.Refresh

    ' Iniciar Flutter com parâmetros do ERP
    sucesso = IniciarFlutterApp( _
        picFlutterContainer.hWnd, _
        App.Path & "\" & FLUTTER_EXE_PATH, _
        txtUsuario.Text, _
        "", _
        txtEmpresa.Text, _
        "expedicao" _
    )

    If sucesso Then
        lblStatus.Caption = "Status: " & ObterStatusFlutter()

        ' Habilitar controles
        btnIniciar.Enabled = False
        btnEnviarMensagem.Enabled = True
        btnEnviarComando.Enabled = True
        btnEncerrar.Enabled = True
        txtUsuario.Enabled = False
        txtEmpresa.Enabled = False

        ' Ativar watchdog
        tmrWatchdog.Enabled = True

        ' Enviar mensagem inicial
        Sleep 500  ' Aguardar Flutter inicializar completamente
        EnviarComandoFlutter "init", "Conexão estabelecida com VB6"
    Else
        lblStatus.Caption = "Status: Falha ao iniciar"
        MsgBox "Não foi possível iniciar o Flutter." & vbCrLf & vbCrLf & _
               "Verifique se o arquivo existe:" & vbCrLf & App.Path & "\" & FLUTTER_EXE_PATH, _
               vbExclamation, "NomeApp"
    End If

    Exit Sub

ErrorHandler:
    lblStatus.Caption = "Status: Erro"
    MsgBox "Erro: " & Err.Description, vbCritical, "NomeApp"
End Sub

' === BOTÃO: ENVIAR MENSAGEM ===

Private Sub btnEnviarMensagem_Click()
    If txtMensagem.Text <> "" Then
        EnviarMensagemFlutter txtMensagem.Text
        txtMensagem.Text = ""
        txtMensagem.SetFocus
    End If
End Sub

' === BOTÃO: ENVIAR COMANDO JSON ===

Private Sub btnEnviarComando_Click()
    ' Exemplo: Enviar pedido para expedição
    Dim jsonDados As String

    jsonDados = "{""pedEmpresa"":""" & txtEmpresa.Text & """,""pedNumero"":""12345""}"
    EnviarComandoFlutter "carregarPedido", jsonDados

    MsgBox "Comando JSON enviado!" & vbCrLf & vbCrLf & _
           "Ação: carregarPedido" & vbCrLf & _
           "Dados: " & jsonDados, _
           vbInformation, "NomeApp"
End Sub

' === BOTÃO: ENCERRAR FLUTTER ===

Private Sub btnEncerrar_Click()
    Dim resposta As VbMsgBoxResult

    resposta = MsgBox("Deseja encerrar a aplicação Flutter?", vbQuestion + vbYesNo, "NomeApp")

    If resposta = vbYes Then
        EncerrarFlutter

        ' Resetar controles
        btnIniciar.Enabled = True
        btnEnviarMensagem.Enabled = False
        btnEnviarComando.Enabled = False
        btnEncerrar.Enabled = False
        txtUsuario.Enabled = True
        txtEmpresa.Enabled = True

        tmrWatchdog.Enabled = False
        lblStatus.Caption = "Status: Encerrado"
    End If
End Sub

' === TIMER: WATCHDOG ===

Private Sub tmrWatchdog_Timer()
    ' Verificar se Flutter ainda está ativo
    If Not FlutterEstaAtivo() Then
        tmrWatchdog.Enabled = False

        MsgBox "A aplicação Flutter foi encerrada inesperadamente!", vbExclamation, "NomeApp"

        ' Resetar controles
        btnIniciar.Enabled = True
        btnEnviarMensagem.Enabled = False
        btnEnviarComando.Enabled = False
        btnEncerrar.Enabled = False
        txtUsuario.Enabled = True
        txtEmpresa.Enabled = True

        lblStatus.Caption = "Status: Inativo (encerrado inesperadamente)"
    Else
        lblStatus.Caption = "Status: " & ObterStatusFlutter()
    End If
End Sub
