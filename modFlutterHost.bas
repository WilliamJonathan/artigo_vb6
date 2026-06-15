Attribute VB_Name = "modFlutterHost"
Option Explicit

' ============================================================================
' MÓDULO: modFlutterHost
' DESCRIÇÃO: Integração VB6 + Flutter (NomeApp)
' VERSÃO: 1.0 (2026-04-23)
' COMPATÍVEL COM: Flutter 3.10+ (Impeller)
' ============================================================================

' === DECLARAÇÕES WIN32 API ===

' Gestão de Janelas
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function MoveWindow Lib "user32" (ByVal hWnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function BringWindowToTop Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long

' Gestão de Processos
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessA" ( _
    ByVal lpApplicationName As String, ByVal lpCommandLine As String, _
    ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
    ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
    ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, _
    lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' Comunicação IPC (WM_COPYDATA)
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

' === CONSTANTES ===

' Estilos de Janela (GetWindowLongPtr)
Private Const GWL_STYLE As Long = -16
Private Const GWL_EXSTYLE As Long = -20

' Window Styles
Private Const WS_CHILD As Long = &H40000000
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_CLIPCHILDREN As Long = &H2000000
Private Const WS_CLIPSIBLINGS As Long = &H4000000
Private Const WS_POPUP As Long = &H80000000
Private Const WS_CAPTION As Long = &HC00000
Private Const WS_THICKFRAME As Long = &H40000
Private Const WS_EX_TOPMOST As Long = &H8

' SetWindowPos Flags
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_FRAMECHANGED As Long = &H20
Private Const HWND_TOP As Long = 0

' Processo
Private Const STILL_ACTIVE As Long = &H103

' Mensagens
Private Const WM_COPYDATA As Long = &H4A
Private Const WM_CLOSE As Long = &H10

' ShowWindow Commands
Private Const SW_HIDE As Long = 0
Private Const SW_SHOWNORMAL As Long = 1

' === ESTRUTURAS ===

Private Type STARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
End Type

Private Type COPYDATASTRUCT
    dwData As Long
    cbData As Long
    lpData As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' === VARIÁVEIS GLOBAIS ===

Public g_FlutterHwnd As Long
Public g_ProcessInfo As PROCESS_INFORMATION
Public g_ParentHwnd As Long

' === FUNÇÃO PRINCIPAL: INICIALIZAR FLUTTER ===

Public Function IniciarFlutterApp( _
    ByVal parentHwnd As Long, _
    ByVal flutterExePath As String, _
    Optional ByVal usuario As String = "", _
    Optional ByVal senha As String = "", _
    Optional ByVal empresa As String = "", _
    Optional ByVal modulo As String = "" _
) As Boolean

    On Error GoTo ErrorHandler

    Dim si As STARTUPINFO
    Dim tentativas As Integer
    Dim estilo As Long
    Dim exEstilo As Long
    Dim cmdLine As String
    Dim workingDir As String
    Dim pos As Long

    g_ParentHwnd = parentHwnd

    ' === 1. VALIDAR CAMINHO DO EXECUTÁVEL ===
    If Dir(flutterExePath) = "" Then
        MsgBox "Executável Flutter não encontrado:" & vbCrLf & flutterExePath, vbCritical, "NomeApp"
        IniciarFlutterApp = False
        Exit Function
    End If
    
    ' === 2. EXTRAIR DIRETÓRIO DO EXECUTÁVEL (CRÍTICO PARA FLUTTER) ===
    pos = InStrRev(flutterExePath, "\")
    If pos > 0 Then
        workingDir = Left(flutterExePath, pos - 1)
    Else
        workingDir = App.Path
    End If

    ' === 3. CONFIGURAR PARENT PARA CLIPCHILDREN (CRÍTICO PARA IMPELLER) ===
    estilo = GetWindowLongPtr(parentHwnd, GWL_STYLE)
    estilo = estilo Or WS_CLIPCHILDREN Or WS_CLIPSIBLINGS
    SetWindowLongPtr parentHwnd, GWL_STYLE, estilo

    ' === 4. CONSTRUIR LINHA DE COMANDO COM PARÂMETROS DO ERP ===
    cmdLine = """" & flutterExePath & """ --hidden --frameless"

    If usuario <> "" Then
        cmdLine = cmdLine & " --usuario """ & usuario & """"
    End If

    If senha <> "" Then
        cmdLine = cmdLine & " --senha """ & senha & """"
    End If

    If empresa <> "" Then
        cmdLine = cmdLine & " --empresa """ & empresa & """"
    End If

    If modulo <> "" Then
        cmdLine = cmdLine & " --modulo """ & modulo & """"
    End If

    ' === 5. INICIAR PROCESSO FLUTTER COM WORKING DIRECTORY CORRETO ===
    si.cb = Len(si)
    si.dwFlags = 1  ' STARTF_USESHOWWINDOW
    si.wShowWindow = SW_HIDE  ' Inicia oculto para evitar flash

    If CreateProcess(vbNullString, cmdLine, 0, 0, 0, 0, 0, workingDir, si, g_ProcessInfo) = 0 Then
        MsgBox "Falha ao iniciar processo Flutter" & vbCrLf & "Erro: " & Err.LastDllError, vbCritical, "NomeApp"
        IniciarFlutterApp = False
        Exit Function
    End If

    ' === 6. AGUARDAR JANELA COM TIMEOUT INTELIGENTE ===
    For tentativas = 1 To 150  ' 15 segundos (100ms * 150)
        g_FlutterHwnd = FindWindow(vbNullString, "NomeAppFlutter")  ' Título único
        If g_FlutterHwnd <> 0 Then Exit For
        Sleep 100
        DoEvents  ' Permite que VB6 processe mensagens
    Next tentativas

    If g_FlutterHwnd = 0 Then
        TerminateProcess g_ProcessInfo.hProcess, 0
        CloseHandle g_ProcessInfo.hProcess
        CloseHandle g_ProcessInfo.hThread
        MsgBox "Timeout: Janela Flutter não encontrada após 15 segundos", vbCritical, "NomeApp"
        IniciarFlutterApp = False
        Exit Function
    End If

    ' === 7. REMOVER BORDAS E CONVERTER PARA WS_CHILD ===
    estilo = GetWindowLongPtr(g_FlutterHwnd, GWL_STYLE)
    estilo = estilo And Not WS_CAPTION
    estilo = estilo And Not WS_THICKFRAME
    estilo = estilo And Not WS_POPUP
    estilo = estilo Or WS_CHILD Or WS_VISIBLE
    SetWindowLongPtr g_FlutterHwnd, GWL_STYLE, estilo

    ' Remover flag TOPMOST se existir
    exEstilo = GetWindowLongPtr(g_FlutterHwnd, GWL_EXSTYLE)
    exEstilo = exEstilo And Not WS_EX_TOPMOST
    SetWindowLongPtr g_FlutterHwnd, GWL_EXSTYLE, exEstilo

    ' === 8. PARENTEAR E POSICIONAR ===
    SetParent g_FlutterHwnd, parentHwnd

    ' Forçar redimensionamento para preencher o parent
    Dim rect As RECT
    GetClientRect parentHwnd, rect
    MoveWindow g_FlutterHwnd, 0, 0, rect.Right, rect.Bottom, 1

    ' Garantir que fique no topo do Z-Order
    SetWindowPos g_FlutterHwnd, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_FRAMECHANGED
    ShowWindow g_FlutterHwnd, SW_SHOWNORMAL
    BringWindowToTop g_FlutterHwnd

    IniciarFlutterApp = True
    Exit Function

ErrorHandler:
    MsgBox "Erro ao inicializar Flutter:" & vbCrLf & Err.Description, vbCritical, "NomeApp"
    IniciarFlutterApp = False
End Function

' === REDIMENSIONAR JANELA FLUTTER ===

Public Sub RedimensionarFlutter(ByVal largura As Long, ByVal altura As Long)
    On Error Resume Next

    If g_FlutterHwnd = 0 Or IsWindow(g_FlutterHwnd) = 0 Then Exit Sub

    MoveWindow g_FlutterHwnd, 0, 0, largura, altura, 1
    BringWindowToTop g_FlutterHwnd
End Sub

' === COMUNICAÇÃO IPC: ENVIAR MENSAGEM PARA FLUTTER ===

Public Sub EnviarMensagemFlutter(ByVal mensagem As String)
    On Error Resume Next

    If g_FlutterHwnd = 0 Or IsWindow(g_FlutterHwnd) = 0 Then Exit Sub

    Dim cds As COPYDATASTRUCT
    Dim buffer() As Byte

    ' Converter string para bytes
    buffer = StrConv(mensagem, vbFromUnicode)

    cds.dwData = 1  ' ID personalizado (deve coincidir com Flutter)
    cds.cbData = UBound(buffer) + 1
    cds.lpData = VarPtr(buffer(0))

    SendMessage g_FlutterHwnd, WM_COPYDATA, 0, cds
End Sub

' === COMUNICAÇÃO IPC: ENVIAR COMANDO JSON ===

Public Sub EnviarComandoFlutter(ByVal acao As String, ByVal dados As String)
    ' Formato JSON simples: {"action":"nome_acao","data":"dados"}
    Dim json As String
    json = "{""action"":""" & acao & """,""data"":""" & Replace(dados, """", "\""") & """}"
    EnviarMensagemFlutter json
End Sub

' === VERIFICAR SE FLUTTER ESTÁ ATIVO ===

Public Function FlutterEstaAtivo() As Boolean
    On Error Resume Next

    Dim exitCode As Long

    ' Verificar janela
    If g_FlutterHwnd = 0 Or IsWindow(g_FlutterHwnd) = 0 Then
        FlutterEstaAtivo = False
        Exit Function
    End If

    ' Verificar processo
    If g_ProcessInfo.hProcess <> 0 Then
        GetExitCodeProcess g_ProcessInfo.hProcess, exitCode
        If exitCode <> STILL_ACTIVE Then
            FlutterEstaAtivo = False
            Exit Function
        End If
    End If

    FlutterEstaAtivo = True
End Function

' === ENCERRAR FLUTTER GRACIOSAMENTE ===

Public Sub EncerrarFlutter()
    On Error Resume Next

    ' Enviar WM_CLOSE para encerramento gracioso
    If g_FlutterHwnd <> 0 Then
        SendMessage g_FlutterHwnd, WM_CLOSE, 0, 0
        Sleep 500
    End If

    ' Forçar término se ainda estiver ativo após 500ms
    If g_ProcessInfo.hProcess <> 0 Then
        Dim exitCode As Long
        GetExitCodeProcess g_ProcessInfo.hProcess, exitCode

        If exitCode = STILL_ACTIVE Then
            TerminateProcess g_ProcessInfo.hProcess, 0
        End If

        CloseHandle g_ProcessInfo.hProcess
        CloseHandle g_ProcessInfo.hThread
    End If

    ' Limpar variáveis globais
    g_FlutterHwnd = 0
    g_ParentHwnd = 0
    g_ProcessInfo.hProcess = 0
    g_ProcessInfo.hThread = 0
End Sub

' === FUNÇÃO AUXILIAR: OBTER STATUS DO FLUTTER ===

Public Function ObterStatusFlutter() As String
    If Not FlutterEstaAtivo() Then
        ObterStatusFlutter = "Inativo"
    Else
        ObterStatusFlutter = "Ativo (HWND: " & g_FlutterHwnd & ", PID: " & g_ProcessInfo.dwProcessId & ")"
    End If
End Function
