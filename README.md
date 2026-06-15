# Integração VB6 + Flutter

Embute um app Flutter como janela filha dentro de formulários VB6, usando Win32 `SetParent` e comunicação via `WM_COPYDATA`.

Artigo completo: [ARTIGO_LINKEDIN.md](ARTIGO_LINKEDIN.md)

## Arquivos

| Arquivo | Descrição |
|---------|-----------|
| `modFlutterHost.bas` | Módulo com embed, IPC e ciclo de vida |
| `frmFlutterHost.frm` | Form de demonstração |
| `NomeAppFlutterHost.vbp` | Projeto VB6 de teste |
| `flutter_examples/main.cpp` | Referência para `windows/runner/main.cpp` |
| `flutter_examples/main.dart` | Referência para `lib/main.dart` (CLI + login Windows) |

## Pré-requisitos no Flutter

### 1. `windows/runner/main.cpp`

Veja o exemplo completo em [`flutter_examples/main.cpp`](flutter_examples/main.cpp):

- Título fixo `NomeAppFlutter` (usado pelo `FindWindow` do VB6)
- Suporte às flags `--hidden` e `--frameless` (com ou sem `--`)

### 2. `lib/main.dart`

Veja o exemplo em [`flutter_examples/main.dart`](flutter_examples/main.dart):

- Parse de `--usuario`, `--senha`, `--empresa`, `--modulo`, `--rota`
- Login automático no Windows quando o VB6 passa credenciais
- `--modulo` convertido em rota (`expedicao` → `/expedicao`)

## Build e deploy

```powershell
cd D:\caminho\do\seu\projeto\flutter
flutter build windows --release
```

Renomeie/copie o executável para `NomeApp.exe` e coloque junto ao VB6 com a pasta `data\` e DLLs.

## Testar

1. Abra `NomeAppFlutterHost.vbp` no Visual Basic 6
2. Coloque `NomeApp.exe` e `data\` na mesma pasta do `.vbp`
3. Compile e execute (F5) → **Iniciar Flutter**

## Integrar no seu ERP

Importe `modFlutterHost.bas`, adicione um `PictureBox` e chame:

```vb
ok = IniciarFlutterApp( _
    picFlutterContainer.hWnd, _
    App.Path & "\NomeApp.exe", _
    "ADMIN", "123456", "01", "expedicao" _
)
```

No `Form_Resize`: `RedimensionarFlutter`. No `Form_Unload`: `EncerrarFlutter`.

## API do módulo

| Função | Descrição |
|--------|-----------|
| `IniciarFlutterApp(...)` | Inicia o Flutter embeddado |
| `RedimensionarFlutter(largura, altura)` | Ajusta a janela filha |
| `EnviarMensagemFlutter(mensagem)` | Envia texto via `WM_COPYDATA` |
| `EnviarComandoFlutter(acao, dados)` | Envia JSON estruturado |
| `FlutterEstaAtivo()` | Verifica processo/janela |
| `EncerrarFlutter()` | Encerra graciosamente |
| `ObterStatusFlutter()` | Status de diagnóstico |

## Solução de problemas

| Problema | Verificação |
|----------|-------------|
| Timeout ao iniciar | `NomeAppFlutter` idêntico em VB6 e `main.cpp` |
| Tela preta | `WS_CLIPCHILDREN` no parent (já em `IniciarFlutterApp`) |
| DLL não encontrada | Copie toda a pasta `Release\` |
| Login não automático | `--usuario` e `--senha` na CLI; veja `flutter_examples/main.dart` |
