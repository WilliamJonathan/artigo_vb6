# VB6 + Flutter — embed de janela filha

PoC publicável que embute um app **Flutter Windows** dentro de formulários **VB6**, usando Win32 (`SetParent`, `CreateProcess`) e comunicação via `WM_COPYDATA`.

**Artigo detalhado:** [ARTIGO_LINKEDIN.md](ARTIGO_LINKEDIN.md)

---

## Início rápido

| Etapa | Ação |
|-------|------|
| 1 | Abra `NomeAppFlutterHost.vbp` no Visual Basic 6 |
| 2 | Faça o build Flutter (`flutter build windows --release`) e copie `NomeApp.exe` + pasta `data\` + DLLs para a pasta do `.vbp` |
| 3 | Execute (F5) e clique em **Iniciar Flutter** |

---

## Como funciona

```
VB6 (host)                         Flutter (filho)
──────────                         ──────────────
IniciarFlutterApp()    ──spawn──►   NomeApp.exe (--hidden --frameless)
FindWindow + SetParent ◄──hwnd───   janela "NomeAppFlutter"
Form_Resize            ──size──►   RedimensionarFlutter()
WM_COPYDATA            ◄────────►  mensagens / comandos JSON
Form_Unload            ──kill──►   EncerrarFlutter()
```

---

## Estrutura do repositório

| Arquivo | Função |
|---------|--------|
| `modFlutterHost.bas` | Embed, IPC e ciclo de vida |
| `frmFlutterHost.frm` | Formulário de demonstração |
| `NomeAppFlutterHost.vbp` | Projeto VB6 para testes |
| `flutter_examples/main.cpp` | Referência para `windows/runner/main.cpp` |
| `flutter_examples/main.dart.exemplo` | Referência para `lib/main.dart` (CLI + login Windows) |

---

## Contrato VB6 ↔ Flutter

Estes valores **precisam coincidir** entre host e app:

| Item | Valor no exemplo |
|------|------------------|
| Título da janela Win32 | `NomeAppFlutter` |
| Executável | `NomeApp.exe` na pasta do VB6 (`App.Path`) |
| Flags de inicialização | `--hidden --frameless` |
| Credenciais / contexto | `--usuario`, `--senha`, `--empresa`, `--modulo` |

O `--modulo` vira rota inicial no Flutter (`expedicao` → `/expedicao`).

---

## Preparar o app Flutter

### `windows/runner/main.cpp`

Copie/adapte a partir de [`flutter_examples/main.cpp`](flutter_examples/main.cpp):

- Título fixo `NomeAppFlutter` (usado pelo `FindWindow` do VB6)
- Suporte às flags `--hidden` e `--frameless`

### `lib/main.dart`

Copie/adapte a partir de [`flutter_examples/main.dart.exemplo`](flutter_examples/main.dart.exemplo):

- Parse dos argumentos de linha de comando
- Login automático no Windows quando o VB6 envia credenciais

---

## Build e deploy

```powershell
cd D:\caminho\do\seu\projeto\flutter
flutter build windows --release
```

Copie o conteúdo de `build\windows\x64\runner\Release\` para a pasta do VB6. Renomeie o `.exe` para `NomeApp.exe` se necessário.

---

## Integrar no seu ERP

Importe `modFlutterHost.bas`, adicione um `PictureBox` e chame:

```vb
ok = IniciarFlutterApp( _
    picFlutterContainer.hWnd, _
    App.Path & "\NomeApp.exe", _
    "ADMIN", "123456", "01", "expedicao" _
)
```

| Evento do form | Chamada |
|----------------|---------|
| `Form_Resize` | `RedimensionarFlutter largura, altura` |
| `Form_Unload` | `EncerrarFlutter` |

### API do módulo

| Função | Descrição |
|--------|-----------|
| `IniciarFlutterApp(...)` | Inicia o processo e faz o embed |
| `RedimensionarFlutter(largura, altura)` | Ajusta a janela filha |
| `EnviarMensagemFlutter(mensagem)` | Texto via `WM_COPYDATA` |
| `EnviarComandoFlutter(acao, dados)` | JSON estruturado |
| `FlutterEstaAtivo()` | Verifica processo/janela |
| `EncerrarFlutter()` | Encerra o processo |
| `ObterStatusFlutter()` | Status para diagnóstico |

---

## Solução de problemas

| Sintoma | O que verificar |
|---------|-----------------|
| Timeout ao iniciar | Título `NomeAppFlutter` idêntico no VB6 e no `main.cpp` |
| Tela preta | `WS_CLIPCHILDREN` no parent (já aplicado em `IniciarFlutterApp`) |
| DLL não encontrada | Copie a pasta `Release\` inteira, não só o `.exe` |
| Login não automático | VB6 deve passar `--usuario` e `--senha`; veja `main.dart.exemplo` |

---

## Contribuindo

Este repositório é público para consulta e referência. Alterações na branch `main` passam por pull request — veja a seção de proteção de branch nas configurações do GitHub.

**Autor:** Jonathan William da Silva
