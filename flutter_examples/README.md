# Exemplos Flutter (referência)

Arquivos de referência extraídos de um PoC real, **anonimizados** para publicação.

| Arquivo | Onde usar no seu projeto Flutter |
|---------|----------------------------------|
| `main.cpp` | `windows/runner/main.cpp` |
| `main.dart` | `lib/main.dart` (trecho de CLI + login Windows) |

## Contrato com o VB6

- Título da janela: `NomeAppFlutter`
- Executável deployado: `NomeApp.exe`
- Args enviados pelo VB6: `--hidden --frameless --usuario ... --senha ... --empresa ... --modulo ...`

Não são projetos compiláveis isolados — copie e integre no seu app Flutter existente.
