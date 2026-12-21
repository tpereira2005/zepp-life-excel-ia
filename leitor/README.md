# Leitor Zepp (`zepp-reader`)

Derivado de [SmartScaleConnect](https://github.com/AlexxIT/SmartScaleConnect) (Alexey Khit, MIT — ver [LICENSE](LICENSE)), reduzido ao que este projeto usa: autenticar na Xiaomi e ler as pesagens da Zepp Life. Não contém código que crie, altere ou apague pesagens.

| Pasta | Conteúdo |
|---|---|
| `cmd/zepp-reader` | Programa: pedido por stdin, resposta por stdout. |
| `pkg/zepp` | Sessão Zepp e leitura paginada das pesagens (com testes). |
| `pkg/xiaomi` | Autenticação OAuth2 da Xiaomi. |
| `pkg/core` | Modelo de uma pesagem e texto aleatório. |

## Contrato

- **Entrada (stdin, JSON):** um de `{"Token": "utilizador:apptoken"}`, `{"Account": "...", "Password": "..."}` ou `{"Code": "<código OAuth>"}`.
- **Saída (stdout, JSON):** `{"token": "...", "weights": [ {Date, Weight, BMI, BodyFat, ..., ProfileID} ]}`.
- **Erros:** mensagem em stderr e código 1. Se a Xiaomi exigir verificação, stderr contém `XIAOMI_VERIFICATION_URL=<url>`.
- Uma página com erro HTTP ou uma paginação parada dão erro: nunca há uma exportação parcial.

## Limitações conhecidas

- `VisceralFat` e `BasalMetabolism` são convertidos para inteiro (truncados), como no original.
- `ProteinMass` é derivada (peso × proteína / 100), não devolvida pela API.

## Compilar

Com a versão do Go fixada em [`go.mod`](go.mod), a compilação é reproduzível: em qualquer computador o resultado tem o SHA-256 de `zepp-reader.exe.sha256`.

```bat
set GOOS=windows& set GOARCH=amd64& set CGO_ENABLED=0
go build -trimpath -buildvcs=false -ldflags "-s -w" -o ..\bin\zepp-reader.exe .\cmd\zepp-reader
```

**Ao mudar o código ou a versão do Go**, o CI falha e mostra o hash novo: atualize `zepp-reader.exe.sha256` com esse valor.
