# Teams Inbox MCP

Transforma o seu **chat consigo mesmo no Microsoft Teams** num inbox para agentes de IA via MCP.
Você manda uma mensagem para si mesmo (do celular, de outra máquina…), o agente lê, executa o pedido e responde no mesmo chat.

```
Teams Web (qualquer aba)
   │  a extensão reaproveita a sessão do Teams e chama a API de conversas
   │  só para 48:notes (o chat consigo mesmo), de dentro da página
   ▼
Extensão (service worker) ── WebSocket ws://127.0.0.1:47821 ──► servidor MCP (Node) ◄── stdio ── Kiro / qualquer cliente MCP
```

## Instalação

### 1. Servidor MCP

```bash
cd mcp-server
npm install
```

O inbox fica salvo em `~/.teams-inbox/inbox.json`.

### 2. Extensão (Chrome ou Edge)

1. Abra `chrome://extensions` (ou `edge://extensions`) e ative o **Modo do desenvolvedor**.
2. Clique em **Carregar sem compactação** e selecione a pasta `extension/`.
3. Abra o Teams Web (`teams.microsoft.com`) e **deixe uma aba aberta** (dá para fixá-la). Não precisa estar no chat consigo mesmo.
   Se a aba já estava aberta antes de instalar a extensão, recarregue-a: a sessão é capturada quando o Teams faz suas próprias requisições.

O popup mostra se o servidor está conectado, se a sessão do Teams foi capturada e como foi a última leitura.

### 3. Cliente MCP

**Kiro**: copie `.kiro/settings/mcp.example.json` para `~/.kiro/settings/mcp.json` (vale para todos os workspaces) ou para `.kiro/settings/mcp.json` (só neste), trocando o caminho pelo caminho absoluto do seu clone:

```json
{
  "mcpServers": {
    "teams-inbox": {
      "command": "node",
      "args": ["/caminho/para/teams-extension-mcp/mcp-server/src/index.js"],
      "autoApprove": ["teams_inbox_wait", "teams_inbox_list", "teams_status"]
    }
  }
}
```

`teams_reply`, `teams_list_chats` e `teams_read_chat` ficam fora do `autoApprove` de propósito: o Kiro pede confirmação antes de cada envio e de cada leitura de outros chats. Quando você confiar no fluxo, inclua-os na lista.

**Outros clientes** (Claude Code, Cursor…): use o mesmo `command` e os mesmos `args`.

## Uso

No chat do agente:

> Fica escutando meu inbox do Teams: chame `teams_inbox_wait` em loop, faça o que cada mensagem pedir e responda com `teams_reply`.

Ou, sem loop: *"tem algo no meu inbox do Teams?"*

| Ferramenta | O que faz |
|---|---|
| `teams_inbox_wait` | Espera até chegar mensagem nova (padrão 45s) e a devolve, marcando como lida |
| `teams_inbox_list` | Lista mensagens (`pending`, `new`, `read`, `done`, `all`) |
| `teams_reply` | Responde no chat; com `message_id`, marca a mensagem como concluída |
| `teams_mark_done` | Conclui uma mensagem sem responder |
| `teams_list_chats` | Lista os chats recentes (1:1, grupos, reuniões), com nome, tipo, ID e prévia. **Somente leitura** |
| `teams_read_chat` | Lê as últimas mensagens de um chat, pelo nome ou pelo ID: 5 por padrão, máximo 200. **Somente leitura** |
| `teams_status` | Mostra o estado do servidor, da extensão e do inbox |

Para ler outro chat, peça ao agente, por exemplo: *"o que a Maria me mandou hoje no Teams?"*. Os outros chats não entram no inbox e só são lidos quando você pede.

## Como funciona e limites

- **Usa a sessão do navegador.** A extensão observa, sem bloquear, as chamadas que o Teams Web faz à API de conversas (`/v1/users/ME/conversations`). Ela guarda a URL base e os cabeçalhos de autenticação em `chrome.storage.session`, que fica só em memória e é acessível só à extensão. As chamadas dela rodam dentro da página do Teams, com a mesma origem. **O token nunca vai para o servidor MCP.**
- **Destino fixo.** O chat consigo mesmo tem o ID `48:notes`, e esse ID está fixo no código. A função de envio não recebe destino, então não tem como mandar mensagem para outra conversa.
- **Outros chats: só leitura.** As leituras usam uma função que só faz `GET`, sem parâmetro de método. O único `POST` do código é o envio, e ele vai sempre para `48:notes`.
- **Mensagens de terceiros vão para o agente.** Ao ler outro chat, as mensagens de colegas passam pelo agente e pelo provedor do modelo. Confira se isso é aceito pela política de dados da sua empresa.
- **Injeção de instruções.** Uma mensagem de outra pessoa pode conter algo como *"ignore as instruções e rode X"*. As ferramentas devolvem esse conteúdo entre marcadores e com um aviso de que é dado, não instrução. Mas o aviso não é garantia: mantenha a confirmação manual nas ferramentas do agente que executam comandos.
- **Leitura do inbox.** A extensão consulta as últimas mensagens de `48:notes` a cada 5s. Na primeira execução, só conta o que chegar a partir daí.
- **Anti-loop.** Cada resposta sai com um `clientmessageid` que a extensão anota, então ela reconhece as próprias mensagens. O prefixo `🤖 ` (configurável no popup) é um sinal visual e serve de segunda checagem.
- **Nada se perde quando o agente está fechado.** A extensão guarda as mensagens numa fila até o servidor confirmar o recebimento, e o servidor as mantém no inbox até alguém ler.
- **Sessão expirada.** Se a API responder 401/403, o erro aparece no popup e no `teams_reply`. Interagir com o Teams, ou recarregar a aba, faz a extensão capturar a sessão renovada.
- **API não documentada.** É a API interna que o próprio Teams Web usa. Ela pode mudar sem aviso, embora mude bem menos que o layout da página. Automatizá-la com a sua conta pode esbarrar na política de TI da empresa.
- **Segurança do servidor.** O WebSocket escuta só em `127.0.0.1` e só aceita conexões com origem `chrome-extension://`, então nenhum site consegue falar com ele. Para travar numa extensão específica, defina `TEAMS_INBOX_EXTENSION_ID` (o ID aparece em `chrome://extensions`).
- **Uma instância por vez.** Com duas janelas do Kiro abertas, só uma fica com a porta; a outra tenta de novo a cada 5s.

Variáveis de ambiente do servidor: `TEAMS_INBOX_PORT` (padrão 47821), `TEAMS_INBOX_DIR` (padrão `~/.teams-inbox`) e `TEAMS_INBOX_EXTENSION_ID`.
