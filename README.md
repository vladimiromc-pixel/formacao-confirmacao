# Confirmação de Formação

Aplicação web para envio de convites de confirmação de participações em formação.

## Funcionalidades

- Interface para criar formações e adicionar participantes
- Envio automático de emails de confirmação
- Participantes podem confirmar ou recusar presença via link no email
- Registo de todas as confirmações

## Configuração

1. Copie o ficheiro `.env.example` para `.env`
2. Preencha as credenciais Microsoft Graph:
   - `GRAPH_TENANT_ID`: Tenant ID do Entra ID
   - `GRAPH_CLIENT_ID`: Client ID da aplicação
   - `GRAPH_CLIENT_SECRET`: Client secret da aplicação
   - `SMTP_FROM`: Remetente (ex: vladimiro.viana@monte.pt)
3. O envio de email é feito via Microsoft Graph (`/users/{from}/sendMail`), com consentimento de administrador para `Mail.Send`

## Como Usar

```bash
# Instalar dependências
npm install

# Iniciar o servidor
npm start
```

Aceda a http://localhost:3000 no navegador.

## Estrutura

```
formacao-app/
├── server.js           # Backend Node.js
├── public/
│   └── index.html      # Interface web
├── .env.example        # Exemplo de configuração
├── .env                # Configuração real (não partilhar)
└── package.json
```
