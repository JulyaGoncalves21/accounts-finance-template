# Accounts: controle financeiro em Google Sheets

**Autoria:** Julya Gonçalves
**Licença:** [MIT](LICENSE)

> **Português** | [English](#english)

Planilha de controle financeiro pessoal com automações em Google Apps Script. Não exige instalação, Python ou ferramentas pagas: tudo roda na sua conta Google.

## Link da planilha modelo

- **Modelo (somente leitura):** [docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY](https://docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/edit)
- **Fazer uma cópia gratuita:** [docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/copy](https://docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/copy)

Cada pessoa deve usar a própria cópia. Os dados e as automações ficam isolados na planilha de cada usuário.

## Funcionalidades

- Dashboard com gráficos de rosca e totais por categoria
- Lançamentos de Pix, contas fixas, receitas e cartão de crédito
- Controle de terceiros e reembolsos
- Parcelamentos com barras de progresso e projeção das parcelas futuras
- Categorias com chips coloridos (listas suspensas nativas do Google Sheets)
- Navegação fixa entre os meses e expansão automática das tabelas
- Criação automática das competências do ano seguinte, a partir de novembro
- Ano inicial padrão: 2027

## Tecnologias

- Google Sheets
- Google Apps Script (V8), com gatilhos instaláveis
- API do Google Sheets v4 (serviço avançado do Apps Script)

## Como usar

1. Abra o modelo e clique em **Fazer uma cópia** (link acima, quando disponível).
2. Na sua cópia, abra o menu **Accounts** e clique em **Configuração inicial**.
3. Autorize o acesso da sua conta Google quando solicitado. A configuração pode ser repetida sem criar gatilhos duplicados.
4. Comece a lançar seus dados nos meses correspondentes.

## Limitações conhecidas

- O ano inicial da planilha modelo é 2027. Alterá-lo ainda não é automático.
- O ciclo financeiro é fixo no modelo. Personalização de nome e ciclo ainda não está disponível.

## Privacidade

A planilha e o script ficam na sua conta Google. O projeto não inclui credenciais, IDs de planilhas pessoais nem dados financeiros reais. A planilha modelo está publicada com acesso de leitor para qualquer pessoa com o link, sem dados pessoais.

## Licença

Distribuído sob a [licença MIT](LICENSE). Você pode usar, copiar e adaptar livremente, desde que mantenha o aviso de copyright.

---

<a id="english"></a>

# Accounts: personal finance tracker in Google Sheets

**Author:** Julya Gonçalves
**License:** [MIT](LICENSE)

> [Português](#accounts-controle-financeiro-em-google-sheets) | **English**

A personal finance spreadsheet with Google Apps Script automations. No installation, Python, or paid tools are required: everything runs in your own Google account.

## Template link

- **Template (view only):** [docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY](https://docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/edit)
- **Make a free copy:** [docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/copy](https://docs.google.com/spreadsheets/d/1G4x5UXOWNy7St7kqR33-nnGCiEqys_4MQwsy3PLogSY/copy)

Each person should use their own copy. Data and automations stay isolated in each user's spreadsheet.

## Features

- Dashboard with donut charts and category totals
- Pix, fixed expenses, income, and credit card entries
- Third-party and reimbursement tracking
- Installments with progress bars and projections of future payments
- Colored category chips (native Google Sheets dropdowns)
- Frozen month navigation and automatic table expansion
- Automatic creation of next year's months, starting in November
- Default start year: 2027

## Technologies

- Google Sheets
- Google Apps Script (V8), with installable triggers
- Google Sheets API v4 (Apps Script advanced service)

## How to use

1. Open the template and click **Make a copy** (link above, once available).
2. In your copy, open the **Accounts** menu and click **Initial setup**.
3. Authorize your Google account when prompted. The setup can be repeated without creating duplicate triggers.
4. Start entering your data in the matching months.

## Known limitations

- The template's start year is 2027. Changing it is not automatic yet.
- The financial cycle is fixed in the template. Customizing the name and cycle is not available yet.

## Privacy

The spreadsheet and script live in your Google account. This project contains no credentials, no personal spreadsheet IDs, and no real financial data. The template spreadsheet is shared as view-only for anyone with the link, with no personal data.

## License

Released under the [MIT License](LICENSE). You may use, copy, and adapt it freely, provided the copyright notice is kept.
