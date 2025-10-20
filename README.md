# Mini-ERP RRConsultoria (VBA/Excel)

Pequeno sistema de gestão para oficinas FERRAMENTARIA/SERRALHERIA construído em VBA puro para Excel, com back-end em abas ocultas e interface principal em UserForms.

## Pré-requisitos
- Microsoft Excel 2016 ou Microsoft 365 (32 ou 64 bits).
- Macros habilitadas (arquivo deve ser salvo como **.xlsm** ou **.xlsb**).
- Permissão para gravar arquivos em pastas configuradas (PDF, Backup, Exportação).

## Instalação passo a passo
1. **Obter os arquivos**
   - Baixe o repositório como ZIP pelo GitHub ou execute `git clone` em uma pasta local.
2. **Preparar a pasta de trabalho**
   - Abra o Excel, crie uma nova pasta e salve-a imediatamente como `RRConsultoria.xlsm`.
   - Ao abrir o arquivo, clique em **Habilitar Conteúdo** / **Enable Macros**.
3. **Importar módulos e formulários**
   - Pressione `ALT+F11` para abrir o Editor VBA (VBE).
   - No painel *Project Explorer*, selecione **File ▸ Import File…** e importe todos os arquivos `.bas`, `.cls` e `.frm` deste repositório. Repita até que todos os módulos e UserForms estejam listados no projeto.
   - Para cada arquivo `.frm`, crie uma UserForm vazia (caso ainda não exista), renomeie-a conforme o arquivo e importe o code-behind – os controles são montados em tempo de execução.
4. **Compilar**
   - No VBE, use **Debug ▸ Compile VBAProject** e corrija eventuais mensagens até obter sucesso.
5. **Inicializar estruturas**
   - No Excel ou pela *Immediate Window*, execute a rotina de inicialização para criar abas, tabelas e valores padrão:

     ```vba
     Init_All
     ```

   - Após a primeira execução, salve, feche e reabra o arquivo para validar o evento `Workbook_Open`.

## Como usar o Mini-ERP
### Abrindo a Home
- Ao reabrir o arquivo, a tela **frmHome** será exibida automaticamente.
- O painel superior mostra o resumo: Empresa, OS abertas/em produção, total a receber (30 dias) e materiais em estoque crítico.

### Navegação
- Os botões da Home utilizam aceleradores (Alt+Letra) e uma *tag* interna para roteamento:
  - **Cadastros (&C)** – abre o menu de cadastros (clientes, fornecedores, etc.).
  - **Produção (&P)** – abre o hub de Ordens de Serviço (frmOS_Hub) com atalhos para abrir, liberar, apontar e fechar OS.
  - **Financeiro (&F)** – abre o centro financeiro (frmReceber ou menu Financeiro).
  - **Relatórios (&R)** – acessa frmRelatorios com DRE, Balanço e Fluxo de Caixa.
  - **Configurações (&G)** – abre frmConfiguracoes para ajustar empresa, caminhos, segurança e backups.
  - **Ajuda (&A)** – exibe frmAbout com versão, atalhos e caminhos configurados.

### Busca Global
- Digite termos no campo de busca e clique **Buscar**:
  - Formato `OS-XXXX` abre diretamente o formulário frmOS_Abrir carregando a OS.
  - Documentos com 11 ou 14 dígitos são tratados como CPF/CNPJ e buscam o cadastro do cliente.
  - Outros textos listam clientes/OS contendo o termo para seleção rápida.

## Visão geral das fases
1. **Fase 1 – Estrutura Base**: criação de abas ocultas, tabelas, rotina Init_All, log e Home inicial.
2. **Fase 2 – Cadastros**: repositórios CRUD, formulários de clientes/fornecedores/funcionários/máquinas/processos/materiais/produtos.
3. **Fase 3 – Produção**: pedidos, OS, reservas de materiais, apontamentos, impressão e fluxo de estados da OS.
4. **Fase 4 – Financeiro**: contas a receber/pagar, caixa, relatórios financeiros, PDF de DRE/Fluxo/Balanço.
5. **Fase 5 – Configurações & Segurança**: configurações avançadas, usuários/roles, auditoria, backups e alertas.
6. **Fase 6 – Lean/Productividade**: paradas, cálculos de OEE, lead time, dashboards e impressões lean.
7. **Fase 7 – Migração & BI**: dicionário de dados, exportação/importação em CSV, camadas Power BI e central de migração.

## FAQ Rápido
- **"Cliquei em um botão e nada abriu"**
  - Verifique se os módulos `modHome_Showers` e `modHome_Router` estão importados e se o formulário correspondente (por exemplo, `frmOS_Hub` ou `frmReceber`) existe no projeto.
- **"O resumo da Home está vazio"**
  - Confirme se as tabelas `_OS_HDR`, `_FIN_RECEBER` e `_D_Material` existem. Rode `Init_All` novamente se necessário e garanta que houve ao menos um cadastro para alimentar os contadores.
- **"As tabelas não foram criadas"**
  - Execute `Init_All` pela *Immediate Window* (`CTRL+G`, digite `Init_All`, pressione ENTER). Certifique-se de que macros estão habilitadas.

## Próximos passos sugeridos
- Refinar a UX com abas adicionais, dashboards interativos e atalhos específicos por área.
- Automatizar testes de regressão e checklist de dados.
- Planejar migração futura para back-end SQL/serviço web mantendo a mesma interface.

Com esse roteiro, qualquer gestor de PME ou técnico interno consegue importar o projeto, compilar e utilizar o MVP do Mini-ERP RRConsultoria sem suporte adicional.
