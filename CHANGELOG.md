# Changelog

## Ajuste de layout das tabelas

- Colunas com larguras proporcionais e espaçamento uniforme.
- Conteúdos e títulos centralizados.
- Controles de decisão alinhados no centro da célula.

## Totais financeiros do painel

- Soma do valor quitado para pagamentos confirmados.
- Soma do valor a pagar para itens em revisão.
- Totais incluídos no resumo executivo e mensal do Excel.

## Registro em lote de decisões

- Substituído o salvamento individual por um único formulário de alterações.
- Apenas as unidades com justificativa preenchida são gravadas.
- Decisões em lote continuam registradas na auditoria e no backup automático.

## Filtro de situação — quitado

- Opção **Quitado** adicionada ao filtro de situação.
- A filtragem de quitados usa o alerta confirmado, sem misturar com “Pago confirmado”.

## Organização do painel — pagamentos quitados

- Pagamentos confirmados foram separados da listagem de pendências.
- Nova seção **Pagamentos quitados** no painel.
- Filtros continuam aplicados às duas listagens.

## Ajuste visual e contadores

- Itens com alerta **Quitado** não entram mais nas contagens de alertas e revisão.
- Painel atualizado com azul-marinho, dourado e fundos claros conforme a referência visual.

## Regra — pagamento quitado

- Ao registrar **Pago confirmado**, o alerta da competência passa a mostrar **Quitado**.
- A competência deixa de ser contabilizada como pendência de revisão.

## Correção — registro de decisões

- Botão de confirmação força envio `POST` para `/decidir`.
- Compatibilidade com páginas antigas que enviavam a decisão como `GET`.
- Decisões continuam registradas na auditoria e incluídas no backup automático.

## Próxima versão — relatórios gerenciais

- Exportação Excel com resumo executivo e resumo mensal.
- Abas específicas para pendências e alertas.
- Manutenção do controle mensal, histórico de boletos e auditoria.
- Botão renomeado para **Exportar relatório completo**.

## Próxima versão — backup e segurança operacional

- Backup ZIP do histórico, PDFs processados e PDFs recebidos.
- Backup manual pelo painel.
- Backup automático após importações e decisões registradas.
- Retenção dos 10 backups mais recentes.

## Próxima versão — conferência e alertas

- Alerta automático para boleto vencido sem decisão de pagamento.
- Alerta para competência sem boleto recebido nos meses já vencidos.
- Contador específico de itens para revisão.
- Filtros separados por unidade, competência/mês e situação, além da busca livre.

## Próxima versão — automação dos boletos

- Leitura automática do formato real dos boletos CondoConta.
- Identificação da unidade pelo padrão `Unidade A/B - número`.
- Identificação da competência por `MM/AA` e `Mês - AAAA`.
- Captura do valor oficial do documento e do vencimento.
- PDFs válidos deixam de ser enviados para revisão por causa apenas do formato da competência.

## [3.4.0] — referência de requisitos, ainda não validada nesta cópia

Requisitos informados para a versão de referência: recuperação de downloads do Chromium, identificação de PDFs sem extensão, validação da assinatura interna, persistência após encerramento do navegador, renomeação, associação entre mensagem/unidade/documento e prevenção de duplicidades.

**Nota de auditoria:** não foi localizado nesta pasta um commit, arquivo ou pacote identificável exclusivamente como V3.4. A implementação disponível contém parte desses mecanismos em `whatsapp.py`, mas precisa ser validada com documentos reais.

## [3.3.0] — estado encontrado

- Interface web local para painel, filtros, importação, decisões, recebimentos e exportação.
- Acesso opcional pela rede local na porta 8765.
- Notificações persistidas no SQLite para importações e decisões.
- Versão exibida no cabeçalho do painel.
- Captura assistida de downloads do WhatsApp Web por eventos do Playwright.
- Validação de assinatura `%PDF-`, cópia para pasta controlada, extensão `.pdf` e prevenção de cópias por SHA-256.

## [3.2.0]

- Registro da origem dos documentos no banco de recebimentos.
- Central de recebimento e exportação consolidada.

## [3.1.0]

- Correções na identificação de mensagens e boletos.

## [3.0.0]

- Integração experimental com WhatsApp Web.

## Próxima versão — 3.5.0

Plano após aprovação do diagnóstico:

1. Criar testes automatizados isolados para arquivos sem extensão, temporários e eventos de download.
2. Reproduzir a captura com dados de teste e registrar logs estruturados.
3. Separar captura, persistência e conciliação para permitir recuperação segura após falhas.
4. Implementar associação rastreável entre mensagem, arquivo, unidade e competências.
5. Validar duplicidades, encerramento do Chromium e reinício do processo.
6. Executar validação com cópia dos boletos reais de outubro/novembro de 2026.
7. Somente depois atualizar a versão e publicar a release.

### Diretriz revisada

O WhatsApp deixa de ser o canal prioritário. A versão 3.5 deverá usar o Outlook Desktop local em modo somente leitura, preservando a integração WhatsApp como fallback até a validação do novo fluxo.

Implementação inicial: `outlook.py` consulta a Caixa de Entrada pelo perfil local, valida anexos pela assinatura `%PDF-`, evita duplicidades por SHA-256 e registra cada mensagem/anexo em `outlook_processados`.

### Ajuste de layout — área de acompanhamento

- Parte superior preservada conforme solicitado.
- Centralização e espaçamento aplicados somente à área de filtros, pendências e pagamentos quitados.
- Título `PENDÊNCIAS E ACOMPANHAMENTO` exibido em maiúsculas.

### Regra de responsabilidade após entrega das chaves

- A data da coluna `Dt. entr. Chave` passa a ser considerada na conciliação.
- A responsabilidade do proprietário começa no mês seguinte à entrega das chaves.
- O responsável calculado aparece no painel e nos relatórios, sem alterar a planilha original.

### Data de entrega no painel

- As listagens de pendências e pagamentos quitados agora exibem a data de entrega das chaves.
- A mesma informação foi incluída nas abas de controle e pendências do relatório exportado.

### Filtro por responsável

- Incluído filtro com as opções `Construtora` e `Proprietário`.
- Valores anteriores como `Cliente` são tratados como `Proprietário`, e `SPE` como `Construtora`.

### Perfis de empresas

- Incluído o perfil separado `Livus Barena` no painel.
- A Livus Barena começa com importação manual de PDFs, sem configuração de e-mail.
- Os caminhos, histórico e resultados de cada empresa ficam isolados; a Livus Oriente mantém sua automação do Outlook.

### Conciliação Livus Barena

- Configurada a planilha `Taxa Condominial - Livus Barena.xlsx` como controle.
- Configurada a `Relação Devedores - Livus Barena - 08.12.2026.xlsx` como fonte de entrega das chaves.
- O formato numérico das unidades do Barena é reconhecido e as responsabilidades são normalizadas para `Construtora` e `Proprietário`.

### Correção na troca de empresa

- Ao selecionar uma empresa, o painel passa a carregar os caminhos fixos do perfil escolhido.
- Caminhos antigos de outra empresa não são mais reaproveitados.
- A Livus Barena exibe o modo de importação manual, enquanto a automação do Outlook da Livus Oriente permanece preservada.

### Correção na consulta de boletos

- Corrigida a verificação de vencimento para usar a data do boleto, e não o caminho do arquivo PDF.
- Datas inválidas ou não reconhecidas deixam o item disponível para revisão sem derrubar o painel.

### Isolamento entre empresas

- Filtros, links e consultas mantêm explicitamente a empresa selecionada.
- Os perfis salvos são recarregados antes de cada consulta, evitando que uma configuração antiga seja reutilizada.
- Indicadores, notificações, decisões e históricos continuam vinculados à pasta de resultados de cada empresa.

### Exceções fora da planilha de controle

- O indicador de revisão considera somente as competências existentes na planilha principal.
- Boletos importados sem correspondência passaram a ter indicador e listagem próprios.
- As exceções ficam disponíveis para conferência sem inflar o total de competências a pagar.
- O relatório Excel também separa as exceções em uma aba própria e mantém os resumos baseados na planilha de controle.
- Boletos fora do controle agora preservam o valor do débito vinculado à unidade e à competência.
- Os valores das exceções aparecem na gestão, na aba própria e no resumo mensal dos relatórios.

### Filtro de situação

- Removido `Pago confirmado` do filtro, pois a situação exibida ao usuário é `Quitado`.
- Renomeado `Revisar` para `Revisar/A pagar`.
- Incluído o filtro `Boletos fora do controle` para localizar as exceções importadas.

### Regra de responsabilidade por entrega das chaves

- A data de entrega passa a prevalecer sobre o responsável informado na planilha.
- Competências anteriores à entrega ficam como responsabilidade da `Construtora`.
- A partir do mês seguinte à entrega, a responsabilidade passa para o `Proprietário`.
- Corrigida a leitura da coluna `Dt. entr. Chave` do Livus Oriente para voltar a exibir as datas na listagem.

### Organização da tela principal

- Empresa e ano permanecem visíveis para a operação diária.
- Caminhos de planilhas, resultados, recebimento e configurações do Outlook foram movidos para seções avançadas recolhidas.
- A Livus Barena continua exibindo apenas sua configuração de importação manual.
- Os botões de atualização, salvamento, backup, central de recebimento e exportação ficam fora das configurações avançadas.
- As seções de Outlook e configurações avançadas foram movidas para o final da página.

### Resumo dos filtros

- Incluído somatório dinâmico dos valores conforme os filtros aplicados.
- O resumo separa Construtora, Proprietários, quitados, valores a pagar e exceções.
- Incluído detalhamento mensal dos valores filtrados.
- Reduzido o espaçamento e a altura do cabeçalho da tabela de pendências para facilitar a visualização.

### Interface

- Removidos o ícone do sino e o painel de notificações da tela principal.
- O histórico interno de decisões e importações foi preservado.
- Invertida a identificação visual entre azul-marinho e dourado, com contraste ajustado para textos, botões e tabelas.
