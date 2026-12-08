# Gestão Condominial

Aplicativo local para receber, identificar e conciliar boletos condominiais do Livus Oriente. O projeto preserva o fluxo Windows existente e possui uma interface web local para consulta e operação supervisionada.

## Estado atual da auditoria

O código disponível nesta pasta contém a integração assistida com WhatsApp Web e o mecanismo de captura por eventos de download do Playwright. A pasta não contém uma implementação identificada separadamente como V3.4, nem PDFs de teste em `Recebidos`; portanto, a correção definitiva do download ainda não foi validada em condições reais.

## Requisitos

- Windows 10/11.
- Python 3.12 ou superior compatível com as dependências do projeto.
- Chromium instalado pelo Playwright.
- Planilha de controle com a aba `Taxa condominial`.
- Acesso autorizado ao WhatsApp Web, quando a captura assistida for usada.

## Instalação e execução

O modo desktop pode ser iniciado por `Iniciar.bat`. Ele cria o ambiente virtual e instala as dependências atuais (`pymupdf`, `openpyxl` e `playwright`), além do Chromium.

O modo web pode ser iniciado por `IniciarWeb.bat` depois que o ambiente já estiver instalado. Ele abre `http://127.0.0.1:8765`. Para outras pessoas na mesma rede privada, use o endereço IP exibido no terminal, na porta `8765`. O servidor não possui autenticação e não deve ser publicado diretamente na internet.

## Fluxo recomendado

1. Faça backup da pasta de resultados e do banco histórico.
2. Abra o WhatsApp Web pelo botão do aplicativo e confirme a conversa `CondoConta Atendimento`.
3. Baixe os documentos de modo supervisionado; confirme no terminal as mensagens `Salvo / registrado`.
4. Coloque PDFs manuais em `Recebidos/Manual` e arquivos antigos na raiz somente quando a origem estiver documentada.
5. Importe e concilie usando uma cópia da planilha original.
6. Revise alertas, registre decisões com evidência e exporte os relatórios.

## Dados e segurança

O banco `Historico.sqlite`, PDFs, planilhas, `Resultados/`, `.venv/` e `Perfil_WhatsApp/` são dados locais e estão excluídos pelo `.gitignore`. Não compartilhe o perfil do WhatsApp nem exponha a interface web fora da rede autorizada.

## Desenvolvimento

Leia `AGENTS.md` antes de alterar o projeto. A auditoria e o plano da versão 3.5 estão registrados no `CHANGELOG.md`. A prioridade é corrigir a captura e a persistência dos PDFs antes de ampliar a interface.
