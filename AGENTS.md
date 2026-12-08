# AGENTS.md — Gestão Condominial

## Escopo

Aplicativo Windows para recebimento, identificação, organização e conciliação de boletos de taxas condominiais do empreendimento Livus Oriente. O sistema não pode realizar pagamentos nem enviar mensagens automaticamente.

## Regras permanentes

- Preservar `Historico.sqlite`, os PDFs originais, a planilha original e os relatórios existentes.
- Nunca sobrescrever ou excluir informação financeira sem registro de auditoria.
- Usar SHA-256 para prevenir duplicidades e manter a origem do documento.
- Manter compatibilidade com Windows e com o fluxo atual de Tkinter, Playwright/Chromium, PyMuPDF, Openpyxl e SQLite.
- Testar em cópia dos documentos e da planilha antes de processar dados reais.
- Não publicar PDFs, planilhas, banco SQLite, credenciais, `Perfil_WhatsApp` ou `.venv` no Git.
- Não enviar mensagens pelo WhatsApp e não automatizar pagamentos.
- Toda alteração funcional deve ser registrada no `CHANGELOG.md` e versionada no Git.

## Fluxo de dados atual

1. `whatsapp.py` captura downloads do WhatsApp Web em modo supervisionado.
2. `recebimento.py` registra origem e metadados no SQLite.
3. `legado.py` extrai texto dos PDFs, identifica unidade/competência/valor e gera a conciliação Excel.
4. `app.py` consolida boletos, decisões, auditoria e notificações.
5. `web_app.py` disponibiliza o painel web local; `app.py` continua oferecendo o modo Tkinter.

## Prioridade da versão 3.5

Substituir o WhatsApp como canal prioritário pelo Outlook Desktop local, em modo somente leitura. Ler mensagens da Caixa de Entrada, localizar anexos PDF, validar assinatura `%PDF-`, persistir arquivos, associar mensagem-documento-unidade e prevenir duplicidades. Manter WhatsApp apenas como fallback até a validação do novo fluxo. Não enviar, excluir, mover ou marcar e-mails automaticamente.

## Validação obrigatória

- Executar testes automatizados de normalização de unidade, assinatura PDF, duplicidade, extração de competência/valor, conciliação e auditoria.
- Validar o fluxo em cópia dos dados reais de outubro/novembro de 2026.
- Confirmar que a planilha original não foi alterada.
- Confirmar que o banco e os PDFs continuam recuperáveis após falha ou encerramento do navegador.
