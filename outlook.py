"""Leitura somente leitura da Caixa de Entrada pelo Outlook Desktop."""
import datetime
import hashlib
import re
import sqlite3
import tempfile
from pathlib import Path


def safe_name(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', Path(str(name)).name).strip(' .')
    return name or 'boleto.pdf'


def is_pdf(path):
    with Path(path).open('rb') as stream:
        return stream.read(5) == b'%PDF-'


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _db(out):
    out = Path(out); out.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(out / 'Historico.sqlite')
    c.execute('''CREATE TABLE IF NOT EXISTS outlook_processados(
        id TEXT PRIMARY KEY, data TEXT, remetente TEXT, assunto TEXT,
        anexo TEXT, arquivo TEXT, status TEXT)''')
    return c


def _find_child(parent, name):
    wanted = name.strip().casefold()
    for index in range(1, parent.Folders.Count + 1):
        child = parent.Folders.Item(index)
        if str(child.Name).strip().casefold() == wanted:
            return child
    return None


def _find_path(parent, parts):
    if not parts:
        return parent
    direct = _find_child(parent, parts[0])
    if direct is not None:
        result = _find_path(direct, parts[1:])
        if result is not None:
            return result
    for index in range(1, parent.Folders.Count + 1):
        child = parent.Folders.Item(index)
        if direct is not None and child.Name == direct.Name:
            continue
        result = _find_path(child, parts)
        if result is not None:
            return result
    return None


def _outlook_folder(namespace, folder_path):
    current = namespace.GetDefaultFolder(6)  # Caixa de Entrada
    sections = [p.strip() for p in re.split(r'\s*>\s*', folder_path or '') if p.strip()]
    if sections and sections[0].casefold() in ('caixa de entrada', 'inbox'):
        sections = sections[1:]
    # Primeiro preserva barras: "OBRAS/ EMPRESAS" pode ser o nome literal.
    found = _find_path(current, sections)
    if found is not None:
        return found
    # Fallback para ambientes em que a barra representa níveis de subpastas.
    parts = []
    for section in sections:
        parts.extend(p.strip() for p in re.split(r'[/\\]', section) if p.strip())
    found = _find_path(current, parts)
    if found is None:
        raise RuntimeError(f'Pasta do Outlook não encontrada: {folder_path}')
    return found


def ler_caixa(folder, out, termo='CondoConta', limite=100, pasta_outlook='Caixa de entrada > OBRAS/ EMPRESAS > 18 - LIVUS ORIENTE > - CONDOMINIO > - BOLETOS'):
    """Executa a leitura no contexto COM da thread HTTP."""
    try:
        import pythoncom
    except ImportError as exc:
        raise RuntimeError('Instale pywin32 para usar a integração com o Outlook.') from exc
    pythoncom.CoInitialize()
    try:
        return _ler_caixa(folder, out, termo, limite, pasta_outlook)
    finally:
        pythoncom.CoUninitialize()


def _ler_caixa(folder, out, termo='CondoConta', limite=100, pasta_outlook='Caixa de entrada > OBRAS/ EMPRESAS > 18 - LIVUS ORIENTE > - CONDOMINIO > - BOLETOS'):
    """Baixa anexos PDF via perfil local do Outlook, sem alterar os e-mails."""
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError('Instale pywin32 para usar a integração com o Outlook.') from exc
    folder = Path(folder) / 'Outlook'; folder.mkdir(parents=True, exist_ok=True)
    c = _db(out); baixados = 0; ignorados = 0; erros = []; examinados = 0; correspondentes = 0; anexos = 0
    try:
        outlook = win32com.client.Dispatch('Outlook.Application')
        namespace = outlook.GetNamespace('MAPI')
        inbox = _outlook_folder(namespace, pasta_outlook)
        items = inbox.Items; items.Sort('[ReceivedTime]', True)
        for index in range(1, min(items.Count, limite) + 1):
            try:
                mail = items.Item(index)
                if getattr(mail, 'Class', None) != 43: continue
                examinados += 1
                sender = str(getattr(mail, 'SenderEmailAddress', '') or '')
                sender_name = str(getattr(mail, 'SenderName', '') or '')
                subject = str(getattr(mail, 'Subject', '') or '')
                body_preview = str(getattr(mail, 'Body', '') or '')[:2000]
                if termo and termo.lower() not in f'{sender} {sender_name} {subject} {body_preview}'.lower(): continue
                correspondentes += 1
                entry_id = str(getattr(mail, 'EntryID', '') or '')
                for attachment_index in range(1, mail.Attachments.Count + 1):
                    attachment = mail.Attachments.Item(attachment_index)
                    original_name = safe_name(getattr(attachment, 'FileName', '') or 'boleto.pdf')
                    anexos += 1
                    key = f'{entry_id}:{attachment_index}:{original_name}'
                    if c.execute('SELECT 1 FROM outlook_processados WHERE id=?', (key,)).fetchone(): ignorados += 1; continue
                    with tempfile.TemporaryDirectory() as temporary:
                        temporary_path = Path(temporary) / 'anexo'; attachment.SaveAsFile(str(temporary_path))
                        if not is_pdf(temporary_path):
                            status = 'Ignorado: não é PDF'; saved = ''; ignorados += 1
                        else:
                            file_digest = digest(temporary_path)
                            duplicate = next((p for p in folder.glob('*.pdf') if digest(p) == file_digest), None)
                            if duplicate: status = 'Duplicado por SHA-256'; saved = str(duplicate.resolve()); ignorados += 1
                            else:
                                name = original_name if original_name.lower().endswith('.pdf') else original_name + '.pdf'
                                target = folder / name
                                if target.exists(): target = target.with_name(f'{target.stem}_{file_digest[:12]}.pdf')
                                target.write_bytes(temporary_path.read_bytes()); saved = str(target.resolve()); status = 'Baixado'; baixados += 1
                        c.execute('INSERT OR IGNORE INTO outlook_processados VALUES(?,?,?,?,?,?,?)', (key, datetime.datetime.now().isoformat(timespec='seconds'), sender, subject, original_name, saved, status)); c.commit()
            except Exception as exc: erros.append(f'Mensagem {index}: {exc}')
    finally: c.close()
    return {'baixados': baixados, 'ignorados': ignorados, 'erros': erros, 'pasta': str(folder), 'examinados': examinados, 'correspondentes': correspondentes, 'anexos': anexos}
