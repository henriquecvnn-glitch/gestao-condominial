"""Local, supervised WhatsApp Web download. No sending or credential capture."""
import argparse, hashlib, re, tempfile, shutil, time
from pathlib import Path
from recebimento import registrar, digest

def safe_name(name):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', Path(name).name).strip(' .') or 'boleto.pdf'

def store(source, name, folder):
    source, folder = Path(source), Path(folder)
    with source.open('rb') as f:
        if f.read(5) != b'%PDF-': raise ValueError('Arquivo não é PDF')
    digest=hashlib.sha256(source.read_bytes()).hexdigest()
    for p in folder.glob('*.pdf'):
        if hashlib.sha256(p.read_bytes()).hexdigest()==digest: return None
    target=folder/safe_name(name)
    if target.suffix.lower()!='.pdf': target=target.with_suffix('.pdf')
    if target.exists(): target=target.with_name(target.stem+'_'+digest[:12]+'.pdf')
    if target.exists(): raise ValueError('Colisão de nome')
    shutil.copy2(source,target); return target

def main():
    from playwright.sync_api import sync_playwright
    ap=argparse.ArgumentParser(); ap.add_argument('folder'); ap.add_argument('--out',required=True); ap.add_argument('--chat',default='CondoConta Atendimento'); a=ap.parse_args()
    folder=Path(a.folder).resolve()/'WhatsApp'; folder.mkdir(parents=True,exist_ok=True)
    profile=Path(__file__).resolve().parent/'Perfil_WhatsApp'
    with sync_playwright() as pw:
        ctx=pw.chromium.launch_persistent_context(str(profile),headless=False,accept_downloads=True)
        try:
            page=ctx.pages[0] if ctx.pages else ctx.new_page(); page.goto('https://web.whatsapp.com/')
            print('Leia o QR code se necessário. Abra a conversa:',a.chat)
            print('Role até o trecho desejado. Apenas mensagens carregadas serão analisadas.')
            while True:
                if input('ENTER para examinar o trecho atual; Q para sair: ').strip().lower()=='q': break
                main=page.locator('#main'); header=main.locator('header')
                def check_chat():
                    if header.count()!=1 or not header.get_by_text(a.chat,exact=True).count(): raise RuntimeError('Conversa não confirmada. Abra o contato correto.')
                try: check_chat()
                except Exception as e: print(e); continue
                rows=main.locator('[data-id], [data-testid="msg-container"], .message-in, .message-out')
                candidates=[]; seen=set()
                for row in rows.all():
                    try:
                        if not row.is_visible(): continue
                        if row.evaluate("el => !!el.closest('.message-out') || (el.closest('[data-id]')?.getAttribute('data-id') || '').startsWith('true_')"): continue
                        label=row.inner_text(timeout=1500)
                        hints=row.locator('[title], [aria-label], [data-icon]').evaluate_all("els => els.map(e => [e.title,e.getAttribute('aria-label'),e.getAttribute('data-icon')].join(' ')).join(' ')")
                        if not re.search(r'\.pdf\b|\bPDF\b|document|\bacordo\s*#',label+' '+hints,re.I): continue
                        ident=row.evaluate("el => el.closest('[data-id]')?.getAttribute('data-id') || ''") or label
                        if ident in seen: continue
                        seen.add(ident); candidates.append((row,label[:180]))
                    except Exception: continue
                print(f'{rows.count()} elementos de mensagem; {len(candidates)} possíveis documentos recebidos.')
                for i,(_,label) in enumerate(candidates,1): print(f' {i}.',label.replace('\n',' '))
                if not candidates:
                    print('Role a conversa até visualizar os cartões dos PDFs e tente novamente. Alternativa: baixe manualmente para',folder)
                    continue
                if input('Tentar baixar estes documentos? [s/N] ').lower().strip()!='s': continue
                # Capture downloads from any page in this browser context, including manual clicks.
                received=[]
                def capture(download):
                    try:
                        with tempfile.TemporaryDirectory() as tmp:
                            p=Path(tmp)/'document'; download.save_as(str(p))
                            saved=store(p,download.suggested_filename,folder)
                            actual=saved or next(x for x in folder.glob('*.pdf') if digest(x)==digest(p))
                            registrar(a.out,actual,'WhatsApp')
                        received.append(actual); print('Salvo / registrado:',actual,flush=True)
                    except Exception as e: print('Download não registrado:',e,flush=True)
                def attach(p): p.on('download',capture)
                for p in ctx.pages: attach(p)
                ctx.on('page',attach)
                try:
                    for row,label in candidates:
                        try:
                            check_chat(); row.scroll_into_view_if_needed(timeout=5000); row.hover(timeout=5000)
                            buttons=row.locator('[data-icon*="download" i], [aria-label*="download" i], [aria-label*="baixar" i], [title*="download" i], [title*="baixar" i], [aria-label*="descarregar" i]')
                            visible=[x for x in buttons.all() if x.is_visible()]
                            if not visible:
                                print('Use o botão real no navegador para:',label.replace('\n',' ')); continue
                            with page.expect_download(timeout=8000): visible[0].click(timeout=5000)
                        except Exception as e: print('Download automático não confirmado:',str(e)[:150])
                    print('Modo assistido: clique nos botões de download dos PDFs no WhatsApp. Somente nesta conversa. Volte ao terminal e pressione Q para concluir.',flush=True)
                    # Keep Playwright event loop pumping while console input waits in another thread.
                    import threading
                    done=threading.Event()
                    def wait_input():
                        while input('Q para concluir a captura: ').strip().lower()!='q': pass
                        done.set()
                    threading.Thread(target=wait_input,daemon=True).start()
                    while not done.is_set(): page.wait_for_timeout(250)
                    page.wait_for_timeout(1500)
                finally:
                    ctx.remove_listener('page',attach)
                    for p in ctx.pages: p.remove_listener('download',capture)
                print(f'{len(received)} downloads registrados nesta sessão. Pasta: {folder}')
                print('Use Importar boletos no aplicativo somente após confirmar os arquivos.')
        finally: ctx.close()
if __name__=='__main__': main()
