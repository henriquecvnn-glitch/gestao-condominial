from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse
from pathlib import Path
import html
import json
import mimetypes
import os
import re
import socket
import threading
import webbrowser

from app import painel, importar, decidir, exportar, notificacoes, criar_backup
from outlook import ler_caixa


BASE = Path(__file__).resolve().parent
VERSION = "3.5.0-beta.1"
CONFIG_PATH = BASE / "config.json"
CONFIG_PADRAO = {
    "control": "",
    "recebidos": str(BASE / "Recebidos"),
    "resultados": str(BASE / "Resultados"),
    "ano": "2026",
    "pasta_outlook": "Caixa de entrada > OBRAS/ EMPRESAS > 18 - LIVUS ORIENTE > - CONDOMINIO > - BOLETOS",
    "termo_outlook": "CondoConta",
}
EMPRESAS_PADRAO = {
    "livus-oriente": {"nome": "Livus Oriente", "outlook": True},
    "livus-barena": {"nome": "Livus Barena", "outlook": False, "control": "", "status": "", "recebidos": str(BASE / "Recebidos" / "Livus Barena"), "resultados": str(BASE / "Resultados" / "Livus Barena"), "ano": "2026"},
}

def carregar_config():
    config = CONFIG_PADRAO.copy()
    try:
        with CONFIG_PATH.open(encoding="utf-8") as f:
            config.update(json.load(f))
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    empresas = {key: value.copy() for key, value in EMPRESAS_PADRAO.items()}
    empresas["livus-oriente"].update({key: config[key] for key in ("control", "recebidos", "resultados", "ano", "pasta_outlook", "termo_outlook") if key in config})
    for key, value in config.get("empresas", {}).items():
        if key in empresas and isinstance(value, dict):
            empresas[key].update(value)
    config["empresas"] = empresas
    return config

def salvar_config(config):
    with CONFIG_PATH.open("w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)

CONFIG = carregar_config()
DEFAULT_CONTROL = CONFIG["control"]
DEFAULT_RECEBIDOS = Path(CONFIG["recebidos"])
DEFAULT_RESULTADOS = Path(CONFIG["resultados"])
DEFAULT_RECEBIDOS.mkdir(exist_ok=True)

def perfil_empresa(slug):
    return CONFIG.get("empresas", EMPRESAS_PADRAO).get(slug, CONFIG["empresas"]["livus-oriente"])


def esc(value):
    return html.escape("" if value is None else str(value))


VISUAL_THEME = '''<style>
:root { --primary:#c9a55a; --accent:#0b2233; --ink:#0b2233; }
header { background:linear-gradient(120deg,#c9a55a,#e2c477)!important; color:#0b2233!important; }
header span { color:#0b2233; }
button,.button { color:#0b2233; }
th { background:#c9a55a!important; color:#0b2233!important; }
.tag { color:#0b2233; }
.lower-panel thead tr { height:38px!important; }
.lower-panel thead th { height:38px!important; max-height:38px!important; padding:4px 6px!important; line-height:1.1!important; vertical-align:middle!important; }
.lower-panel th,.lower-panel td { padding:4px 5px!important; line-height:1.1!important; }
.lower-panel td form { gap:2px!important; }
.lower-panel td input,.lower-panel td select { padding:5px!important; }
</style>'''

def layout(content, message="", company_name="Livus Oriente"):
    return f'''<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gestão Condominial</title>{VISUAL_THEME}<style>
:root{{--bg:#f7f8fa;--card:#fff;--ink:#102333;--muted:#637381;--primary:#0b2233;--accent:#c9a55a;--line:#d9e0e6;--warn:#f6ecd6;--ok:#edf5ef}}
*{{box-sizing:border-box}}body{{margin:0;background:var(--bg);color:var(--ink);font:14px Segoe UI,Arial,sans-serif}}header{{background:linear-gradient(120deg,#0b2233,#17394c);color:white;padding:24px 4vw;display:flex;justify-content:space-between;align-items:center;border-bottom:4px solid var(--accent)}}h1{{margin:0;font-size:25px}}header span{{opacity:.8}}main{{width:92vw;max-width:1500px;margin:22px auto}}.card{{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:18px;box-shadow:0 5px 18px #0b22330d;margin-bottom:18px}}.grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}}.metrics{{display:grid;grid-template-columns:repeat(5,1fr);gap:12px}}.metric{{padding:16px;border-radius:10px;background:#fbfbfa;border:1px solid var(--line)}}.metric b{{display:block;font-size:24px;color:var(--primary)}}label{{display:block;font-weight:600;margin-bottom:5px;color:var(--muted)}}input,select{{width:100%;padding:10px;border:1px solid #cfd7de;border-radius:8px;background:white}}button,.button{{border:0;border-radius:8px;padding:10px 14px;background:var(--primary);color:#fff;font-weight:600;cursor:pointer;text-decoration:none;display:inline-block}}button.secondary,.button.secondary{{background:#efe4c7;color:var(--primary)}}.actions{{display:flex;gap:9px;flex-wrap:wrap;align-items:end;margin-top:14px}}.message{{padding:12px;border-radius:8px;background:var(--ok);margin-bottom:14px}}.error{{background:#ffe8e8;color:#9b1c1c}}.table-wrap{{overflow:auto;border:1px solid var(--line);border-radius:10px}}table{{border-collapse:collapse;width:100%;min-width:1000px}}th,td{{padding:9px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}}th{{background:var(--primary);color:white;position:sticky;top:0}}tr:hover td{{background:#fbfaf6}}.tag{{display:inline-block;padding:4px 7px;border-radius:20px;background:#f2ead8;font-size:12px}}.alert{{background:var(--warn)}}.small{{color:var(--muted);font-size:12px}}.lower-panel h3{{text-align:center;margin:4px 0 14px}}.lower-panel .actions{{justify-content:center}}.lower-panel table{{table-layout:fixed}}.lower-panel th,.lower-panel td{{padding:10px 8px;text-align:center;vertical-align:middle;overflow-wrap:anywhere}}.lower-panel th:nth-child(1){{width:8%}}.lower-panel th:nth-child(2){{width:10%}}.lower-panel th:nth-child(3){{width:10%}}.lower-panel th:nth-child(4){{width:12%}}.lower-panel th:nth-child(5){{width:8%}}.lower-panel th:nth-child(6){{width:10%}}.lower-panel th:nth-child(7){{width:10%}}.lower-panel th:nth-child(8){{width:15%}}.lower-panel th:nth-child(9){{width:17%}}.lower-panel td form{{display:flex;flex-direction:column;gap:6px;align-items:stretch;max-width:220px;margin:0 auto}}.lower-panel td form button{{align-self:center}}@media(max-width:1100px){{.metrics{{grid-template-columns:repeat(3,1fr)}}}}@media(max-width:900px){{.grid,.metrics{{grid-template-columns:repeat(2,1fr)}}}}@media(max-width:600px){{.grid,.metrics{{grid-template-columns:1fr}}header{{display:block}}}}
<style>.lower-panel thead tr{{height:1px!important}}.lower-panel thead th{{height:1px!important;max-height:42px;padding:7px 8px!important;line-height:1.15;white-space:normal;overflow:hidden;text-transform:uppercase}}.lower-panel th,.lower-panel td{{padding:5px 6px!important;line-height:1.15}}.lower-panel td form{{gap:3px!important}}.lower-panel td input,.lower-panel td select{{padding:6px!important}}</style></head><body><header><div><h1>Gestão Condominial</h1><span>{esc(company_name)} · painel web local</span></div><div><span>v{VERSION}</span></div></header><main>{message}{content}</main></body></html>'''


def form_value(data, key, default=""):
    value = data.get(key, [default])[0].strip()
    # Caminhos copiados do Explorer/PowerShell podem vir entre aspas.
    return value.strip('"')


def page(query=None, message=""):
    global CONFIG
    CONFIG = carregar_config()
    query = query or {}
    empresa_param = form_value(query, "empresa")
    empresa = empresa_param
    if not empresa:
        query_out = form_value(query, "out")
        query_control = form_value(query, "control")
        empresa = next((key for key, value in CONFIG["empresas"].items() if value.get("resultados") == query_out or (query_control and value.get("control") == query_control)), "livus-oriente")
    perfil = perfil_empresa(empresa)
    control_query = form_value(query, "control")
    out_query = form_value(query, "out")
    other_profiles = [value for key,value in CONFIG["empresas"].items() if key != empresa]
    if empresa_param and any(control_query and control_query == value.get("control") for value in other_profiles): control_query = ""
    if empresa_param and any(out_query and out_query == value.get("resultados") for value in other_profiles): out_query = ""
    control = control_query or perfil.get("control", "")
    out = out_query or perfil.get("resultados", str(DEFAULT_RESULTADOS))
    year = form_value(query, "year", perfil.get("ano", CONFIG["ano"]))
    search = form_value(query, "q")
    unit_filter = form_value(query, "unidade")
    month_filter = form_value(query, "competencia")
    status_filter = form_value(query, "situacao")
    responsibility_filter = form_value(query, "responsavel")
    rows = []
    bills = []
    error = ""
    if control:
        try:
            if not Path(control).is_file():
                raise ValueError(f'Planilha não encontrada: {control}')
            rows, bills = painel(control, out, int(year), perfil.get("status"))
        except Exception as exc:
            error = str(exc)
    units = sorted({r[0] for r in rows})
    competencies = sorted({r[1] for r in rows})
    raw_statuses = {r[3] for r in rows} | {"Quitado"}
    statuses = []
    for status in sorted(raw_statuses):
        if status == "Pago confirmado":
            continue
        statuses.append("Revisar/A pagar" if status == "Revisar" else status)
    if any('Competência fora da planilha de controle' in r[7] for r in rows):
        statuses.append("Boletos fora do controle")
    if unit_filter:
        rows = [r for r in rows if r[0] == unit_filter]
    if month_filter:
        rows = [r for r in rows if r[1] == month_filter]
    if status_filter:
        if status_filter == "Quitado":
            rows = [r for r in rows if r[7] == "Quitado"]
        elif status_filter == "Revisar/A pagar":
            rows = [r for r in rows if r[3] == "Revisar" and 'Competência fora da planilha de controle' not in r[7]]
        elif status_filter == "Boletos fora do controle":
            rows = [r for r in rows if 'Competência fora da planilha de controle' in r[7]]
        else:
            rows = [r for r in rows if r[3] == status_filter]
    if responsibility_filter:
        rows = [r for r in rows if r[5] == responsibility_filter]
    if search:
        needle = search.lower()
        rows = [r for r in rows if needle in " ".join(map(str, r)).lower()]
    exceptions = [r for r in rows if 'Competência fora da planilha de controle' in r[7]]
    base_rows = [r for r in rows if r not in exceptions]
    total = len(base_rows)
    paid = sum(r[3] == "Pago confirmado" for r in base_rows)
    paid_value = sum(r[2] or 0 for r in base_rows if r[3] == "Pago confirmado")
    alerts = sum(bool(r[7]) and r[7] != "Quitado" for r in base_rows)
    no_bill = sum(r[4] == 0 and r[3] not in ("Pago confirmado", "Não devido") for r in base_rows)
    review = sum(r[3] == "Revisar" or (bool(r[7]) and r[7] != "Quitado") for r in base_rows)
    review_value = sum(r[2] or 0 for r in base_rows if r[3] == "Revisar")
    notice = message or (f'<div class="message error">{esc(error)}</div>' if error else '')
    alerts_html = ''
    if out:
        notifications = notificacoes(out, 5)
        if notifications:
            alerts_html = '<div class="card" id="notificacoes"><h3>🔔 Notificações recentes</h3>' + ''.join(f'<p><span class="tag">{esc(r[1])}</span> {esc(r[2])} <span class="small">{esc(r[3])}</span></p>' for r in notifications) + '</div>'
    outlook_form = f'''<div class="card"><form method="post" action="/outlook"><div class="grid"><div style="grid-column:span 2"><label>Pasta do Outlook</label><input name="pasta_outlook" value="{esc(perfil.get("pasta_outlook", CONFIG["pasta_outlook"]))}"></div><div><label>Termo no remetente/assunto</label><input name="termo" value="{esc(perfil.get("termo_outlook", CONFIG["termo_outlook"]))}"></div><input type="hidden" name="empresa" value="{esc(empresa)}"><input type="hidden" name="folder" value="{esc(perfil.get("recebidos", DEFAULT_RECEBIDOS))}"><input type="hidden" name="out" value="{esc(out)}"><input type="hidden" name="control" value="{esc(control)}"><input type="hidden" name="year" value="{esc(year)}"></div><div class="actions"><button>🔎 Ler Outlook e baixar PDFs</button><span class="small">Somente leitura; os anexos vão para Recebidos/Outlook.</span></div></form></div>''' if perfil.get("outlook") else f'''<div class="card"><b>{esc(perfil["nome"])}</b><p class="small">Importação por e-mail ainda não configurada. Coloque os PDFs na pasta manual da empresa e use “Importar e conciliar PDFs”.</p></div>'''
    active_rows = [r for r in base_rows if r[3] != 'Pago confirmado']
    paid_rows = [r for r in base_rows if r[3] == 'Pago confirmado']
    def row_html(r, index=None):
        if index is None:
            decision_cell = '<span class="tag">Quitado</span>'
        else:
            options = ''.join(f'<option {"selected" if value == r[3] else ""}>{value}</option>' for value in ("Pago confirmado", "Não devido", "Em aberto confirmado", "Revisar", "Boleto recebido"))
            decision_cell = f'<input type="hidden" name="unidade_{index}" value="{esc(r[0])}"><input type="hidden" name="competencia_{index}" value="{esc(r[1])}"><select name="status_{index}">{options}</select><input name="nota_{index}" placeholder="evidência / justificativa">'
        return (
        f'<tr class="{"alert" if r[7] else ""}"><td><b>{esc(r[0])}</b></td><td>{esc(r[1])}</td>'
        f'<td>{"R$ %.2f" % r[2] if r[2] is not None else "—"}</td><td><span class="tag">{esc(r[3])}</span></td>'
        f'<td>{r[4]}</td><td>{esc(r[5])}</td><td>{esc(r[6])}</td><td>{esc(r[7]) or "—"}</td><td>{esc(r[10]) or "—"}</td>'
        f'<td>{decision_cell}</td></tr>'
        )
    table_rows = ''.join(row_html(r, i) for i, r in enumerate(active_rows))
    paid_table_rows = ''.join(row_html(r) for r in paid_rows)
    filter_options = lambda values, selected: ''.join(f'<option value="{esc(v)}" {"selected" if v == selected else ""}>{esc(v)}</option>' for v in values)
    responsibilities = ("Construtora", "Proprietário")
    exception_rows = ''.join(f'<tr><td><b>{esc(r[0])}</b></td><td>{esc(r[1])}</td><td>R$ {r[2]:,.2f}</td><td>{r[4]}</td><td>{esc(r[7]) or "Sem correspondência na planilha"}</td><td>{esc(r[10]) or "—"}</td></tr>' for r in exceptions)
    exceptions_html = f'''<div class="card"><h3>BOLETOS IMPORTADOS FORA DO CONTROLE</h3><p class="small">Estes boletos foram importados, vinculados à unidade e competência identificadas, mas não possuem correspondência na planilha de controle.</p><div class="table-wrap"><table><thead><tr><th>Unidade</th><th>Competência</th><th>Valor do débito</th><th>Acordos</th><th>Motivo</th><th>Entrega das chaves</th></tr></thead><tbody>{exception_rows or '<tr><td colspan="6" class="small">Nenhuma exceção encontrada.</td></tr>'}</tbody></table></div></div>'''
    filtered_rows = base_rows + exceptions
    value_total = sum(r[2] or 0 for r in filtered_rows)
    value_constructor = sum(r[2] or 0 for r in filtered_rows if r[5] == 'Construtora')
    value_owner = sum(r[2] or 0 for r in filtered_rows if r[5] == 'Proprietário')
    value_paid = sum(r[2] or 0 for r in base_rows if r[3] == 'Pago confirmado')
    value_review = sum(r[2] or 0 for r in base_rows if r[3] == 'Revisar')
    monthly_totals = {}
    for row in filtered_rows:
        item = monthly_totals.setdefault(row[1], [0, 0, 0])
        item[0] += row[2] or 0
        item[1] += row[2] or 0 if row[5] == 'Construtora' else 0
        item[2] += row[2] or 0 if row[5] == 'Proprietário' else 0
    monthly_summary = ''.join(f'<tr><td>{esc(month)}</td><td>R$ {values[0]:,.2f}</td><td>R$ {values[1]:,.2f}</td><td>R$ {values[2]:,.2f}</td></tr>' for month, values in sorted(monthly_totals.items()))
    summary_html = f'''<div class="card filter-summary"><h3>RESUMO DOS FILTROS</h3><div class="metrics"><div class="metric"><span>Valor total filtrado</span><b>R$ {value_total:,.2f}</b></div><div class="metric"><span>Responsabilidade da Construtora</span><b>R$ {value_constructor:,.2f}</b></div><div class="metric"><span>Responsabilidade dos Proprietários</span><b>R$ {value_owner:,.2f}</b></div><div class="metric"><span>Total quitado</span><b>R$ {value_paid:,.2f}</b></div><div class="metric"><span>Total a pagar / revisar</span><b>R$ {value_review:,.2f}</b></div><div class="metric"><span>Fora do controle</span><b>R$ {sum(r[2] or 0 for r in exceptions):,.2f}</b></div></div><div class="table-wrap"><table><thead><tr><th>Competência</th><th>Total</th><th>Construtora</th><th>Proprietários</th></tr></thead><tbody>{monthly_summary or '<tr><td colspan="4" class="small">Nenhum valor para os filtros selecionados.</td></tr>'}</tbody></table></div></div>'''
    content = f'''<div class="card"><form method="get"><div class="grid"><div><label>Empresa</label><select name="empresa" onchange="this.form.submit()">{''.join(f'<option value="{esc(key)}" {"selected" if key == empresa else ""}>{esc(value["nome"])}</option>' for key,value in CONFIG["empresas"].items())}</select></div><div style="grid-column:span 2"><label>Planilha de controle (.xlsx)</label><input name="control" value="{esc(control)}" placeholder="C:\\...\\controle.xlsx"></div><div><label>Pasta de resultados</label><input name="out" value="{esc(out)}"></div><div><label>Ano</label><input name="year" type="number" value="{esc(year)}"></div></div><div class="actions"><button>Atualizar painel</button><button formaction="/configurar" formmethod="post">Salvar caminhos fixos</button><a class="button secondary" href="/backup?empresa={esc(empresa)}&out={esc(out)}">Criar backup agora</a><a class="button secondary" href="/recebimentos?empresa={esc(empresa)}&out={esc(out)}">Central de recebimento</a><a class="button secondary" href="/exportar?empresa={esc(empresa)}&control={esc(control)}&out={esc(out)}&year={esc(year)}">Exportar relatório completo</a></div></form><hr><form method="post" action="/importar"><div class="grid"><div style="grid-column:span 2"><label>Planilha para esta importação (.xlsx)</label><input name="control" value="{esc(control)}" placeholder="C:\\...\\controle.xlsx" required></div><div style="grid-column:span 2"><label>Importar PDFs da pasta</label><input name="folder" value="{esc(perfil.get("recebidos", DEFAULT_RECEBIDOS))}" required></div><input type="hidden" name="empresa" value="{esc(empresa)}"><input type="hidden" name="out" value="{esc(out)}"><input type="hidden" name="year" value="{esc(year)}"></div><div class="actions"><button>Importar e conciliar PDFs</button><span class="small">Os PDFs são preservados; o resultado vai para a pasta de histórico.</span></div></form></div>
<div class="metrics"><div class="metric"><span>Competências</span><b>{total}</b></div><div class="metric"><span>Pagamentos confirmados</span><b>{paid}</b><small>Total quitado: R$ {paid_value:,.2f}</small></div><div class="metric"><span>Com alertas</span><b>{alerts}</b></div><div class="metric"><span>Sem boleto a verificar</span><b>{no_bill}</b></div><div class="metric"><span>Itens para revisar / a pagar</span><b>{review}</b><small>Total a pagar: R$ {review_value:,.2f}</small></div><div class="metric"><span>Boletos importados fora do controle</span><b>{len(exceptions)}</b></div></div>
<div class="lower-panel"><div class="card"><form method="get"><input type="hidden" name="empresa" value="{esc(empresa)}"><input type="hidden" name="control" value="{esc(control)}"><input type="hidden" name="out" value="{esc(out)}"><input type="hidden" name="year" value="{esc(year)}"><div class="grid"><div><label>Unidade</label><select name="unidade"><option value="">Todas</option>{filter_options(units, unit_filter)}</select></div><div><label>Competência / mês</label><select name="competencia"><option value="">Todas</option>{filter_options(competencies, month_filter)}</select></div><div><label>Situação</label><select name="situacao"><option value="">Todas</option>{filter_options(statuses, status_filter)}</select></div><div><label>Responsável</label><select name="responsavel"><option value="">Todos</option>{filter_options(responsibilities, responsibility_filter)}</select></div><div><label>Busca livre</label><input name="q" value="{esc(search)}" placeholder="Unidade, mês ou alerta"></div></div><div class="actions"><button>Filtrar</button><a class="button secondary" href="/?empresa={esc(empresa)}&control={esc(control)}&out={esc(out)}&year={esc(year)}">Limpar filtros</a></div></form></div>
<div class="card"><h3>PENDÊNCIAS E ACOMPANHAMENTO</h3><p class="small">Regra aplicada: a responsabilidade do proprietário começa no mês seguinte à entrega das chaves.</p><form method="post" action="/decidir_lote"><input type="hidden" name="control" value="{esc(control)}"><input type="hidden" name="out" value="{esc(out)}"><input type="hidden" name="year" value="{esc(year)}"><input type="hidden" name="total" value="{len(active_rows)}"><div class="table-wrap"><table><thead><tr><th>Unidade</th><th>Competência</th><th>Valor controle</th><th>Situação</th><th>Acordos</th><th>Responsável</th><th>Pago origem</th><th>Alertas</th><th>Entrega das chaves</th><th>Registrar decisão</th></tr></thead><tbody>{table_rows or '<tr><td colspan="10" class="small">Nenhuma pendência para os filtros selecionados.</td></tr>'}</tbody></table></div><div class="actions"><button type="submit">Salvar alterações</button><span class="small">Preencha somente as unidades que deseja alterar. Linhas sem justificativa serão ignoradas.</span></div></form></div>
<div class="card"><h3>PAGAMENTOS QUITADOS</h3><div class="table-wrap"><table><thead><tr><th>Unidade</th><th>Competência</th><th>Valor controle</th><th>Situação</th><th>Acordos</th><th>Responsável</th><th>Pago origem</th><th>Alertas</th><th>Entrega das chaves</th><th>Registro</th></tr></thead><tbody>{paid_table_rows or '<tr><td colspan="10" class="small">Nenhum pagamento confirmado para os filtros selecionados.</td></tr>'}</tbody></table></div></div>{exceptions_html}</div>'''
    config_card, dashboard_content = content.split('\n<div class="metrics">', 1)
    dashboard_content = dashboard_content.replace('\n<div class="lower-panel">', '\n' + summary_html + '\n<div class="lower-panel">', 1)
    company_options = ''.join(f'<option value="{esc(key)}" {"selected" if key == empresa else ""}>{esc(value["nome"])}</option>' for key, value in CONFIG["empresas"].items())
    config_card = re.sub(r'<div class="actions"><button>Atualizar painel</button><button formaction="/configurar".*?</div>', '', config_card, count=1, flags=re.S)
    quick_config = f'''<div class="card quick-config"><form method="get"><div class="grid"><div><label>Empresa</label><select name="empresa" onchange="this.form.submit()">{company_options}</select></div><div><label>Ano</label><input name="year" type="number" value="{esc(year)}"></div><input type="hidden" name="control" value="{esc(control)}"><input type="hidden" name="out" value="{esc(out)}"></div><div class="actions"><button>Atualizar painel</button><button formaction="/configurar" formmethod="post">Salvar caminhos fixos</button><a class="button secondary" href="/backup?empresa={esc(empresa)}&out={esc(out)}">Criar backup agora</a><a class="button secondary" href="/recebimentos?empresa={esc(empresa)}&out={esc(out)}">Central de recebimento</a><a class="button secondary" href="/exportar?empresa={esc(empresa)}&control={esc(control)}&out={esc(out)}&year={esc(year)}">Exportar relatório completo</a></div></form></div>'''
    advanced_config = f'<details class="card advanced"><summary>Configurações avançadas</summary>{config_card}</details>'
    if perfil.get("outlook"):
        outlook_form = f'<details class="card advanced"><summary>Configurações do Outlook</summary>{outlook_form}</details>'
    content = quick_config + '\n<div class="metrics">' + dashboard_content
    return layout(content + outlook_form + advanced_config, notice, perfil["nome"])


class Handler(BaseHTTPRequestHandler):
    def send_html(self, body, status=200):
        raw = body.encode("utf-8")
        self.send_response(status); self.send_header("Content-Type", "text/html; charset=utf-8"); self.send_header("Content-Length", str(len(raw))); self.end_headers(); self.wfile.write(raw)

    def body(self):
        size = int(self.headers.get("Content-Length", 0)); return parse_qs(self.rfile.read(size).decode("utf-8"))

    def do_GET(self):
        parsed = urlparse(self.path); query = parse_qs(parsed.query)
        if parsed.path == "/": return self.send_html(page(query))
        if parsed.path == "/importar":
            self.send_response(303); self.send_header("Location", "/"); self.end_headers(); return
        if parsed.path == "/backup":
            try:
                path = criar_backup(form_value(query, "out", str(DEFAULT_RESULTADOS)), DEFAULT_RECEBIDOS)
                self.send_html(page(query, f'<div class="message">Backup criado com sucesso: <b>{esc(path)}</b></div>'))
            except Exception as exc: self.send_html(page(query, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if parsed.path == "/decidir":
            try:
                decidir(form_value(query, "out"), form_value(query, "unidade"), form_value(query, "competencia"), form_value(query, "status"), form_value(query, "nota"))
                self.send_html(page(query, '<div class="message">Decisão registrada com sucesso.</div>'))
            except Exception as exc: self.send_html(page(query, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if parsed.path == "/exportar":
            try:
                empresa = form_value(query, "empresa") or "livus-oriente"
                p = exportar(form_value(query, "control"), form_value(query, "out"), int(form_value(query, "year", "2026")), perfil_empresa(empresa).get("status"))
                self.send_html(page(query, f'<div class="message">Arquivo exportado: <b>{esc(p)}</b></div>'))
            except Exception as exc: self.send_html(page(query, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if parsed.path == "/recebimentos": return self.send_html(receipts(form_value(query, "out", str(DEFAULT_RESULTADOS))))
        self.send_error(404)

    def do_POST(self):
        if self.path == "/configurar":
            data = self.body()
            try:
                config = carregar_config()
                empresa = form_value(data, "empresa", "livus-oriente")
                perfil = config["empresas"].setdefault(empresa, {})
                perfil.update({"control": form_value(data, "control"), "resultados": form_value(data, "out", str(DEFAULT_RESULTADOS)), "ano": form_value(data, "year", "2026")})
                if empresa == "livus-oriente":
                    config.update({"control": perfil["control"], "resultados": perfil["resultados"], "ano": perfil["ano"]})
                salvar_config(config)
                self.send_html(page(data, '<div class="message">Caminhos salvos. Eles serão usados automaticamente nas próximas aberturas.</div>'))
            except Exception as exc: self.send_html(page(data, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if self.path == "/outlook":
            data = self.body()
            try:
                result = ler_caixa(form_value(data, "folder"), form_value(data, "out"), form_value(data, "termo", "CondoConta"), pasta_outlook=form_value(data, "pasta_outlook"))
                msg = f'<div class="message">Outlook processado: <b>{result["baixados"]}</b> PDF(s) baixado(s), {result["ignorados"]} ignorado(s). Mensagens examinadas: {result["examinados"]}; correspondentes: {result["correspondentes"]}; anexos encontrados: {result["anexos"]}. Agora use Importar e conciliar PDFs.</div>'
                if result['erros']: msg += f'<div class="message error">Erros: {esc("; ".join(result["erros"][:5]))}</div>'
                self.send_html(page(data, msg))
            except Exception as exc: self.send_html(page(data, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if self.path == "/importar":
            data = self.body()
            try:
                report, count = importar(form_value(data, "folder"), form_value(data, "control"), form_value(data, "out"), int(form_value(data, "year", "2026")))
                self.send_html(page(data, f'<div class="message">Importação concluída: <b>{count}</b> novos boletos. Relatório: <b>{esc(report)}</b></div>'))
            except Exception as exc: self.send_html(page(data, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if self.path == "/decidir":
            data = self.body()
            try:
                decidir(form_value(data, "out"), form_value(data, "unidade"), form_value(data, "competencia"), form_value(data, "status"), form_value(data, "nota"))
                self.send_html(page(data, '<div class="message">Decisão registrada com sucesso.</div>'))
            except Exception as exc: self.send_html(page(data, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        if self.path == "/decidir_lote":
            data = self.body()
            try:
                total = int(form_value(data, "total", "0")); saved = 0
                for index in range(total):
                    nota = form_value(data, f"nota_{index}")
                    if not nota:
                        continue
                    decidir(form_value(data, "out"), form_value(data, f"unidade_{index}"), form_value(data, f"competencia_{index}"), form_value(data, f"status_{index}"), nota)
                    saved += 1
                if not saved:
                    raise ValueError("Preencha a justificativa de pelo menos uma unidade para salvar.")
                self.send_html(page(data, f'<div class="message">{saved} decisão(ões) registrada(s) com sucesso.</div>'))
            except Exception as exc: self.send_html(page(data, f'<div class="message error">{esc(exc)}</div>'), 400)
            return
        self.send_error(404)

    def log_message(self, *_): pass


def receipts(out):
    from recebimento import listar
    try: rows = listar(out)
    except Exception as exc: return layout(f'<div class="card"><h2>Central de recebimento</h2><div class="message error">{esc(exc)}</div></div>')
    body = ''.join(f'<tr><td>{esc(r[0])}</td><td>{esc(r[1])}</td><td>{esc(Path(r[2]).name)}</td><td>{esc(r[3])}</td><td>{esc(r[4])}</td><td>{esc(r[5])}</td><td>{esc(r[6])}</td></tr>' for r in rows)
    return layout(f'<div class="card"><h2>Central de recebimento</h2><p class="small">Pasta de histórico: {esc(out)}</p><a class="button secondary" href="/">Voltar ao painel</a></div><div class="card"><div class="table-wrap"><table><thead><tr><th>Origem</th><th>Recebido em</th><th>Arquivo</th><th>Unidade</th><th>Competências</th><th>Valor</th><th>Situação</th></tr></thead><tbody>{body or "<tr><td colspan=7>Nenhum recebimento registrado.</td></tr>"}</tbody></table></div></div>')


if __name__ == "__main__":
    host = os.environ.get("GESTAO_HOST", "0.0.0.0")
    port = int(os.environ.get("GESTAO_PORTA", "8765"))
    server = ThreadingHTTPServer((host, port), Handler)
    local_url = f"http://127.0.0.1:{port}/"
    lan_ip = socket.gethostbyname(socket.gethostname())
    print(f"Gestão Condominial disponível neste computador: {local_url}")
    print(f"Para pessoas na mesma rede: http://{lan_ip}:{port}/")
    print("Para encerrar, pressione Ctrl+C nesta janela.")
    threading.Timer(0.7, lambda: webbrowser.open(local_url)).start()
    try: server.serve_forever()
    except KeyboardInterrupt: pass
    finally: server.server_close()
