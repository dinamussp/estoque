"""Gera a planilha espelho do link "Estoque · Dínamus São Paulo".

Uso: python3 build_sheet.py dados.json saida.xlsx
dados.json = {"items": {id: {...}}, "moves": {id: {...}}, "assets": {id: {...}}}
(o mesmo formato que db_list devolve, reorganizado por coleção)
"""
import json, sys
from datetime import datetime, timedelta, timezone
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

SAGE, DEEP, CREAM, ACC, RED, GREEN = '829993', '4F6862', 'F4F0E8', 'C0622B', 'B3261E', '2F7A4F'
W = Font(name='Montserrat', color='FFFFFF', bold=True)
TITLE = Font(name='Montserrat', size=18, bold=True, color=DEEP)
SUB = Font(name='Montserrat', size=10, color='5F6F6A', italic=True)
HEAD = Font(name='Montserrat', size=10, bold=True, color='FFFFFF')
BODY = Font(name='Montserrat', size=10, color='1F2B27')
thin = Side(style='thin', color='E2DCCF')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
fill = lambda c: PatternFill('solid', fgColor=c)
BRT = timezone(timedelta(hours=-3))
TYPE = {'in': 'Entrada', 'out': 'Retirada', 'adj': 'Contagem'}


def load(path):
    d = json.load(open(path, encoding='utf-8'))
    return d.get('items', {}), d.get('moves', {}), d.get('assets', {})


def balance(moves, iid):
    s = 0.0
    for m in moves.values():
        if m.get('item') != iid:
            continue
        q = float(m.get('qty') or 0)
        s += -q if m.get('type') == 'out' else q
    return round(s, 2)


def header(ws, title, sub, cols, widths, color):
    ws.sheet_properties.tabColor = color
    ws.sheet_view.showGridLines = False
    ws['A1'] = title; ws['A1'].font = TITLE
    ws['A2'] = sub; ws['A2'].font = SUB
    ws.row_dimensions[1].height = 30
    for i, (c, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(row=4, column=i, value=c)
        cell.font = HEAD; cell.fill = fill(color); cell.border = BOX
        cell.alignment = Alignment(vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = 'A5'


def body(ws, rows, start=5, money=(), numbers=(), dates=()):
    for r, row in enumerate(rows, start):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY; cell.border = BOX
            cell.alignment = Alignment(vertical='center', wrap_text=c not in numbers)
            if r % 2 == 0:
                cell.fill = fill('FAF8F3')
            if c in money:
                cell.number_format = 'R$ #,##0.00'
            elif c in numbers:
                cell.number_format = '#,##0.##'
            elif c in dates and v:
                cell.number_format = 'DD/MM/YYYY'
    if rows:
        ws.auto_filter.ref = f'A4:{get_column_letter(len(rows[0]))}{start + len(rows) - 1}'


def as_date(s):
    try:
        return datetime.strptime(str(s)[:10], '%Y-%m-%d')
    except Exception:
        return s or None


def build(items, moves, assets, out):
    now = datetime.now(BRT)
    wb = Workbook()

    # ---------- Itens ----------
    wi = wb.active; wi.title = 'Itens'
    act = sorted([(k, v) for k, v in items.items() if not v.get('archived')], key=lambda kv: kv[1].get('name', '').lower())
    rows = []
    for k, v in act:
        s = balance(moves, k)
        mn = v.get('min')
        mn = None if mn in ('', None) else float(mn)
        st = 'Sem mínimo' if mn is None else ('REPOR' if s <= mn else 'OK')
        rows.append([v.get('name'), v.get('cat') or '', v.get('unit') or 'Unidade', s, mn, st, v.get('place') or '', ', '.join(v.get('brands') or []), v.get('notes') or ''])
    header(wi, 'Itens de estoque', 'Saldo calculado a partir das movimentações lançadas no link. Atualizada em ' + now.strftime('%d/%m/%Y às %H:%M') + '.',
           ['Item', 'Categoria', 'Unidade', 'Saldo atual', 'Estoque mínimo', 'Status', 'Local de armazenamento', 'Marcas', 'Observações'],
           [28, 24, 12, 12, 14, 13, 22, 24, 36], DEEP)
    body(wi, rows, numbers=(4, 5))
    n = len(rows) + 4
    if rows:
        wi.conditional_formatting.add(f'F5:F{n}', FormulaRule(formula=['$F5="REPOR"'], font=Font(color=RED, bold=True), fill=fill('F8DDD9')))
        wi.conditional_formatting.add(f'F5:F{n}', FormulaRule(formula=['$F5="OK"'], font=Font(color=GREEN, bold=True), fill=fill('DCEFE2')))

    # ---------- Movimentações ----------
    wm = wb.create_sheet('Movimentações')
    mv = sorted(moves.values(), key=lambda m: str(m.get('at') or m.get('date') or ''), reverse=True)
    mrows = []
    for m in mv:
        it = items.get(m.get('item'), {})
        q = float(m.get('qty') or 0)
        t = m.get('type')
        mrows.append([as_date(m.get('date')), it.get('name') or m.get('itemName') or '', it.get('cat') or '', TYPE.get(t, t),
                      (-q if t == 'out' else q), (float(m['count']) if t == 'adj' and m.get('count') is not None else None),
                      m.get('dest') or '', m.get('brand') or '', m.get('who') or '', m.get('note') or ''])
    header(wm, 'Movimentações', 'Entradas, retiradas e contagens lançadas no link, da mais recente para a mais antiga. Retiradas aparecem com sinal negativo.',
           ['Data', 'Item', 'Categoria', 'Tipo', 'Quantidade', 'Contagem', 'Destino / origem', 'Marca', 'Responsável', 'Observações'],
           [12, 26, 22, 12, 12, 11, 20, 16, 22, 34], '0F766E')
    body(wm, mrows, numbers=(5, 6), dates=(1,))
    if mrows:
        k = len(mrows) + 4
        wm.conditional_formatting.add(f'D5:D{k}', FormulaRule(formula=['$D5="Retirada"'], font=Font(color=ACC, bold=True)))
        wm.conditional_formatting.add(f'D5:D{k}', FormulaRule(formula=['$D5="Entrada"'], font=Font(color=DEEP, bold=True)))

    # ---------- Patrimônio ----------
    wp = wb.create_sheet('Patrimônio')
    F = ['code', 'tag', 'name', 'cat', 'brand', 'serial', 'value', 'date', 'supplier', 'doc', 'state', 'place', 'resp', 'checked', 'notes']
    prows = []
    for a in sorted(assets.values(), key=lambda a: str(a.get('name', '')).lower()):
        r = [a.get(f, '') for f in F]
        r[6] = float(r[6]) if r[6] not in ('', None) else None
        r[7] = as_date(r[7]); r[13] = as_date(r[13])
        prows.append(r)
    header(wp, 'Registro patrimonial', 'Bens da igreja cadastrados no link, com etiqueta, valor e estado de conservação.',
           ['Código interno', 'Etiqueta patrimonial', 'Bem / descrição', 'Categoria', 'Marca / modelo', 'Nº de série', 'Valor de aquisição', 'Data de aquisição', 'Fornecedor', 'Nota fiscal', 'Estado', 'Local / unidade', 'Responsável', 'Última conferência', 'Observações'],
           [12, 14, 28, 18, 18, 14, 14, 13, 18, 14, 12, 18, 18, 13, 30], '548235')
    body(wp, prows, money=(7,), dates=(8, 14))

    # ---------- Painel ----------
    wd = wb.create_sheet('Painel', 0)
    wd.sheet_properties.tabColor = SAGE
    wd.sheet_view.showGridLines = False
    for col, w in zip('ABCDEFGH', [26, 14, 4, 26, 14, 4, 26, 14]):
        wd.column_dimensions[col].width = w
    wd['A1'] = 'Painel do estoque · Dínamus São Paulo'; wd['A1'].font = TITLE
    wd['A2'] = 'Espelho do link de estoque. Lance entradas e retiradas pelo link: alterações feitas aqui são substituídas na próxima atualização (' + now.strftime('%d/%m/%Y às %H:%M') + ').'
    wd['A2'].font = SUB
    rep = [r for r in rows if r[5] == 'REPOR']
    ym = now.strftime('%Y-%m')
    mes = [m for m in moves.values() if str(m.get('date', ''))[:7] == ym]
    ativos = [a for a in assets.values() if a.get('state') != 'Baixado']
    kp = [('Itens cadastrados', len(rows)), ('Itens para repor', len(rep)), ('Sem estoque mínimo', sum(1 for r in rows if r[5] == 'Sem mínimo')),
          ('Entradas no mês', sum(1 for m in mes if m.get('type') == 'in')), ('Retiradas no mês', sum(1 for m in mes if m.get('type') == 'out')), ('Movimentações no total', len(moves)),
          ('Bens patrimoniais', len(ativos)), ('Valor dos bens', sum(float(a.get('value') or 0) for a in ativos)), ('Bens sem etiqueta', sum(1 for a in ativos if not a.get('tag')))]
    for i, (lab, val) in enumerate(kp):
        r, c = 4 + (i // 3) * 3, 1 + (i % 3) * 3
        a = wd.cell(row=r, column=c, value=lab); a.font = Font(name='Montserrat', size=10, color='FFFFFF', bold=True); a.fill = fill(DEEP if i not in (1,) else ACC)
        b = wd.cell(row=r, column=c + 1, value=val); b.font = Font(name='Montserrat', size=16, bold=True, color='FFFFFF'); b.fill = fill(DEEP if i not in (1,) else ACC)
        b.alignment = Alignment(horizontal='right')
        if lab == 'Valor dos bens':
            b.number_format = 'R$ #,##0.00'
        wd.row_dimensions[r].height = 28
    r0 = 14
    wd.cell(row=r0, column=1, value='Itens que precisam de reposição').font = Font(name='Montserrat', size=12, bold=True, color=DEEP)
    for j, h in enumerate(['Item', 'Saldo', '', 'Mínimo', 'Unidade'], 1):
        if h:
            c = wd.cell(row=r0 + 1, column=j, value=h); c.font = HEAD; c.fill = fill(ACC)
    if rep:
        for i, r in enumerate(rep, r0 + 2):
            wd.cell(row=i, column=1, value=r[0]).font = BODY
            wd.cell(row=i, column=2, value=r[3]).font = Font(name='Montserrat', size=10, bold=True, color=RED)
            wd.cell(row=i, column=4, value=r[4]).font = BODY
            wd.cell(row=i, column=5, value=r[2]).font = BODY
    else:
        wd.cell(row=r0 + 2, column=1, value='Nenhum item abaixo do mínimo.').font = BODY
    r1 = r0 + 3 + max(len(rep), 1)
    wd.cell(row=r1, column=1, value='Últimas movimentações').font = Font(name='Montserrat', size=12, bold=True, color=DEEP)
    for j, h in enumerate(['Data', 'Item', '', 'Tipo', 'Quantidade', '', 'Responsável', 'Destino'], 1):
        if h:
            c = wd.cell(row=r1 + 1, column=j, value=h); c.font = HEAD; c.fill = fill('0F766E')
    for i, m in enumerate(mrows[:15], r1 + 2):
        vals = {1: m[0], 2: m[1], 4: m[3], 5: m[4], 7: m[8], 8: m[6]}
        for c, v in vals.items():
            cell = wd.cell(row=i, column=c, value=v); cell.font = BODY
            if c == 1 and v:
                cell.number_format = 'DD/MM/YYYY'
    wd.column_dimensions['B'].width = 30
    wb.active = 0
    wb.save(out)


if __name__ == '__main__':
    it, mv, asx = load(sys.argv[1])
    build(it, mv, asx, sys.argv[2])
    print('ok', len(it), len(mv), len(asx))
