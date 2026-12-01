"""Provisão de 13º: saldos e movimentos da folha por estabelecimento."""

import re
from decimal import Decimal

import fitz
import pandas as pd

COLUNAS = ['Filial', 'Saldo anterior folha', 'D-269.1 - 13º salário',
           'D-1324.2 - Enc. s/13º sal.', 'Pagas',
           'D-162.7 Prov 13º sal - C-1324.2 Enc.', 'Total prov. 13º']
ROTULOS = ['Saldo Acumulado Anterior:', 'Pagamento no Mês:', 'Reversão no Mês:',
           'Total do Débito:', 'Provisão do Mês:', 'Saldo Acumulado Atual:']


def extrair_provisao_13(conteudo):
    registros, periodos = {}, set()
    with fitz.open(stream=conteudo, filetype='pdf') as doc:
        for pagina, page in enumerate(doc, 1):
            texto = page.get_text()
            periodos.update(re.findall(r'Provisões de 13[°º] Salário (\d{2}/\d{4})', texto))
            words = page.get_text('words')
            for marker in page.search_for('Total por Estabelecimento'):
                nome = page.get_textbox(fitz.Rect(0, marker.y0, marker.x1 + 100, marker.y1 + 15))
                match = re.search(r'(\d+)\s*[-–—]\s*Buffon\s+(\d+)', nome, re.I)
                if match:
                    codigo, unidade = map(int, match.groups())
                else:
                    # Algumas versões do PDF posicionam o cabeçalho fora da
                    # caixa calculada acima. Recorra ao texto completo da
                    # página, aceitando-o apenas quando a identificação for única.
                    identificacoes = set(re.findall(
                        r'(\d+)\s*[-–—]\s*Buffon\s+(\d+)', texto, re.I
                    ))
                    if len(identificacoes) != 1:
                        raise ValueError(f'Estabelecimento inválido na página {pagina}.')
                    codigo, unidade = map(int, identificacoes.pop())
                filial = 'Matriz' if unidade == 1 else f'Filial {unidade-1}'
                if codigo != 1000 + unidade or unidade < 1 or filial in registros:
                    raise ValueError(f'Estabelecimento duplicado ou inválido: {codigo}.')
                anteriores = [r for r in page.search_for(ROTULOS[0]) if r.y0 < marker.y0]
                if not anteriores:
                    raise ValueError(f'Saldo anterior ausente na página {pagina}.')
                inicio = max(r.y0 for r in anteriores)
                # O espaçamento varia entre versões do relatório. O próximo
                # saldo anterior delimita outro bloco; uma altura fixa pode
                # cortar o débito ou incluir os totais da classificação seguinte.
                proximos = [r.y0 for r in page.search_for(ROTULOS[0]) if r.y0 > inicio]
                fim = min(proximos) if proximos else page.rect.height
                linhas = {}
                for rotulo in ROTULOS:
                    candidatos = [r for r in page.search_for(rotulo) if inicio-1 <= r.y0 < fim]
                    if len(candidatos) != 1:
                        raise ValueError(f'{rotulo} ausente ou ambíguo na página {pagina}.')
                    rect = candidatos[0]
                    valores = [w[4] for w in sorted(words, key=lambda w: w[0])
                               if abs(w[1]-rect.y0) < 2 and w[0] > rect.x1
                               and re.fullmatch(r'-?[\d.]+,\d{2}|-', w[4])]
                    if len(valores) != 7:
                        raise ValueError(f'{rotulo} incompleto na página {pagina}.')
                    linhas[rotulo] = [Decimal(v.replace('.', '').replace(',', '.')) if v != '-' else Decimal(0) for v in valores]
                ant, pag, rev, deb, prov, atual = [linhas[r] for r in ROTULOS]
                valores = [ant[6], prov[0]-rev[0], prov[4]+prov[5], pag[0], deb[4]+deb[5]]
                total = valores[0]+valores[1]+valores[2]-valores[3]-valores[4]
                if total != atual[6]:
                    raise ValueError(f'Total calculado difere do PDF em {filial}, página {pagina}: {total} / {atual[6]}.')
                registros[filial] = {'valores': valores + [total], 'pagina': pagina, 'codigo': codigo,
                                     'origem': [prov[0], rev[0], prov[4], prov[5], deb[4], deb[5]]}
    if not registros or len(periodos) != 1:
        raise ValueError('Provisão sem totais por estabelecimento ou competência única.')
    return {'competencia': periodos.pop(), 'registros': registros}


def apurar_provisao_13(pdf):
    dados = extrair_provisao_13(pdf)
    dados['avisos'] = []
    return dados


def tabela_provisao_13(dados):
    rows = []
    for filial in sorted(dados['registros'], key=lambda f: 0 if f == 'Matriz' else int(f.split()[-1])):
        r = dados['registros'][filial]
        nome = 'Mtz' if filial == 'Matriz' else f'F{int(filial.split()[-1]):02d}'
        rows.append([nome, *map(float, r['valores'])])
    return pd.DataFrame(rows, columns=COLUNAS)


def escrever_provisao_13(writer, dados):
    tabela = tabela_provisao_13(dados)
    nome = 'Provisão 13º'
    tabela.to_excel(writer, sheet_name=nome, startrow=5, index=False, header=False)
    ws, wb = writer.sheets[nome], writer.book
    num = wb.add_format({'num_format': '#,##0.00', 'align': 'right', 'valign': 'vcenter'})
    header = wb.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter', 'border': 1, 'text_wrap': True})
    titulo = wb.add_format({'bold': True, 'font_size': 14, 'align': 'left', 'valign': 'vcenter'})
    subtitulo = wb.add_format({'bold': True, 'font_size': 12, 'align': 'left', 'valign': 'vcenter'})
    total = wb.add_format({'bold': True, 'num_format': '#,##0.00', 'align': 'right', 'valign': 'vcenter'})
    ws.merge_range('A1:G1', 'COMERCIAL BUFFON COMB. E TRANSPORTES LTDA', titulo)
    ws.merge_range('A2:G2', 'Com Buffon / Provisão 13º - '+dados['competencia'], subtitulo)
    for coluna in (0, 1, 4, 6):
        ws.merge_range(3, coluna, 4, coluna, COLUNAS[coluna], header)
    for coluna, debito, credito in (
        (2, 'D-269.1 - 13º salário', 'C-162.7 Prov 13º sal'),
        (3, 'D-1324.2 - Enc. s/13º sal.', 'C-162.7 Prov 13º sal'),
        (5, 'D-162.7 Prov 13º sal', 'C-1324.2 - Enc. s/13º sal.'),
    ):
        ws.write(3, coluna, debito, header)
        historico = {2: 'H-25', 3: 'H-106', 5: 'H-111'}.get(coluna)
        ws.write(4, coluna, credito + ('\n' + historico if historico else ''), header)
    ws.set_row(4, 32)
    ws.set_column('B:G', None, num)
    ws.freeze_panes(5, 0)
    for i, row in enumerate(tabela.itertuples(index=False, name=None), 5):
        n = i+1
        filial = 'Matriz' if row[0] == 'Mtz' else f'Filial {int(row[0][1:])}'
        registro = dados['registros'][filial]
        valores = [f'({v:f})' if v < 0 else format(v, 'f') for v in registro['origem']]
        ws.write_formula(i, 2, f'={valores[0]}-{valores[1]}', num, row[2])
        ws.write_formula(i, 3, f'={valores[2]}+{valores[3]}', num, row[3])
        ws.write_formula(i, 5, f'={valores[4]}+{valores[5]}', num, row[5])
        ws.write_formula(i, 6, f'=B{n}+C{n}+D{n}-E{n}-F{n}', num, row[6])
    fim = 5+len(tabela)
    ws.write(fim, 0, 'TOTAL GERAL', total)
    for c in range(1, 7):
        letra = chr(65+c)
        formula = f'SUM({letra}6:{letra}{fim})'
        ws.write_formula(fim, c, '='+formula, total, float(tabela.iloc[:, c].sum()))
    nota = wb.add_format({'text_wrap': True, 'valign': 'top'})
    for i, aviso in enumerate(dados['avisos']):
        linha = fim+2+i*2
        ws.merge_range(linha, 0, linha+1, 6, aviso, nota)
    ws.autofit()
    return ws
