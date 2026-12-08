import io
import unittest
from decimal import Decimal
from pathlib import Path

import fitz
import openpyxl
import pandas as pd

from folha_provisao_13 import apurar_provisao_13, extrair_provisao_13, tabela_provisao_13, escrever_provisao_13

ROOT = Path(__file__).resolve().parents[1]
PDF = ROOT / 'Provisão de 13° Buffon Final  09 - 2026.pdf'


@unittest.skipUnless(PDF.exists(), 'Exemplos locais ausentes')
class ProvisaoTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.dados = apurar_provisao_13(PDF.read_bytes())

    def test_exemplos_e_cobertura(self):
        self.assertEqual(len(self.dados['registros']), 116)
        tabela = tabela_provisao_13(self.dados)
        self.assertEqual(tabela.iloc[:6, -1].tolist(), [175528.40, 51740.02, 47653.00, 149335.37, 102707.51, 130083.78])
        self.assertEqual(tabela.iloc[5].tolist(), ['F05', 93829.40, 30838.93, 11973.69, 4073.16, 2485.08, 130083.78])
        self.assertEqual(self.dados['avisos'], [])
        self.assertEqual(len(tabela.columns), 7)
        self.assertEqual(self.dados['registros']['Filial 5']['pagina'], 11)

    def test_excel_formulas_e_saldo_da_folha(self):
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            escrever_provisao_13(writer, self.dados)
        wb = openpyxl.load_workbook(io.BytesIO(output.getvalue()))
        ws = wb['Provisão 13º']
        for coluna, historico in (('C', 'H-25'), ('D', 'H-106'), ('F', 'H-111')):
            self.assertTrue(ws[coluna+'5'].value.endswith(' / '+historico))
            self.assertEqual(ws[coluna+'5'].value.count(historico), 1)
        self.assertNotIn('Base Provisão', wb.sheetnames)
        self.assertEqual(ws['C11'].value, '=32268.82-1429.89')
        self.assertEqual(ws['D11'].value, '=9407.35+2566.34')
        self.assertEqual(ws['F11'].value, '=1604.32+880.76')
        self.assertEqual(ws['G11'].value, '=B11+C11+D11-E11-F11')
        self.assertEqual(ws['B11'].value, 93829.40)
        valores = openpyxl.load_workbook(io.BytesIO(output.getvalue()), data_only=True)['Provisão 13º']
        self.assertEqual(valores['G11'].value, 130083.78)
        self.assertEqual(ws.max_column, 7)
        self.assertEqual(ws['B4'].value, 'Saldo anterior folha')

    def test_rejeita_pdf_incompleto_e_total_inconsistente(self):
        for valor, mensagem in [('130.083,78', 'Total calculado'), ('32.268,82', 'incompleto')]:
            with fitz.open(PDF) as original:
                with fitz.open() as doc:
                    doc.insert_pdf(original, from_page=10, to_page=10)
                    page = doc[0]
                    rect = page.search_for(valor)[0]
                    page.add_redact_annot(rect)
                    page.apply_redactions()
                    if valor == '130.083,78':
                        page.insert_text((rect.x0, rect.y1-2), '130.083,79', fontsize=8)
                    with self.assertRaisesRegex(ValueError, mensagem):
                        extrair_provisao_13(doc.tobytes())

    def test_totais_com_espacamento_ampliado(self):
        with fitz.open(PDF) as original:
            with fitz.open() as ampliado:
                rect = original[0].rect
                page = ampliado.new_page(width=rect.width * 3, height=rect.height * 3)
                page.show_pdf_page(page.rect, original, 0)
                dados = extrair_provisao_13(ampliado.tobytes())
        self.assertEqual(dados['registros']['Matriz']['valores'], self.dados['registros']['Matriz']['valores'])


class ProvisaoOutubroTests(unittest.TestCase):
    def test_pdf_outubro(self):
        caminho = ROOT / 'Provisão de 13º Salário 10 2026.pdf'
        if not caminho.exists():
            self.skipTest('PDF de outubro ausente')
        dados = extrair_provisao_13(caminho.read_bytes())
        self.assertEqual(dados['competencia'], '10/2026')
        self.assertEqual(len(dados['registros']), 116)
        self.assertEqual(dados['registros']['Matriz']['valores'], list(map(Decimal, [
            '175528.40', '14015.53', '5570.67', '0', '433.60', '194681.00',
        ])))


if __name__ == '__main__':
    unittest.main()
