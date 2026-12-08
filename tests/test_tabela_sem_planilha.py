# Copyright (c) 2026 Pedro Henrique Carpina Farias Alves. Todos os direitos reservados.
# Software proprietário: uso, cópia, modificação e distribuição somente com
# autorização por escrito do titular. Veja o arquivo LICENSE.
"""Tabela do modo Sem planilha: texto colado do Excel, arquivo .xlsx e a
linha de títulos que diz qual coluna é qual."""
import os
import tempfile
import unittest
import zipfile

from amigo.lancamento_manual import (
    ajustar_celula_colada, linhas_de_texto_colado, linhas_de_xlsx, montar_item, separar_cabecalho,
)


def _xlsx(caminho, linhas_xml, compartilhados):
    with zipfile.ZipFile(caminho, "w") as pacote:
        pacote.writestr("xl/workbook.xml",
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Planilha1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        pacote.writestr("xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Target="worksheets/aba.xml" Type="x"/></Relationships>')
        pacote.writestr("xl/sharedStrings.xml",
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + "".join(f"<si><t>{t}</t></si>" for t in compartilhados) + "</sst>")
        pacote.writestr("xl/worksheets/aba.xml",
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            + linhas_xml + "</sheetData></worksheet>")


class TesteTextoColado(unittest.TestCase):
    def test_colunas_por_tab_e_linhas_vazias_somem(self):
        texto = "529.982.247-25\t1234\tR$ 1.400,00\r\n\r\n52998224725\t55\t10\r\n"
        self.assertEqual(linhas_de_texto_colado(texto), [
            ["529.982.247-25", "1234", "R$ 1.400,00"], ["52998224725", "55", "10"],
        ])

    def test_celula_com_enter_entre_aspas(self):
        self.assertEqual(linhas_de_texto_colado('"a\nb"\tc\n'), [["a\nb", "c"]])


class TesteCabecalho(unittest.TestCase):
    def test_titulos_reconhecidos_em_qualquer_ordem(self):
        mapa, dados = separar_cabecalho([
            ["Nome", "CPF", "Nota de Empenho", "Agência", "Conta corrente", "Banco", "Valor líquido"],
            ["Ana", "1"],
        ])
        self.assertEqual(mapa, {1: "cpf", 2: "ne", 3: "agencia", 4: "conta", 5: "banco", 6: "valor"})
        self.assertEqual(dados, [["Ana", "1"]])

    def test_ne_curto_nao_casa_com_nome(self):
        mapa, _ = separar_cabecalho([["Nome", "NE", "CPF"]])
        self.assertEqual(mapa, {1: "ne", 2: "cpf"})

    def test_sem_titulos_fica_pela_posicao(self):
        linhas = [["52998224725", "1234", "1400"]]
        self.assertEqual(separar_cabecalho(linhas), (None, linhas))

    def test_cpf_sem_zero_da_frente_volta_a_ter_11(self):
        self.assertEqual(ajustar_celula_colada("cpf", "1234567890"), "01234567890")
        self.assertEqual(ajustar_celula_colada("conta", "12345"), "12345")


class TesteXlsx(unittest.TestCase):
    def test_le_primeira_aba_com_textos_numeros_e_buracos(self):
        pasta = tempfile.mkdtemp()
        caminho = os.path.join(pasta, "pessoas.xlsx")
        _xlsx(caminho,
              '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>'
              '<row r="2"><c r="A2"><v>52998224725</v></c><c r="B2" t="inlineStr"><is><t>x</t></is></c>'
              '<c r="C2"><v>1400.5</v></c></row>'
              '<row r="3"><c r="A3"><v>5.2998224725E10</v></c><c r="C3"><v>840</v></c></row>',
              ["CPF", "Valor"])
        self.assertEqual(linhas_de_xlsx(caminho), [
            ["CPF", "", "Valor"], ["52998224725", "x", "1400,50"], ["52998224725", "", "840"],
        ])

    def test_arquivo_que_nao_e_xlsx(self):
        caminho = os.path.join(tempfile.mkdtemp(), "texto.xlsx")
        with open(caminho, "w") as arquivo:
            arquivo.write("não sou planilha")
        with self.assertRaises(ValueError):
            linhas_de_xlsx(caminho)

    def test_valor_lido_do_xlsx_passa_na_padronizacao(self):
        item, erros = montar_item({"cpf": "52998224725", "ne": "1234", "banco": "1",
                                   "agencia": "1178-9", "conta": "74508-1", "valor": "1400,50"})
        self.assertEqual(erros, {})
        self.assertEqual(item["valor"], "1400,50")


if __name__ == "__main__":
    unittest.main()
