"""Testes das regras de cálculo.  Rodar com:  python -m unittest discover tests"""
import os
import sys
import unittest
from datetime import date, time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core.calculo import Viagem, calcular, fmt_brl, km_com_margem, validar  # noqa: E402
from core.parametros import Parametros, parse_numero  # noqa: E402
from core.pdf import gerar_pdf_adiantamento, gerar_pdf_solicitacao, normalizar  # noqa: E402

P = Parametros()
UFM = P["UFM"]
D1, D2 = date(2026, 9, 1), date(2026, 9, 2)


def viagem(**kw):
    base = dict(d_saida=D1, h_saida=time(8, 0), d_retorno=D1, h_retorno=time(18, 0),
                condutor_motorista=True, qtd_pessoas=1, porte="PP", populacao=50000)
    base.update(kw)
    return Viagem(**base)


def itens(linhas):
    return {l.item: l.total for l in linhas}


class TestMotorista(unittest.TestCase):
    def test_cafe_ate_0630_e_almoco_integral(self):
        r = calcular(viagem(h_saida=time(6, 0), h_retorno=time(14, 0)), P)
        self.assertEqual(itens(r.linhas_motorista), {"CAFÉ": 4 * UFM, "ALMOÇO": 9 * UFM})

    def test_almoco_exige_retorno_apos_1330(self):
        # Lei 5.262, art. 3º §3º II: precisa abranger 11h30-13h30 inteiro
        r = calcular(viagem(h_saida=time(7, 0), h_retorno=time(12, 30)), P)
        self.assertNotIn("ALMOÇO", itens(r.linhas_motorista))

    def test_almoco_exige_saida_ate_1130(self):
        r = calcular(viagem(h_saida=time(11, 45), h_retorno=time(18, 0)), P)
        self.assertNotIn("ALMOÇO", itens(r.linhas_motorista))

    def test_jantar_somente_apos_1930(self):
        r = calcular(viagem(h_retorno=time(19, 30)), P)
        self.assertNotIn("JANTAR", itens(r.linhas_motorista))
        r = calcular(viagem(h_retorno=time(19, 31)), P)
        self.assertEqual(itens(r.linhas_motorista)["JANTAR"], 9 * UFM)

    def test_viagem_menor_4h_sem_cafe(self):
        # art. 3º §5º: < 4h só almoço ou jantar
        r = calcular(viagem(h_saida=time(5, 0), h_retorno=time(8, 0)), P)
        self.assertEqual(r.linhas_motorista, [])

    def test_grupo_ii_acima_200_mil(self):
        r = calcular(viagem(populacao=250000, h_saida=time(6, 0), h_retorno=time(20, 0)), P)
        self.assertEqual(r.grupo_motorista, "GRUPO II")
        self.assertAlmostEqual(r.v_motorista, (5 + 13 + 13) * UFM)

    def test_dois_dias_com_hospedagem(self):
        r = calcular(viagem(d_retorno=D2, h_saida=time(8, 0), h_retorno=time(20, 0),
                            hospedagem=True), P)
        it = itens(r.linhas_motorista)
        self.assertEqual(it["CAFÉ"], 4 * UFM)            # só no 2º dia
        self.assertEqual(it["ALMOÇO"], 2 * 9 * UFM)
        self.assertEqual(it["JANTAR"], 2 * 9 * UFM)
        self.assertEqual(it["HOSPEDAGEM"], P["PP_PERNOITE"])  # uma noite
        self.assertEqual(r.colunas_dias, ["01/09", "02/09"])


class TestRegraGeral(unittest.TestCase):
    def test_dois_servidores_pp(self):
        r = calcular(viagem(condutor_motorista=False, qtd_pessoas=2,
                            h_saida=time(6, 0), h_retorno=time(18, 0)), P)
        self.assertEqual(itens(r.linhas_geral), {"CAFÉ": 30.0, "ALMOÇO": 62.0})
        self.assertEqual(r.linhas_motorista, [])

    def test_motorista_mais_passageiros(self):
        r = calcular(viagem(qtd_pessoas=3, porte="GP", h_saida=time(6, 0),
                            h_retorno=time(20, 0)), P)
        self.assertEqual(r.qtd_regra_geral, 2)
        self.assertEqual(itens(r.linhas_geral)["ALMOÇO"], 2 * P["GP_ALMOCO"])
        self.assertGreater(r.v_motorista, 0)


class TestDespesasExtras(unittest.TestCase):
    def test_motorista_sozinho_nao_perde_combustivel(self):
        """Bug antigo: combustível sumia do PDF quando o motorista viajava só."""
        r = calcular(viagem(combustivel=200.0, pedagio=30.0), P)
        self.assertEqual(r.v_extras, 230.0)
        self.assertEqual(r.v_normal, 230.0)
        self.assertAlmostEqual(r.valor_final, r.v_motorista + 230.0)

    def test_soma_dos_documentos_igual_total(self):
        r = calcular(viagem(qtd_pessoas=3, d_retorno=D2, combustivel=150, pedagio=40,
                            hospedagem=True, inesperada=True, h_saida=time(6, 0)), P)
        soma_linhas = sum(l.total for l in r.linhas_motorista + r.linhas_geral + r.linhas_extras)
        self.assertAlmostEqual(r.v_motorista + r.v_normal, r.valor_final)
        self.assertAlmostEqual(soma_linhas, r.valor_final)
        self.assertEqual(itens(r.linhas_extras)["DESPESA INESPERADA"], 3 * P["PP_ALMOCO"])

    def test_carro_proprio(self):
        r = calcular(viagem(carro_proprio=True, km_rodado=300), P)
        self.assertEqual(r.valor_carro, 300 * P["VALOR_KM"])
        self.assertIn("CARRO PRÓPRIO (300 KM)", itens(r.linhas_extras))
        self.assertEqual(km_com_margem(251, P), 300)


class TestValidacao(unittest.TestCase):
    def test_erros(self):
        self.assertTrue(validar(viagem(), ""))  # sem finalidade
        self.assertTrue(validar(viagem(d_retorno=date(2026, 8, 31)), "x"))
        self.assertTrue(validar(viagem(h_saida=time(10), h_retorno=time(9)), "x"))
        self.assertTrue(validar(viagem(h_saida=None), "x"))
        self.assertEqual(validar(viagem(), "Reunião"), [])


class TestParametrosEFormato(unittest.TestCase):
    def test_parametros_da_planilha(self):
        p = Parametros.de_linhas([["Item", "Valor"], ["=== MOTORISTA ===", ""],
                                  ["valor da ufm (r$)", "5,00"],  # sem diferenciar caixa
                                  ["Pequeno Porte - Almoco (R$)", "R$ 35,50"],  # sem acento
                                  ["Carro próprio - Margem sobre a rota (%)", "10"],
                                  ["VALOR_KM", "1,00"],  # chave interna ainda aceita
                                  ["DESCONHECIDA", "1"]])
        self.assertEqual(p["UFM"], 5.0)
        self.assertEqual(p["PP_ALMOCO"], 35.5)
        self.assertEqual(p.origem["UFM"], "planilha")
        self.assertEqual(p.origem["GP_CAFE"], "padrão do sistema")
        self.assertEqual(p["VALOR_KM"], 1.0)
        self.assertEqual(km_com_margem(250, p), 280)

    def test_planilha_gerada_e_relida(self):
        p = Parametros({"UFM": 4.75})
        relido = Parametros.de_linhas(p.linhas_para_planilha())
        self.assertEqual(relido.valores, p.valores)
        self.assertTrue(all(o == "planilha" for o in relido.origem.values()))

    def test_parse_numero(self):
        self.assertEqual(parse_numero("R$ 1.234,56"), 1234.56)
        self.assertEqual(parse_numero("R$ 1234.56"), 1234.56)  # formato antigo do banco
        self.assertEqual(parse_numero("200.000.000"), 200000000)
        self.assertIsNone(parse_numero("-"))

    def test_fmt_brl(self):
        self.assertEqual(fmt_brl(1234.5), "R$ 1.234,50")
        self.assertEqual(fmt_brl(0), "R$ 0,00")


class TestPDF(unittest.TestCase):
    def _dados(self):
        r = calcular(viagem(qtd_pessoas=2, combustivel=100, h_saida=time(6, 0)), P)
        cols = r.colunas_dias
        return {
            "Numero_Adiantamento": "7", "Data_Emissao": "15/09/2026", "Solicitante": "JOÃO",
            "Cargo_Solicitante": "MOTORISTA", "Setor_Solicitante": "SAÚDE",
            "Nomes_Passageiros": "JOÃO (MOTORISTA) , ANA (ENFERMEIRA)",
            "Valor_Motorista": r.v_motorista, "Valor_Passageiros": r.v_normal,
            "Valor_Final": r.valor_final, "Destino": "SÃO PAULO - SP", "Finalidade": "Consulta",
            "Veiculo": "ABC1D23 - SPIN", "Data_Saida": "01/09/2026", "Hora_Saida": "06:00",
            "Data_Retorno": "01/09/2026", "Hora_Retorno": "18:00", "Qtd_Pessoas": 2,
            "Tabela_Motorista": [l.to_row(cols) for l in r.linhas_motorista],
            "Tabela_Passageiros": [l.to_row(cols) for l in r.linhas_geral + r.linhas_extras],
        }, cols

    def test_gera_os_tres_pdfs(self):
        d, cols = self._dados()
        for tipo in ("motorista", "normal", "completo"):
            pdf = gerar_pdf_adiantamento(normalizar(d, "", []), cols, tipo)
            self.assertTrue(pdf.startswith(b"%PDF"), tipo)

    def test_muitos_dias_paisagem(self):
        d, _ = self._dados()
        cols = [f"{i:02d}/09" for i in range(1, 16)]
        self.assertTrue(gerar_pdf_adiantamento(normalizar(d, "", []), cols).startswith(b"%PDF"))

    def test_solicitacao(self):
        d, _ = self._dados()
        self.assertTrue(gerar_pdf_solicitacao(d).startswith(b"%PDF"))

    def test_normalizar_registro_antigo(self):
        antigo = {"Solicitante": "X", "Valor_Final": 100.0}
        tabela = [{"Item": "ALMOÇO", "Total (R$)": "R$ 62.00"},
                  {"Item": "CAFÉ", "Total (R$)": "R$ 38.00"}]
        d = normalizar(antigo, "X (CARGO)", tabela, carimbo="10/03/2025 09:00:00")
        self.assertEqual(d["Valor_Passageiros"], 100.0)
        self.assertEqual(d["Valor_Motorista"], 0.0)
        self.assertEqual(d["Data_Emissao"], "10/03/2025")


if __name__ == "__main__":
    unittest.main()
