"""Geração dos PDFs (fpdf2). Fontes padrão do PDF aceitam acentos do português."""
from __future__ import annotations

import os
from datetime import date, datetime

from fpdf import FPDF
from fpdf.enums import XPos, YPos

from core.calculo import fmt_brl
from core.parametros import parse_numero

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BRASAO = os.path.join(RAIZ, "assets", "brasao.jpg")

MUNICIPIO = "PREFEITURA MUNICIPAL DE VARGEM GRANDE DO SUL"
CNPJ = "CNPJ: 46.248.837/0001-55"
CIDADE = "Vargem Grande do Sul"
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
         "agosto", "setembro", "outubro", "novembro", "dezembro"]

FUND_MOTORISTA_PDF = "LEI MUNICIPAL Nº 5.262, DE 28 DE JULHO DE 2026."
FUND_GERAL_PDF = "LEI Nº 4.297/2018 E PORTARIA 303, DE 15 DE MARÇO DE 2018."

TITULO_SERVICO = "ADIANTAMENTO VIAGEM - SERVIÇO/TREINAMENTO"
TITULO_MOTORISTA = "ADIANTAMENTO VIAGEM - MOTORISTA DESIGNADO"


def _t(texto) -> str:
    """Garante texto compatível com as fontes padrão (latin-1)."""
    s = str(texto).replace("—", "-").replace("–", "-").replace("•", "-")
    return s.encode("latin-1", "replace").decode("latin-1")


def separar_veiculo(veiculo: str) -> tuple[str, str]:
    """'ABC1D23 - GOL 1.0' -> ('ABC1D23', 'GOL 1.0')"""
    partes = (veiculo or "").split(" - ", 1)
    if len(partes) == 2:
        return partes[0].strip(), partes[1].strip()
    return "-", (veiculo or "-").strip()


def _soma_tabela(rows: list[dict]) -> float:
    total = 0.0
    for r in rows:
        v = parse_numero(r.get("Total (R$)"))
        total += v or 0.0
    return total


def normalizar(dados: dict, str_pass: str, tabela: list, carimbo: str = "") -> dict:
    """Completa pedidos gravados por versões antigas (campos que não existiam)."""
    d = dict(dados)
    d.setdefault("Nomes_Passageiros", str_pass)
    tab_mot = d.get("Tabela_Motorista") or []
    tab_pass = d.get("Tabela_Passageiros") or []
    if not tab_mot and not tab_pass:
        tab_pass = tabela or []
    d["Tabela_Motorista"], d["Tabela_Passageiros"] = tab_mot, tab_pass
    if "Valor_Motorista" not in d:
        d["Valor_Motorista"] = _soma_tabela(tab_mot)
    if "Valor_Passageiros" not in d:
        d["Valor_Passageiros"] = _soma_tabela(tab_pass)
    if not d.get("Data_Emissao"):
        emissao = (carimbo or "")[:10]
        try:
            datetime.strptime(emissao, "%d/%m/%Y")
        except ValueError:
            emissao = date.today().strftime("%d/%m/%Y")
        d["Data_Emissao"] = emissao
    return d


def secoes(d: dict, tipo: str) -> dict:
    """Campos de cada documento: 'motorista', 'normal' ou 'completo'."""
    if tipo == "motorista":
        return {
            "titulo": TITULO_MOTORISTA,
            "solicitante": d.get("Solicitante_Motorista") or d["Solicitante"],
            "cargo": d.get("Cargo_Motorista") or d.get("Cargo_Solicitante", "MOTORISTA"),
            "valor": d["Valor_Motorista"],
            "fundamento": FUND_MOTORISTA_PDF,
            "pessoas": d.get("Nomes_Motorista") or d["Solicitante"],
            "qtd_pessoas": 1,
            "rows_mot": d["Tabela_Motorista"], "rows_pass": [],
        }
    if tipo == "normal":
        return {
            "titulo": TITULO_SERVICO,
            "solicitante": d.get("Solicitante_Normal") or d["Solicitante"],
            "cargo": d.get("Cargo_Normal") or d.get("Cargo_Solicitante", "-"),
            "valor": d["Valor_Passageiros"],
            "fundamento": FUND_GERAL_PDF,
            "pessoas": d.get("Nomes_Demais_Passageiros") or d["Nomes_Passageiros"],
            "qtd_pessoas": d.get("Qtd_Passageiros", d["Qtd_Pessoas"]),
            "rows_mot": [], "rows_pass": d["Tabela_Passageiros"],
        }
    return {
        "titulo": TITULO_SERVICO,
        "solicitante": d["Solicitante"],
        "cargo": d.get("Cargo_Solicitante", "-"),
        "valor": d["Valor_Final"],
        "fundamento": d.get("Fundamento_Legal", FUND_GERAL_PDF),
        "pessoas": d["Nomes_Passageiros"],
        "qtd_pessoas": d["Qtd_Pessoas"],
        "rows_mot": d["Tabela_Motorista"], "rows_pass": d["Tabela_Passageiros"],
    }


class _PDF(FPDF):
    def __init__(self, titulo: str):
        super().__init__(format="A4")
        self.titulo = titulo
        self.set_auto_page_break(True, margin=15)

    def header(self):
        if os.path.exists(BRASAO):
            try:
                self.image(BRASAO, 10, 8, 25)
            except Exception:
                pass
        self.set_font("helvetica", "B", 14)
        self.cell(28)
        self.cell(0, 8, _t(self.titulo), align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.set_font("helvetica", "", 11)
        self.cell(28)
        self.cell(0, 6, "PREFEITURA MUNICIPAL", align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.ln(10)

    # helpers ---------------------------------------------------------------
    def linha(self, texto: str, h: float = 6, align: str = "L"):
        self.multi_cell(0, h, _t(texto), align=align, new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    def rotulo(self, rotulo: str, valor: str, h: float = 6):
        """'Rótulo:' em negrito seguido do valor (com quebra automática)."""
        self.set_font("helvetica", "B", self.font_size_pt)
        w = self.get_string_width(_t(rotulo + " ")) + 1
        self.cell(w, h, _t(rotulo))
        self.set_font("helvetica", "", self.font_size_pt)
        self.multi_cell(0, h, _t(valor), align="L", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    def separador(self):
        self.ln(2)
        x2 = self.w - self.r_margin
        self.line(self.l_margin, self.get_y(), x2, self.get_y())
        self.ln(2)

    def assinatura(self, nome: str, w: float | None = None):
        w = w or (self.w - self.l_margin - self.r_margin)
        self.cell(w, 6, "_" * 42, align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.cell(w, 5, _t(nome), align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)


def _data_extenso(data_ddmmaaaa: str) -> str:
    dt = datetime.strptime(data_ddmmaaaa, "%d/%m/%Y")
    return f"{CIDADE}, {dt.day} de {MESES[dt.month - 1]} de {dt.year}"


def _numero(d: dict) -> str:
    ano = d["Data_Emissao"][-4:]
    num = str(d.get("Numero_Adiantamento") or "").strip()
    return f"Nº {num} / {ano}" if num else f"--- / {ano}"


def _bloco_viagem(pdf: _PDF, d: dict):
    placa, modelo = separar_veiculo(d["Veiculo"])
    pdf.rotulo("Veículo:", f"{modelo}     Placa: {placa}")
    pdf.rotulo("Saída:", f"{d['Data_Saida']} às {d['Hora_Saida']}     "
                         f"Chegada: {d['Data_Retorno']} às {d['Hora_Retorno']}")


def _tabela(pdf: _PDF, rows: list[dict], titulo: str, colunas: list[str], largura: float):
    if not rows:
        return
    n = max(1, len(colunas))
    fs = 8 if n <= 12 else 7 if n <= 20 else 6
    w_item = 40 if largura < 200 else 50
    w_total, w_unit = 26, 26
    w_dia = max(5.0, (largura - w_item - w_total - w_unit) / n)

    pdf.set_font("helvetica", "B", 9)
    pdf.cell(0, 6, _t(titulo), new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_fill_color(220, 220, 220)
    pdf.set_font("helvetica", "B", fs)
    pdf.cell(w_item, 7, "Item", border=1, align="C", fill=True)
    for c in colunas:
        pdf.cell(w_dia, 7, _t(c), border=1, align="C", fill=True)
    pdf.cell(w_total, 7, "Total (R$)", border=1, align="C", fill=True)
    pdf.cell(w_unit, 7, "Por P./dia", border=1, align="C", fill=True,
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("helvetica", "", fs)
    for r in rows:
        pdf.cell(w_item, 7, _t(r.get("Item", "")), border=1)
        for c in colunas:
            pdf.cell(w_dia, 7, _t(str(r.get(c, "-")).replace("R$ ", "")), border=1, align="C")
        pdf.cell(w_total, 7, _t(r.get("Total (R$)", "-")), border=1, align="C")
        pdf.cell(w_unit, 7, _t(r.get("Por Pessoa/dia", "-")), border=1, align="C",
                 new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(4)


def gerar_pdf_adiantamento(d: dict, colunas_dias: list[str], tipo: str = "completo") -> bytes:
    """d deve vir de normalizar()."""
    s = secoes(d, tipo)
    pdf = _PDF(s["titulo"])

    # ---------------- Folha 1: requisição ----------------
    pdf.add_page()
    pdf.ln(12)
    pdf.set_font("helvetica", "", 10)
    pdf.linha(f"   {_numero(d)}")
    pdf.rotulo("Solicitante:", s["solicitante"])
    pdf.rotulo("Cargo:", s["cargo"])
    pdf.rotulo("Departamento/Setor:", d.get("Setor_Solicitante") or "-")
    pdf.separador()
    pdf.set_font("helvetica", "B", 12)
    pdf.linha(f"VALOR: {fmt_brl(s['valor'])}")
    pdf.set_font("helvetica", "", 10)
    pdf.separador()
    pdf.rotulo("FUNDAMENTO LEGAL:", s["fundamento"])
    pdf.rotulo("Destino:", d["Destino"])
    pdf.rotulo("Finalidade:", d["Finalidade"])
    pdf.rotulo("Data/Período:", f"{d['Data_Saida']} a {d['Data_Retorno']}")
    pdf.separador()
    _bloco_viagem(pdf, d)
    pdf.separador()
    pdf.rotulo("Quantidade de Pessoas, Nomes e Cargos:", f"{s['qtd_pessoas']} - {s['pessoas']}")
    pdf.separador()
    pdf.linha(_data_extenso(d["Data_Emissao"]))

    pdf.ln(15)
    pdf.cell(95, 6, "_" * 40, align="C")
    pdf.cell(95, 6, "_" * 40, align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.cell(95, 5, "Atendente", align="C")
    pdf.cell(95, 5, "Solicitante", align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(12)
    pdf.assinatura("Departamento de Finanças")
    pdf.ln(12)
    pdf.set_font("helvetica", "B", 10)
    pdf.linha("Conclusão do Controle Interno:")
    pdf.set_font("helvetica", "", 10)
    for _ in range(3):
        pdf.cell(0, 8, "_" * 92, new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    # ---------------- Folha 2: planilha de valores ----------------
    orient = "P" if len(colunas_dias) <= 6 else "L"
    pdf.add_page(orientation=orient)
    largura = pdf.w - pdf.l_margin - pdf.r_margin
    pdf.set_font("helvetica", "B", 12)
    pdf.linha(MUNICIPIO, align="C")
    pdf.set_font("helvetica", "", 10)
    pdf.linha(CNPJ, align="C")
    if d.get("Numero_Adiantamento"):
        pdf.linha(f"Adiantamento {_numero(d)}", align="C")
    pdf.ln(4)
    pdf.rotulo("Responsável:", s["solicitante"])
    pdf.rotulo("Destino:", d["Destino"])
    pdf.rotulo("Data da Viagem:", f"{d['Data_Saida']} a {d['Data_Retorno']}")
    _bloco_viagem(pdf, d)
    pdf.separador()

    if s["rows_mot"]:
        _tabela(pdf, s["rows_mot"], "PLANILHA 1: DIÁRIA - MOTORISTA DESIGNADO (LEI Nº 5.262/2026)",
                colunas_dias, largura)
    if s["rows_pass"]:
        tit = ("PLANILHA 2: ALIMENTAÇÃO E DESPESAS - DEMAIS INTEGRANTES (LEI Nº 4.297/2018)"
               if s["rows_mot"] else "SEGUEM OS VALORES REFERENTES À ALIMENTAÇÃO E DESPESAS:")
        _tabela(pdf, s["rows_pass"], tit, colunas_dias, largura)

    pdf.ln(2)
    pdf.set_font("helvetica", "B", 12)
    pdf.linha(f"TOTAL: {fmt_brl(s['valor'])}", h=8)
    pdf.set_font("helvetica", "", 10)
    pdf.linha(f"Número de Pessoas: {s['qtd_pessoas']}")
    pdf.ln(12)
    pdf.linha("Ciente em ____/____/____", align="C")
    pdf.ln(12)
    pdf.assinatura(s["solicitante"], largura)
    return bytes(pdf.output())


def gerar_pdf_solicitacao(d: dict) -> bytes:
    pdf = _PDF("SOLICITAÇÃO DE ADIANTAMENTO DE VIAGEM")
    pdf.add_page()
    pdf.ln(12)
    pdf.set_font("helvetica", "", 10)
    pdf.rotulo("Solicitante:", d["Solicitante"])
    pdf.rotulo("Cargo:", d.get("Cargo_Solicitante") or "-")
    pdf.rotulo("Departamento/Setor:", d.get("Setor_Solicitante") or "-")
    pdf.separador()
    pdf.rotulo("Destino:", d["Destino"])
    pdf.rotulo("Finalidade da Viagem:", d["Finalidade"])
    pdf.rotulo("Período:", f"{d['Data_Saida']} a {d['Data_Retorno']}")
    pdf.separador()
    _bloco_viagem(pdf, d)
    pdf.rotulo("Passageiros Acompanhantes:", d.get("Nomes_Passageiros") or "Nenhum")
    pdf.separador()
    pdf.ln(10)
    pdf.set_font("helvetica", "I", 10)
    pdf.linha("Declaro ter ciência de que esta ficha é apenas uma SOLICITAÇÃO PRÉVIA, estando "
              "sujeita à aprovação da chefia e ao cálculo final pelo Departamento de Finanças.",
              align="C")
    pdf.set_font("helvetica", "", 10)
    pdf.ln(30)
    pdf.assinatura("Assinatura do Solicitante")
    pdf.ln(20)
    pdf.assinatura("Assinatura da Chefia Imediata (Aprovação)")
    return bytes(pdf.output())
