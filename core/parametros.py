"""Parâmetros legais e financeiros do cálculo.

Os valores abaixo são os PADRÕES do sistema. Se a planilha tiver a aba
"Parametros" (colunas: Chave | Valor | Descrição), os valores de lá
substituem estes — assim uma mudança de UFM ou de lei não exige mexer no código.
"""
from __future__ import annotations

import re

# chave -> (valor padrão, descrição)
PADROES: dict[str, tuple[float, str]] = {
    # --- Lei Municipal 5.262/2026 (motorista designado) ---
    "UFM": (4.50, "Valor da UFM vigente (R$) - Lei 5.262/2026, art. 14"),
    "MOT_LIMITE_POP_GRUPO_II": (200000, "Destinos com população ACIMA deste número são Grupo II"),
    "MOT_G1_CAFE_UFM": (4, "Grupo I - Café da manhã (em UFM)"),
    "MOT_G1_ALMOCO_UFM": (9, "Grupo I - Almoço (em UFM)"),
    "MOT_G1_JANTAR_UFM": (9, "Grupo I - Jantar (em UFM)"),
    "MOT_G1_TETO_UFM": (22, "Grupo I - Teto diário (em UFM)"),
    "MOT_G2_CAFE_UFM": (5, "Grupo II - Café da manhã (em UFM)"),
    "MOT_G2_ALMOCO_UFM": (13, "Grupo II - Almoço (em UFM)"),
    "MOT_G2_JANTAR_UFM": (13, "Grupo II - Jantar (em UFM)"),
    "MOT_G2_TETO_UFM": (31, "Grupo II - Teto diário (em UFM)"),
    # --- Lei 4.297/2018 + Portaria 303/2018 (demais servidores) ---
    "GP_CAFE": (20.0, "Grande Porte - Café (R$ por pessoa)"),
    "GP_ALMOCO": (55.0, "Grande Porte - Almoço (R$ por pessoa)"),
    "GP_JANTAR": (55.0, "Grande Porte - Jantar (R$ por pessoa)"),
    "GP_PERNOITE": (190.0, "Grande Porte - Hospedagem (R$ por pessoa/noite)"),
    "MP_CAFE": (18.0, "Médio Porte - Café (R$ por pessoa)"),
    "MP_ALMOCO": (40.0, "Médio Porte - Almoço (R$ por pessoa)"),
    "MP_JANTAR": (40.0, "Médio Porte - Jantar (R$ por pessoa)"),
    "MP_PERNOITE": (140.0, "Médio Porte - Hospedagem (R$ por pessoa/noite)"),
    "PP_CAFE": (15.0, "Pequeno Porte - Café (R$ por pessoa)"),
    "PP_ALMOCO": (31.0, "Pequeno Porte - Almoço (R$ por pessoa)"),
    "PP_JANTAR": (31.0, "Pequeno Porte - Jantar (R$ por pessoa)"),
    "PP_PERNOITE": (100.0, "Pequeno Porte - Hospedagem (R$ por pessoa/noite)"),
    # --- Outras despesas ---
    "VALOR_KM": (0.80, "Reembolso por km rodado com carro próprio (R$)"),
    "ACRESCIMO_ROTA": (0.20, "Margem sobre a rota calculada (0,20 = 20%)"),
    "INESPERADA_MULT_ALMOCO": (3, "Despesa inesperada = N x almoço do porte"),
}


def parse_numero(valor) -> float | None:
    """Converte '4,50', 'R$ 1.234,56', '1234.56', 200000 etc. em float."""
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = re.sub(r"[^\d,.\-]", "", str(valor))
    if not s:
        return None
    if "," in s:  # formato brasileiro: ponto = milhar, vírgula = decimal
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1:  # 200.000.000 -> milhar
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


class Parametros:
    def __init__(self, sobrescritos: dict[str, float] | None = None):
        self.valores = {k: v for k, (v, _) in PADROES.items()}
        self.origem = {k: "padrão do sistema" for k in PADROES}
        for k, v in (sobrescritos or {}).items():
            if k in self.valores and v is not None:
                self.valores[k] = float(v)
                self.origem[k] = "planilha"

    def __getitem__(self, chave: str) -> float:
        return self.valores[chave]

    @classmethod
    def de_linhas(cls, linhas: list[list[str]]) -> "Parametros":
        """Monta a partir das linhas da aba Parametros (Chave, Valor, ...)."""
        sobrescritos = {}
        for linha in linhas:
            if len(linha) < 2:
                continue
            chave = str(linha[0]).strip().upper()
            if chave in PADROES:
                sobrescritos[chave] = parse_numero(linha[1])
        return cls(sobrescritos)

    def taxas_geral(self, porte: str) -> dict[str, float]:
        porte = porte if porte in ("GP", "MP", "PP") else "PP"
        return {
            "cafe": self[f"{porte}_CAFE"],
            "almoco": self[f"{porte}_ALMOCO"],
            "jantar": self[f"{porte}_JANTAR"],
            "pernoite": self[f"{porte}_PERNOITE"],
        }

    def grupo_motorista(self, populacao: int) -> str:
        return "GRUPO II" if populacao > self["MOT_LIMITE_POP_GRUPO_II"] else "GRUPO I"

    def taxas_motorista(self, grupo: str) -> dict[str, float]:
        g = "G2" if grupo == "GRUPO II" else "G1"
        ufm = self["UFM"]
        return {
            "cafe": self[f"MOT_{g}_CAFE_UFM"] * ufm,
            "almoco": self[f"MOT_{g}_ALMOCO_UFM"] * ufm,
            "jantar": self[f"MOT_{g}_JANTAR_UFM"] * ufm,
            "teto": self[f"MOT_{g}_TETO_UFM"] * ufm,
        }

    def linhas_para_planilha(self) -> list[list]:
        linhas = [["Chave", "Valor", "Descrição"]]
        for k, (_, desc) in PADROES.items():
            linhas.append([k, self.valores[k], desc])
        return linhas
