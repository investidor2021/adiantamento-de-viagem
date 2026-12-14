"""Parâmetros legais e financeiros do cálculo.

Os valores abaixo são os PADRÕES do sistema. Se a planilha tiver a aba
"Parametros" (colunas: Item | Valor | Explicação), os valores de lá substituem
estes. Assim, uma mudança de UFM ou de lei não exige mexer no código.

Na planilha, cada linha é reconhecida pelo NOME do item (coluna A), sem
diferenciar maiúsculas/minúsculas nem acentos. Linhas com nomes desconhecidos
(títulos de seção, anotações) são ignoradas.
"""
from __future__ import annotations

import re
import unicodedata

# Seções, na ordem em que aparecem na aba Parametros:
# chave interna -> (valor padrão, nome na planilha, explicação)
SECOES: list[tuple[str, dict[str, tuple[float, str, str]]]] = [
    ("MOTORISTA DESIGNADO - Lei Municipal nº 5.262/2026", {
        "UFM": (4.50, "Valor da UFM (R$)",
                "Valor em reais da Unidade Fiscal do Município vigente (art. 14)"),
        "MOT_LIMITE_POP_GRUPO_II": (200000, "Motorista - População limite do Grupo I",
                                    "Destino com população ACIMA deste número é Grupo II"),
        "MOT_G1_CAFE_UFM": (4, "Motorista Grupo I - Café (qtd. de UFM)",
                            "Destinos até o limite de população"),
        "MOT_G1_ALMOCO_UFM": (9, "Motorista Grupo I - Almoço (qtd. de UFM)", ""),
        "MOT_G1_JANTAR_UFM": (9, "Motorista Grupo I - Jantar (qtd. de UFM)", ""),
        "MOT_G1_TETO_UFM": (22, "Motorista Grupo I - Teto diário (qtd. de UFM)",
                            "Máximo por dia somando café + almoço + jantar"),
        "MOT_G2_CAFE_UFM": (5, "Motorista Grupo II - Café (qtd. de UFM)",
                            "Destinos acima do limite de população"),
        "MOT_G2_ALMOCO_UFM": (13, "Motorista Grupo II - Almoço (qtd. de UFM)", ""),
        "MOT_G2_JANTAR_UFM": (13, "Motorista Grupo II - Jantar (qtd. de UFM)", ""),
        "MOT_G2_TETO_UFM": (31, "Motorista Grupo II - Teto diário (qtd. de UFM)",
                            "Máximo por dia somando café + almoço + jantar"),
    }),
    ("DEMAIS SERVIDORES - Lei nº 4.297/2018 e Portaria 303/2018 (R$ por pessoa)", {
        "GP_CAFE": (20.0, "Grande Porte - Café (R$)", ""),
        "GP_ALMOCO": (55.0, "Grande Porte - Almoço (R$)", ""),
        "GP_JANTAR": (55.0, "Grande Porte - Jantar (R$)", ""),
        "GP_PERNOITE": (190.0, "Grande Porte - Hospedagem por noite (R$)",
                        "Também usado na hospedagem do motorista"),
        "MP_CAFE": (18.0, "Médio Porte - Café (R$)", ""),
        "MP_ALMOCO": (40.0, "Médio Porte - Almoço (R$)", ""),
        "MP_JANTAR": (40.0, "Médio Porte - Jantar (R$)", ""),
        "MP_PERNOITE": (140.0, "Médio Porte - Hospedagem por noite (R$)", ""),
        "PP_CAFE": (15.0, "Pequeno Porte - Café (R$)", ""),
        "PP_ALMOCO": (31.0, "Pequeno Porte - Almoço (R$)", ""),
        "PP_JANTAR": (31.0, "Pequeno Porte - Jantar (R$)", ""),
        "PP_PERNOITE": (100.0, "Pequeno Porte - Hospedagem por noite (R$)", ""),
    }),
    ("OUTRAS DESPESAS", {
        "VALOR_KM": (0.80, "Carro próprio - Valor por km rodado (R$)", ""),
        "ACRESCIMO_ROTA": (20, "Carro próprio - Margem sobre a rota (%)",
                           "Acréscimo sobre a distância calculada pelo mapa. Ex.: 20 = +20%"),
        "INESPERADA_MULT_ALMOCO": (3, "Despesa inesperada - Quantidade de almoços",
                                   "Despesa inesperada = este número x valor do almoço do porte"),
    }),
]

PADROES: dict[str, tuple[float, str, str]] = {k: v for _, itens in SECOES for k, v in itens.items()}


def _normalizar_nome(s: str) -> str:
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().upper()


# nome legível (ou a chave interna, para compatibilidade) -> chave interna
_POR_NOME = {}
for _k, (_v, _nome, _d) in PADROES.items():
    _POR_NOME[_normalizar_nome(_nome)] = _k
    _POR_NOME[_k] = _k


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
        self.valores = {k: v for k, (v, _, _) in PADROES.items()}
        self.origem = {k: "padrão do sistema" for k in PADROES}
        for k, v in (sobrescritos or {}).items():
            if k in self.valores and v is not None:
                self.valores[k] = float(v)
                self.origem[k] = "planilha"

    def __getitem__(self, chave: str) -> float:
        return self.valores[chave]

    @classmethod
    def de_linhas(cls, linhas: list[list[str]]) -> "Parametros":
        """Monta a partir das linhas da aba Parametros (Item, Valor, ...)."""
        sobrescritos = {}
        for linha in linhas:
            if len(linha) < 2:
                continue
            chave = _POR_NOME.get(_normalizar_nome(linha[0]))
            if chave:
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
        linhas = [["Item", "Valor", "Explicação"]]
        for titulo, itens in SECOES:
            linhas.append(["", "", ""])
            linhas.append([f"=== {titulo} ===", "", ""])
            for k, (_, nome, desc) in itens.items():
                linhas.append([nome, self.valores[k], desc])
        return linhas

    def tabela_legivel(self) -> list[tuple[str, float, str]]:
        """(nome legível, valor, origem) para exibir no app."""
        return [(nome, self.valores[k], self.origem[k]) for k, (_, nome, _) in PADROES.items()]
