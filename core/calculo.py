"""Cálculo do adiantamento de viagem - funções puras (sem Streamlit / Google).

Duas regras convivem:
  * Motorista designado (condutor cujo cargo contém "MOTORISTA"):
    Lei Municipal nº 5.262/2026 - valores em UFM, por grupo populacional.
  * Demais integrantes: Lei nº 4.297/2018 + Portaria 303/2018 - valores
    fixos por porte do município (GP/MP/PP), multiplicados pelo nº de pessoas.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta

from core.parametros import Parametros

FUND_MOTORISTA = "LEI MUNICIPAL Nº 5.262/2026"
FUND_GERAL = "LEI Nº 4.297/2018 E PORTARIA 303/2018"

# --- Lei 5.262/2026, art. 3º, §3º e §5º ---
MOT_CAFE_SAIDA_ATE = time(6, 30)        # café: saída até 06h30
MOT_ALMOCO_INICIO = time(11, 30)        # almoço: cobrir todo o intervalo
MOT_ALMOCO_FIM = time(13, 30)           #         11h30 - 13h30
MOT_JANTAR_RETORNO_APOS = time(19, 30)  # jantar: retorno APÓS 19h30
MOT_DURACAO_MINIMA_CAFE = timedelta(hours=4)  # §5º: < 4h só almoço/jantar

# --- Regra geral (Lei 4.297/2018) - mantida igual à versão anterior ---
GER_SAIDA_SEM_CAFE = time(7, 0)      # saindo a partir das 07h00 não há café
GER_SAIDA_SEM_ALMOCO = time(14, 0)
GER_SAIDA_SEM_JANTAR = time(21, 0)
GER_RETORNO_SEM_CAFE = time(7, 0)    # voltando até 07h00 não há café
GER_RETORNO_SEM_ALMOCO = time(11, 30)  # voltando antes das 11h30 não há almoço
GER_RETORNO_SEM_JANTAR = time(19, 0)   # voltando até 19h00 não há jantar


def fmt_brl(valor: float) -> str:
    """1234.5 -> 'R$ 1.234,50'"""
    s = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


@dataclass
class Linha:
    item: str
    total: float
    por_dia: list[float] | None = None  # None = despesa sem divisão por dia
    unitario: float | None = None

    def to_row(self, colunas_dias: list[str]) -> dict:
        row = {"Item": self.item}
        for i, d in enumerate(colunas_dias):
            v = self.por_dia[i] if self.por_dia else 0.0
            row[d] = fmt_brl(v) if v > 0 else "-"
        row["Total (R$)"] = fmt_brl(self.total)
        row["Por Pessoa/dia"] = fmt_brl(self.unitario) if self.unitario else "-"
        return row


@dataclass
class Viagem:
    d_saida: date
    h_saida: time | None
    d_retorno: date
    h_retorno: time | None
    condutor_motorista: bool      # o solicitante/condutor é motorista?
    qtd_pessoas: int              # total, incluindo o condutor
    porte: str                    # GP / MP / PP
    populacao: int
    hospedagem: bool = False
    inesperada: bool = False
    combustivel: float = 0.0
    pedagio: float = 0.0
    estacionamento: float = 0.0
    km_rodado: float = 0.0        # carro próprio (ida e volta, já com margem)
    carro_proprio: bool = False


@dataclass
class Resultado:
    colunas_dias: list[str]
    grupo_motorista: str
    porte: str
    qtd_regra_geral: int
    linhas_motorista: list[Linha] = field(default_factory=list)
    linhas_geral: list[Linha] = field(default_factory=list)   # refeições demais
    linhas_extras: list[Linha] = field(default_factory=list)  # combustível etc.
    qtd: dict = field(default_factory=dict)       # cafe/almoco/jantar/pernoite
    valores: dict = field(default_factory=dict)   # idem, R$ (equipe toda)
    v_motorista: float = 0.0
    v_geral_refeicoes: float = 0.0
    v_extras: float = 0.0
    valor_carro: float = 0.0
    valor_inesperado: float = 0.0

    @property
    def v_normal(self) -> float:
        """Valor do adiantamento 'normal' (Lei 4.297): refeições dos demais + despesas."""
        return self.v_geral_refeicoes + self.v_extras

    @property
    def valor_final(self) -> float:
        return self.v_motorista + self.v_normal

    @property
    def fundamentos(self) -> list[str]:
        f = []
        if self.linhas_motorista:
            f.append(FUND_MOTORISTA)
        if self.linhas_geral or self.linhas_extras:
            f.append(FUND_GERAL)
        return f


def validar(v: Viagem, finalidade: str = "") -> list[str]:
    erros = []
    if not finalidade.strip():
        erros.append("Preencha a Finalidade da Viagem.")
    if v.h_saida is None or v.h_retorno is None:
        erros.append("Preencha os Horários de Saída e de Retorno.")
    if v.d_retorno < v.d_saida:
        erros.append("A Data de Retorno não pode ser anterior à Data de Saída.")
    elif v.h_saida and v.h_retorno and v.d_retorno == v.d_saida and v.h_retorno <= v.h_saida:
        erros.append("No mesmo dia, o Horário de Retorno precisa ser depois do Horário de Saída.")
    if v.qtd_pessoas < 1:
        erros.append("Informe ao menos uma pessoa.")
    return erros


def _refeicoes_motorista(i: int, ultimo: int, v: Viagem) -> tuple[bool, bool, bool]:
    primeiro_dia, ultimo_dia = i == 0, i == ultimo
    inicio = v.h_saida if primeiro_dia else time(0, 0)
    duracao = datetime.combine(v.d_retorno, v.h_retorno) - datetime.combine(v.d_saida, v.h_saida)

    if primeiro_dia:
        cafe = v.h_saida <= MOT_CAFE_SAIDA_ATE and duracao >= MOT_DURACAO_MINIMA_CAFE
    else:
        cafe = True  # já amanheceu em viagem
    # almoço só se o período do dia cobrir integralmente 11h30-13h30
    cobre_inicio = inicio <= MOT_ALMOCO_INICIO
    cobre_fim = (v.h_retorno >= MOT_ALMOCO_FIM) if ultimo_dia else True
    almoco = cobre_inicio and cobre_fim
    jantar = (v.h_retorno > MOT_JANTAR_RETORNO_APOS) if ultimo_dia else True
    return cafe, almoco, jantar


def _refeicoes_geral(i: int, ultimo: int, v: Viagem) -> tuple[bool, bool, bool]:
    cafe = almoco = jantar = True
    if i == 0:
        if v.h_saida >= GER_SAIDA_SEM_CAFE:
            cafe = False
        if v.h_saida >= GER_SAIDA_SEM_ALMOCO:
            almoco = False
        if v.h_saida >= GER_SAIDA_SEM_JANTAR:
            jantar = False
    if i == ultimo:
        if v.h_retorno <= GER_RETORNO_SEM_CAFE:
            cafe = False
        if v.h_retorno < GER_RETORNO_SEM_ALMOCO:
            almoco = False
        if v.h_retorno <= GER_RETORNO_SEM_JANTAR:
            jantar = False
    return cafe, almoco, jantar


def calcular(v: Viagem, p: Parametros) -> Resultado:
    erros = validar(v, finalidade="-")
    if erros:
        raise ValueError(" ".join(erros))

    porte = v.porte if v.porte in ("GP", "MP", "PP") else "PP"
    grupo = p.grupo_motorista(v.populacao)
    taxa_mot = p.taxas_motorista(grupo)
    taxa_ger = p.taxas_geral(porte)

    n_dias = (v.d_retorno - v.d_saida).days
    colunas = [(v.d_saida + timedelta(days=i)).strftime("%d/%m") for i in range(n_dias + 1)]
    qtd_geral = v.qtd_pessoas - 1 if v.condutor_motorista else v.qtd_pessoas

    itens = ("cafe", "almoco", "jantar", "pernoite")
    nomes = {"cafe": "CAFÉ", "almoco": "ALMOÇO", "jantar": "JANTAR", "pernoite": "HOSPEDAGEM"}
    mot = {k: [] for k in itens}
    ger = {k: [] for k in itens}
    qtd = {k: 0 for k in itens}

    for i in range(n_dias + 1):
        pernoite = v.hospedagem and i != n_dias

        if v.condutor_motorista:
            c, a, j = _refeicoes_motorista(i, n_dias, v)
            vals = {
                "cafe": taxa_mot["cafe"] if c else 0.0,
                "almoco": taxa_mot["almoco"] if a else 0.0,
                "jantar": taxa_mot["jantar"] if j else 0.0,
            }
            # teto diário do Anexo I (alimentação)
            soma = sum(vals.values())
            if soma > taxa_mot["teto"] > 0:
                fator = taxa_mot["teto"] / soma
                vals = {k: round(x * fator, 2) for k, x in vals.items()}
            vals["pernoite"] = taxa_ger["pernoite"] if pernoite else 0.0
            for k in itens:
                mot[k].append(vals[k])
                qtd[k] += 1 if vals[k] > 0 else 0
        else:
            for k in itens:
                mot[k].append(0.0)

        if qtd_geral > 0:
            c, a, j = _refeicoes_geral(i, n_dias, v)
            flags = {"cafe": c, "almoco": a, "jantar": j, "pernoite": pernoite}
            for k in itens:
                ger[k].append(taxa_ger[k] * qtd_geral if flags[k] else 0.0)
                qtd[k] += qtd_geral if flags[k] else 0
        else:
            for k in itens:
                ger[k].append(0.0)

    unit_mot = {**taxa_mot, "pernoite": taxa_ger["pernoite"]}
    linhas_mot = [
        Linha(nomes[k], round(sum(mot[k]), 2), mot[k], unit_mot[k])
        for k in itens if sum(mot[k]) > 0
    ]
    linhas_ger = [
        Linha(nomes[k], round(sum(ger[k]), 2), ger[k], taxa_ger[k])
        for k in itens if sum(ger[k]) > 0
    ]

    valor_carro = round(v.km_rodado * p["VALOR_KM"], 2) if v.carro_proprio else 0.0
    valor_inesperado = taxa_ger["almoco"] * p["INESPERADA_MULT_ALMOCO"] if v.inesperada else 0.0
    km_txt = f"{v.km_rodado:g}".replace(".", ",")
    extras = [
        Linha("COMBUSTÍVEL", v.combustivel),
        Linha("PEDÁGIO / TÁXI / ÔNIBUS", v.pedagio),
        Linha("ESTACIONAMENTO", v.estacionamento),
        Linha(f"CARRO PRÓPRIO ({km_txt} KM)", valor_carro),
        Linha("DESPESA INESPERADA", valor_inesperado),
    ]
    linhas_extras = [l for l in extras if l.total > 0]

    valores = {k: round(sum(mot[k]) + sum(ger[k]), 2) for k in itens}
    return Resultado(
        colunas_dias=colunas,
        grupo_motorista=grupo,
        porte=porte,
        qtd_regra_geral=qtd_geral,
        linhas_motorista=linhas_mot,
        linhas_geral=linhas_ger,
        linhas_extras=linhas_extras,
        qtd=qtd,
        valores=valores,
        v_motorista=round(sum(l.total for l in linhas_mot), 2),
        v_geral_refeicoes=round(sum(l.total for l in linhas_ger), 2),
        v_extras=round(sum(l.total for l in linhas_extras), 2),
        valor_carro=valor_carro,
        valor_inesperado=valor_inesperado,
    )


def km_com_margem(km_bruto: float, p: Parametros) -> int:
    """Aplica a margem sobre a rota calculada e arredonda para dezena."""
    return int(round(km_bruto * (1 + p["ACRESCIMO_ROTA"] / 100), -1))
