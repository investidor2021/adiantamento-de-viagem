"""App das Finanças: cálculo, gravação e reimpressão de adiantamentos de viagem."""
from __future__ import annotations

import hashlib
import html
import json
from datetime import date, datetime

import pandas as pd
import streamlit as st

from core import auth, rota, sheets
from core.calculo import (FUND_GERAL, FUND_MOTORISTA, Viagem, calcular, fmt_brl,
                          km_com_margem, validar)
from core.parametros import parse_numero
from core.pdf import gerar_pdf_adiantamento, normalizar, secoes

st.set_page_config(page_title="Adiantamento de Viagem", page_icon="🚗", layout="wide")

ABAS = ["📝 NOVO ADIANTAMENTO", "📥 SOLICITAÇÕES PENDENTES", "🖨️ REIMPRIMIR"]
STATUS = "APROVADO"


# ============================================================ utilidades UI
@st.cache_data(show_spinner=False)
def pdf_bytes(dados_json: str, colunas_json: str, tipo: str) -> bytes:
    return gerar_pdf_adiantamento(json.loads(dados_json), json.loads(colunas_json), tipo)


def _assinatura(dados: dict) -> str:
    return hashlib.sha256(json.dumps(dados, sort_keys=True, default=str).encode()).hexdigest()


def _tabela_html(rows: list[dict], titulo: str, colunas: list[str]) -> str:
    if not rows:
        return ""
    e = html.escape
    th = "".join(f'<th style="border:1px solid #ddd;padding:8px">{e(c)}</th>' for c in colunas)
    corpo = ""
    for r in rows:
        tds = "".join(f'<td style="border:1px solid #ddd;padding:6px;text-align:center">'
                      f'{e(str(r.get(c, "-")))}</td>' for c in colunas)
        corpo += (f'<tr><td style="border:1px solid #ddd;padding:6px;font-weight:bold">'
                  f'{e(r.get("Item", ""))}</td>{tds}'
                  f'<td style="border:1px solid #ddd;padding:6px;text-align:center;'
                  f'background:#fff1e6"><b>{e(r.get("Total (R$)", "-"))}</b></td>'
                  f'<td style="border:1px solid #ddd;padding:6px;text-align:center">'
                  f'{e(r.get("Por Pessoa/dia", "-"))}</td></tr>')
    return (f'<h4 style="color:#2e86c1;margin:16px 0 8px">📌 {e(titulo)}</h4>'
            f'<table style="width:100%;border-collapse:collapse;font-size:13px">'
            f'<thead><tr style="background:#f8f9fa">'
            f'<th style="border:1px solid #ddd;padding:8px;text-align:left">Item</th>{th}'
            f'<th style="border:1px solid #ddd;padding:8px;background:#fff1e6">Total</th>'
            f'<th style="border:1px solid #ddd;padding:8px">Por Pessoa/dia</th>'
            f'</tr></thead><tbody>{corpo}</tbody></table>')


def renderizar_ficha(d: dict, colunas: list[str]):
    """d já normalizado. Mostra a ficha na tela."""
    e = html.escape
    s = secoes(d, "completo")
    tabelas = _tabela_html(s["rows_mot"], "Planilha 1: Diária - Motorista Designado "
                           "(Lei Municipal nº 5.262/2026)", colunas)
    tabelas += _tabela_html(s["rows_pass"],
                            "Planilha 2: Alimentação e Despesas - Demais Integrantes "
                            "(Lei nº 4.297/2018)" if s["rows_mot"] else "Alimentação e Despesas",
                            colunas)
    num = f"Nº {e(str(d['Numero_Adiantamento']))} / {d['Data_Emissao'][-4:]}" \
        if d.get("Numero_Adiantamento") else ""
    st.markdown(f"""
<div style="border:1px solid #ccc;padding:24px;border-radius:8px;background:#fff;color:#111">
<h3 style="text-align:center;margin-bottom:2px">ADIANTAMENTO VIAGEM - SERVIÇO/TREINAMENTO</h3>
<p style="text-align:center;font-size:13px;color:#666;margin-top:0">PREFEITURA MUNICIPAL<br>{num}</p>
<table style="width:100%;font-size:15px;border:none"><tr>
<td style="width:50%;vertical-align:top">
<b>Solicitante:</b> {e(d['Solicitante'])}<br>
<b>Cargo:</b> {e(d.get('Cargo_Solicitante', '-'))}<br>
<b>Departamento/Setor:</b> {e(d.get('Setor_Solicitante') or '-')}</td>
<td style="vertical-align:top">
<b>Destino:</b> {e(d['Destino'])}<br>
<b>Finalidade:</b> {e(d['Finalidade'])}<br>
<b>Veículo/Placa:</b> {e(d['Veiculo'])}</td></tr></table>
<div style="background:#f8f9fa;padding:12px;border-radius:6px;margin-top:12px">
<b style="color:#2e86c1">Fundamento Legal:</b> {e(d.get('Fundamento_Legal', ''))}<br>
<b>Saída:</b> {e(d['Data_Saida'])} às {e(d['Hora_Saida'])} &nbsp;|&nbsp;
<b>Chegada:</b> {e(d['Data_Retorno'])} às {e(d['Hora_Retorno'])}<br>
<b>Pessoas ({d['Qtd_Pessoas']}):</b> <i>{e(d['Nomes_Passageiros'])}</i></div>
{tabelas}
<h2 style="text-align:right;color:#0056b3">TOTAL A REPASSAR: {fmt_brl(d['Valor_Final'])}</h2>
</div>""", unsafe_allow_html=True)


def botoes_pdf(d: dict, colunas: list[str], chave: str):
    dj = json.dumps(d, default=str)
    cj = json.dumps(colunas)
    num = str(d.get("Numero_Adiantamento") or "SN")
    docs = []
    if d["Valor_Motorista"] > 0:
        docs.append(("motorista", f"🚚 PDF Motorista ({fmt_brl(d['Valor_Motorista'])})"))
    if d["Valor_Passageiros"] > 0:
        docs.append(("normal", f"👥 PDF Adiant. Normal ({fmt_brl(d['Valor_Passageiros'])})"))
    if len(docs) != 1:  # unificado só faz sentido com 2 documentos (ou nenhum valor)
        docs.append(("completo", f"📄 PDF Unificado ({fmt_brl(d['Valor_Final'])})"))
    cols = st.columns(len(docs))
    for col, (tipo, rotulo) in zip(cols, docs):
        col.download_button(rotulo, data=pdf_bytes(dj, cj, tipo),
                            file_name=f"Adiantamento_{num}_{tipo}.pdf", mime="application/pdf",
                            key=f"{chave}_{tipo}", type="primary", width="stretch")


def _parse_data(s: str):
    try:
        return datetime.strptime(s.strip()[:10], "%d/%m/%Y").date()
    except (ValueError, AttributeError):
        return None


def _parse_hora(s: str):
    for fmt in ("%H:%M", "%H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt).time()
        except (ValueError, AttributeError):
            pass
    return None


# ================================================================== início
usuario = auth.exigir_login()
st.title("🚗 Sistema de Adiantamento de Viagem")

try:
    df_cid, df_pes, df_veic, avisos = sheets.carregar_cadastros()
    params, tem_aba_param = sheets.carregar_parametros()
except Exception as ex:
    st.error(f"⚠️ Não foi possível carregar os dados da planilha: {ex}")
    st.stop()
for a in avisos:
    st.warning(f"⚠️ {a}")

lista_pessoas = sorted(df_pes["Nome"].unique().tolist())
cargo_map = dict(zip(df_pes["Nome"], df_pes["Cargo"]))
setor_map = dict(zip(df_pes["Nome"], df_pes["Setor"]))
ano_atual = date.today().year

# Pré-preenchimento vindo de uma solicitação pendente (aplicado antes dos widgets)
if "prefill" in st.session_state:
    for k, v in st.session_state.pop("prefill").items():
        st.session_state[k] = v
    st.session_state.pop("pedido_atual", None)
st.session_state.setdefault("k_h_saida", None)
st.session_state.setdefault("k_h_retorno", None)
if "k_numero" not in st.session_state:
    st.session_state["k_numero"] = sheets.proximo_numero(ano_atual)

# ================================================================ sidebar
st.sidebar.header("⚙️ Cadastros Rápidos")
with st.sidebar.expander("➕ Cadastrar Funcionário"):
    with st.form("form_nova_pessoa", clear_on_submit=True):
        n_nome = st.text_input("Nome Completo (*)").strip()
        n_cargo = st.text_input("Cargo").strip()
        n_setor = st.text_input("Setor").strip()
        if st.form_submit_button("Salvar") and n_nome:
            if n_nome.upper() in (p.upper() for p in lista_pessoas):
                st.error("Já existe um cadastro com esse nome.")
            else:
                try:
                    sheets.cadastrar_pessoa(n_nome, n_cargo, n_setor)
                    st.success(f"{n_nome.upper()} cadastrado!")
                    st.rerun()
                except Exception as ex:
                    st.error(f"Erro: {ex}")

with st.sidebar.expander("🚙 Cadastrar Veículo"):
    with st.form("form_novo_veic", clear_on_submit=True):
        n_placa = st.text_input("Placa (*)").strip()
        n_modelo = st.text_input("Veículo/Modelo").strip()
        if st.form_submit_button("Salvar") and n_placa:
            try:
                sheets.cadastrar_veiculo(n_placa, n_modelo)
                st.success("Veículo cadastrado!")
                st.rerun()
            except Exception as ex:
                st.error(f"Erro: {ex}")

with st.sidebar.expander("📐 Parâmetros de cálculo"):
    df_p = pd.DataFrame(
        [(k, v, params.origem[k]) for k, v in params.valores.items()],
        columns=["Chave", "Valor", "Origem"])
    st.dataframe(df_p, hide_index=True, width="stretch")
    if tem_aba_param:
        st.caption("Para alterar, edite a aba **Parametros** da planilha (atualiza em até 5 min).")
    else:
        st.caption("Usando os valores padrão do sistema. Crie a aba **Parametros** para poder "
                   "alterar UFM e tabelas direto pela planilha.")
        if st.button("Criar aba Parametros"):
            try:
                sheets.criar_aba_parametros(params)
                st.success("Aba criada!")
                st.rerun()
            except Exception as ex:
                st.error(f"Erro: {ex}")

# =================================================================== abas
if st.session_state.pop("ir_para_novo", False):
    st.session_state["aba_ativa"] = ABAS[0]
tab_novo, tab_pend, tab_reimp = st.tabs(ABAS, key="aba_ativa", on_change="rerun")

# ------------------------------------------------------- NOVO ADIANTAMENTO
with tab_novo:
    origem = st.session_state.get("origem_solicitacao")
    if origem:
        c_o1, c_o2 = st.columns([5, 1])
        c_o1.info(f"📥 Preenchido a partir da solicitação de **{origem['solicitante']}** "
                  f"({origem['carimbo']}). Confira os dados antes de calcular.")
        if c_o2.button("Desvincular"):
            st.session_state.pop("origem_solicitacao")
            st.rerun()

    st.subheader("📍 Detalhes da Rota")
    col1, col2, col3 = st.columns([2, 2, 1])
    destino = col1.selectbox("Município de Destino", df_cid["Municipio_UF"].tolist(), key="k_destino")
    finalidade = col2.text_input("Finalidade da Viagem", key="k_finalidade")
    numero = col3.text_input("Nº Adiantamento", key="k_numero",
                             help="Sugerido automaticamente (próximo número do ano).").strip()

    st.subheader("🕒 Cronograma")
    c1, c2, c3, c4 = st.columns(4)
    d_saida = c1.date_input("Data de Saída", format="DD/MM/YYYY", key="k_d_saida")
    h_saida = c2.time_input("Horário de Saída", key="k_h_saida")
    d_retorno = c3.date_input("Data de Retorno", format="DD/MM/YYYY", key="k_d_retorno")
    h_retorno = c4.time_input("Horário de Retorno", key="k_h_retorno")

    st.subheader("👥 Equipe e Logística")
    c5, c6 = st.columns(2)
    solicitante = c5.selectbox("Solicitante/Motorista principal", lista_pessoas, key="k_solicitante")
    veiculo = c6.selectbox("Veículo", df_veic["Label"].tolist(), key="k_veiculo")
    # o solicitante não pode aparecer também como passageiro
    if solicitante in st.session_state.get("k_passageiros", []):
        st.session_state["k_passageiros"] = [p for p in st.session_state["k_passageiros"]
                                             if p != solicitante]
    passageiros = st.multiselect("Demais passageiros (opcional)",
                                 [p for p in lista_pessoas if p != solicitante], key="k_passageiros")
    qtd_pessoas = 1 + len(passageiros)
    solic_cargo = cargo_map.get(solicitante, "PASSAGEIRO")
    condutor_motorista = "MOTORISTA" in str(solic_cargo).upper()
    st.caption(f"**Total de pessoas:** {qtd_pessoas} — "
               + ("condutor é **motorista** (Lei 5.262/2026)" if condutor_motorista
                  else "todos pela regra geral (Lei 4.297/2018)"))

    st.subheader("💰 Despesas Adicionais Estimadas")
    carro_proprio = st.checkbox("🚗 Utilizar Carro Próprio? (Reembolso de km rodado)")
    placa_proprio = modelo_proprio = ""
    combustivel = pedagio = estacionamento = km_manual = 0.0
    if carro_proprio:
        st.info("💡 A quilometragem (ida e volta) é calculada automaticamente pela rota.")
        cx1, cx2, cx3, cx4 = st.columns(4)
        placa_proprio = cx1.text_input("Placa (Carro Próprio)").strip().upper()
        modelo_proprio = cx2.text_input("Modelo (Carro Próprio)").strip().upper()
        pedagio = cx3.number_input("Pedágio Estimado (R$)", min_value=0.0, step=10.0)
        estacionamento = cx4.number_input("Estacionamento (R$)", min_value=0.0, step=10.0)
        km_manual = st.number_input("Quilometragem manual (opcional — deixe 0 para calcular)",
                                    min_value=0.0, step=10.0)
    else:
        cx1, cx2 = st.columns(2)
        combustivel = cx1.number_input("Adiant. Combustível (R$)", min_value=0.0, step=50.0)
        pedagio = cx2.number_input("Pedágio / Táxi / Ônibus (R$)", min_value=0.0, step=10.0)

    cxe1, cxe2 = st.columns(2)
    hospedagem = cxe1.checkbox("🏨 Cobrir Hospedagem?")
    inesperada = cxe2.checkbox(f"🚩 Despesa Inesperada "
                               f"({params['INESPERADA_MULT_ALMOCO']:g}x almoço do porte)")

    st.divider()
    if st.button("🧮 Calcular", type="primary", width="stretch"):
        row_mun = df_cid[df_cid["Municipio_UF"] == destino].iloc[0]
        populacao = int(parse_numero(row_mun.get("Populacao")) or 0)
        viagem = Viagem(
            d_saida=d_saida, h_saida=h_saida, d_retorno=d_retorno, h_retorno=h_retorno,
            condutor_motorista=condutor_motorista, qtd_pessoas=qtd_pessoas,
            porte=row_mun["Porte"], populacao=populacao,
            hospedagem=hospedagem, inesperada=inesperada,
            combustivel=combustivel, pedagio=pedagio, estacionamento=estacionamento,
            carro_proprio=carro_proprio,
        )
        erros = validar(viagem, finalidade)
        if carro_proprio and not placa_proprio:
            erros.append("Informe a placa do carro próprio.")
        if erros:
            for er in erros:
                st.error(er)
            st.stop()

        if carro_proprio:
            if km_manual > 0:
                viagem.km_rodado = km_manual
            else:
                with st.spinner("🌍 Calculando rota..."):
                    km_bruto = rota.distancia_ida_volta_km(row_mun["Municipio"], row_mun["UF"])
                if not km_bruto:
                    st.error("Falha ao calcular a rota online. Tente de novo ou informe a "
                             "quilometragem manual.")
                    st.stop()
                viagem.km_rodado = km_com_margem(km_bruto, params)

        res = calcular(viagem, params)
        cols = res.colunas_dias
        tab_mot = [l.to_row(cols) for l in res.linhas_motorista]
        tab_pass = [l.to_row(cols) for l in res.linhas_geral + res.linhas_extras]

        def com_cargo(nome):
            return f"{nome} ({cargo_map.get(nome, 'PASSAGEIRO')})"

        todos = [com_cargo(solicitante)] + [com_cargo(p) for p in passageiros]
        demais = [com_cargo(p) for p in passageiros] if condutor_motorista else todos
        # beneficiário do adiantamento "normal": 1º passageiro; se o motorista
        # viaja sozinho (só despesas como combustível), é ele mesmo.
        solic_normal = passageiros[0] if (condutor_motorista and passageiros) else solicitante
        if res.linhas_motorista and (res.linhas_geral or res.linhas_extras):
            fundamento = f"{FUND_MOTORISTA} (MOTORISTA) E {FUND_GERAL}"
        elif res.linhas_motorista:
            fundamento = "LEI MUNICIPAL Nº 5.262, DE 28 DE JULHO DE 2026"
        else:
            fundamento = "LEI Nº 4.297/2018 E PORTARIA 303, DE 15 DE MARÇO DE 2018"

        veiculo_final = (f"{placa_proprio} - {modelo_proprio or 'VEÍCULO'} (CARRO PRÓPRIO)"
                         if carro_proprio else veiculo)

        dados = {
            "Numero_Adiantamento": numero,
            "Data_Emissao": date.today().strftime("%d/%m/%Y"),
            "Status": STATUS,
            "Solicitante": solicitante,
            "Cargo_Solicitante": solic_cargo,
            "Setor_Solicitante": setor_map.get(solicitante, "-"),
            "Nomes_Passageiros": " , ".join(todos),
            "Solicitante_Motorista": solicitante if condutor_motorista else "",
            "Cargo_Motorista": solic_cargo if condutor_motorista else "",
            "Solicitante_Normal": solic_normal,
            "Cargo_Normal": cargo_map.get(solic_normal, solic_cargo),
            "Nomes_Motorista": com_cargo(solicitante) if condutor_motorista else "",
            "Nomes_Demais_Passageiros": " , ".join(demais) or com_cargo(solicitante),
            "Qtd_Passageiros": max(1, len(demais)),
            "Valor_Motorista": res.v_motorista,
            "Valor_Passageiros": res.v_normal,
            "Destino": destino,
            "Finalidade": finalidade.strip(),
            "Veiculo": veiculo_final,
            "Data_Saida": d_saida.strftime("%d/%m/%Y"),
            "Hora_Saida": h_saida.strftime("%H:%M"),
            "Data_Retorno": d_retorno.strftime("%d/%m/%Y"),
            "Hora_Retorno": h_retorno.strftime("%H:%M"),
            "Qtd_Pessoas": qtd_pessoas,
            "Qtd_Cafes": res.qtd["cafe"], "V_Cafes": res.valores["cafe"],
            "Qtd_Almocos": res.qtd["almoco"], "V_Almocos": res.valores["almoco"],
            "Qtd_Jantas": res.qtd["jantar"], "V_Jantas": res.valores["jantar"],
            "Qtd_Pernoites": res.qtd["pernoite"], "V_Pernoites": res.valores["pernoite"],
            "Extras": round(res.v_extras - res.valor_inesperado, 2),
            "Inesperadas": res.valor_inesperado,
            "Valor_Final": res.valor_final,
            "Fundamento_Legal": fundamento,
            "Grupo_Motorista": res.grupo_motorista,
            "Porte": res.porte,
            "Tabela_Motorista": tab_mot,
            "Tabela_Passageiros": tab_pass,
        }
        st.session_state["pedido_atual"] = {"dados": dados, "colunas": cols}
        st.session_state["pedido_salvo"] = False

    if "pedido_atual" in st.session_state:
        st.markdown("---")
        pa = st.session_state["pedido_atual"]
        d = normalizar(pa["dados"], pa["dados"]["Nomes_Passageiros"], [])
        renderizar_ficha(d, pa["colunas"])

        if not st.session_state.get("pedido_salvo"):
            st.warning("⚠️ Este cálculo ainda **não** foi salvo no banco de dados.")
            if st.button("💾 CONFIRMAR E SALVAR NO BANCO", type="primary", width="stretch"):
                assinatura = _assinatura(pa["dados"])
                num = str(pa["dados"]["Numero_Adiantamento"]).strip()
                if assinatura in st.session_state.setdefault("assinaturas_salvas", set()):
                    st.error("Este mesmo pedido já foi salvo nesta sessão.")
                elif num and num in sheets.numeros_usados(ano_atual):
                    st.error(f"O Nº {num}/{ano_atual} já existe no banco. Altere o número e "
                             f"calcule novamente.")
                else:
                    try:
                        with st.spinner("Gravando no banco de dados..."):
                            dados_salvar = dict(pa["dados"],
                                                Carimbo=datetime.now().strftime("%d/%m/%Y %H:%M:%S"))
                            json_dados = json.dumps({"dados": pa["dados"],
                                                     "str_pass": pa["dados"]["Nomes_Passageiros"],
                                                     "tabela": [],
                                                     "colunas_dias": pa["colunas"]},
                                                    ensure_ascii=False)
                            orig = st.session_state.get("origem_solicitacao")
                            sheets.salvar_pedido(dados_salvar, json_dados, usuario,
                                                 f"Formulario linha {orig['linha']}" if orig else "")
                            if orig:
                                sheets.marcar_solicitacao(
                                    orig["linha"], f"ATENDIDO - Nº {num or 'S/N'}/{ano_atual}")
                                st.session_state.pop("origem_solicitacao")
                        st.session_state["assinaturas_salvas"].add(assinatura)
                        st.session_state["pedido_salvo"] = True
                        st.session_state.pop("k_numero", None)  # sugere o próximo número
                        st.rerun()
                    except Exception as ex:
                        st.error(f"Erro ao gravar no banco de dados: {ex}")
        else:
            st.success("✅ Pedido gravado com sucesso! Baixe os PDFs:")
            botoes_pdf(d, pa["colunas"], "novo")

# ------------------------------------------------- SOLICITAÇÕES PENDENTES
with tab_pend:
    st.subheader("📥 Solicitações enviadas pelo formulário")
    try:
        pendentes = sheets.solicitacoes_pendentes()
    except Exception as ex:
        pendentes = []
        st.error(f"Erro ao ler a aba Formulario: {ex}")
    if st.button("🔄 Atualizar lista"):
        sheets.solicitacoes_pendentes.clear()
        st.rerun()
    if not pendentes:
        st.info("Nenhuma solicitação pendente.")
    for sol in reversed(pendentes):
        with st.container(border=True):
            ca, cb, cc = st.columns([4, 1, 1])
            ca.markdown(
                f"**{sol['Solicitante']}** → **{sol['Destino']}**  \n"
                f"{sol['Data_Saida']} {sol['Hora_Saida']} até {sol['Data_Retorno']} "
                f"{sol['Hora_Retorno']} · {sol['Veiculo']}  \n"
                f"_{sol['Finalidade']}_"
                + (f"  \nPassageiros: {sol['Passageiros']}" if sol["Passageiros"] else ""))
            if cb.button("Usar", key=f"usar_{sol['linha']}", type="primary"):
                pre = {"k_finalidade": sol["Finalidade"]}
                if sol["Destino"] in df_cid["Municipio_UF"].values:
                    pre["k_destino"] = sol["Destino"]
                if sol["Solicitante"] in lista_pessoas:
                    pre["k_solicitante"] = sol["Solicitante"]
                if sol["Veiculo"] in df_veic["Label"].values:
                    pre["k_veiculo"] = sol["Veiculo"]
                for chave, valor, conv in (("k_d_saida", sol["Data_Saida"], _parse_data),
                                           ("k_d_retorno", sol["Data_Retorno"], _parse_data),
                                           ("k_h_saida", sol["Hora_Saida"], _parse_hora),
                                           ("k_h_retorno", sol["Hora_Retorno"], _parse_hora)):
                    v = conv(valor)
                    if v is not None:
                        pre[chave] = v
                pre["k_passageiros"] = [p.strip() for p in sol["Passageiros"].split(",")
                                        if p.strip() in lista_pessoas
                                        and p.strip() != sol["Solicitante"]]
                st.session_state["prefill"] = pre
                st.session_state["origem_solicitacao"] = {
                    "linha": sol["linha"], "solicitante": sol["Solicitante"],
                    "carimbo": sol["Carimbo"]}
                st.session_state["ir_para_novo"] = True
                st.rerun()
            if cc.button("Recusar", key=f"recusar_{sol['linha']}"):
                try:
                    sheets.marcar_solicitacao(sol["linha"], f"RECUSADO por {usuario}")
                    st.rerun()
                except Exception as ex:
                    st.error(f"Erro: {ex}")

# ------------------------------------------------------------ REIMPRIMIR
with tab_reimp:
    st.subheader("🖨️ Histórico do Banco de Dados")
    linhas = sheets.linhas_banco()
    if len(linhas) <= 1:
        st.info("Nenhum pedido encontrado no Banco de Dados.")
    else:
        rows = list(reversed(linhas[1:]))
        opcoes = []
        for r in rows:
            r = r + [""] * (sheets.COL_NUMERO + 1 - len(r))
            opcoes.append(f"{r[0]} | Nº {r[sheets.COL_NUMERO] or 'S/N'} | {r[2]} | {r[4]}")
        idx = st.selectbox("Selecione um pedido para reimprimir:", range(len(opcoes)),
                           format_func=lambda i: opcoes[i], index=None,
                           placeholder="Escolha um pedido")
        if idx is not None:
            obj = sheets.extrair_json(rows[idx])
            if obj is None:
                st.warning("⚠️ Este pedido é antigo e não possui os dados detalhados para "
                           "reimpressão automática.")
            else:
                try:
                    d = normalizar(obj["dados"], obj.get("str_pass", ""), obj.get("tabela", []),
                                   carimbo=rows[idx][0])
                    st.markdown("---")
                    renderizar_ficha(d, obj["colunas_dias"])
                    st.info("Ficha reconstituída com a data de emissão original.")
                    botoes_pdf(d, obj["colunas_dias"], f"reimp_{idx}")
                except Exception as ex:
                    st.error(f"Erro ao ler os dados deste pedido: {ex}")
