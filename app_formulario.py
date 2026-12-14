"""App dos servidores: solicitação prévia de viagem (sem valores).

A solicitação vai para a aba "Formulario" com status PENDENTE e aparece na aba
"Solicitações pendentes" do app das Finanças (app_viagem.py).
"""
from __future__ import annotations

import streamlit as st

from core import sheets
from core.pdf import gerar_pdf_solicitacao

st.set_page_config(page_title="Formulário de Solicitação de Viagem", page_icon="📝",
                   layout="centered")

st.title("📄 Formulário — Novo Pedido de Viagem")
st.markdown("Preencha os dados abaixo para solicitar sua viagem. **Esta etapa não calcula "
            "valores**: serve para a chefia autorizar e para as Finanças fazerem o cálculo.")

try:
    df_cid, df_pes, df_veic, _ = sheets.carregar_cadastros()
except Exception as ex:
    st.error(f"Não foi possível carregar os dados da planilha: {ex}")
    st.stop()

lista_pessoas = sorted(df_pes["Nome"].unique().tolist())
cargo_map = dict(zip(df_pes["Nome"], df_pes["Cargo"]))
setor_map = dict(zip(df_pes["Nome"], df_pes["Setor"]))

with st.form("form_solicitacao"):
    st.subheader("👤 Seu Cadastro")
    solicitante = st.selectbox("Você (Solicitante/Motorista)", lista_pessoas)

    st.subheader("📍 Detalhes da Rota")
    col1, col2 = st.columns(2)
    destino = col1.selectbox("Município de Destino", df_cid["Municipio_UF"].tolist())
    finalidade = col2.text_input("Qual a Finalidade da Viagem?",
                                 placeholder="Ex: Reunião do CONDERG")

    st.subheader("🕒 Cronograma")
    c1, c2, c3, c4 = st.columns(4)
    d_saida = c1.date_input("Data de Saída", format="DD/MM/YYYY")
    h_saida = c2.time_input("Horário de Saída", value=None)
    d_retorno = c3.date_input("Data de Retorno", format="DD/MM/YYYY")
    h_retorno = c4.time_input("Horário de Retorno", value=None)

    st.subheader("👥 Equipe e Logística")
    c5, c6 = st.columns(2)
    veiculo = c5.selectbox("Veículo que será utilizado", df_veic["Label"].tolist())
    passageiros = c6.multiselect("Passageiros (se houver)", lista_pessoas)

    st.divider()
    enviado = st.form_submit_button("Enviar Solicitação", type="primary", width="stretch")

if enviado:
    erros = []
    if not finalidade.strip():
        erros.append("Preencha a Finalidade da Viagem.")
    if h_saida is None or h_retorno is None:
        erros.append("Preencha os horários de Saída e Retorno.")
    if d_retorno < d_saida:
        erros.append("A Data de Retorno não pode ser anterior à Data de Saída.")
    elif h_saida and h_retorno and d_retorno == d_saida and h_retorno <= h_saida:
        erros.append("No mesmo dia, o horário de retorno precisa ser depois do de saída.")
    if solicitante in passageiros:
        erros.append("Você já é o solicitante — retire seu nome da lista de passageiros.")

    if erros:
        for er in erros:
            st.warning(f"⚠️ {er}")
    elif st.session_state.get("ultima_solicitacao") == (solicitante, destino, d_saida, h_saida):
        st.info("Esta solicitação já foi enviada. Baixe o PDF abaixo.")
    else:
        dados = {
            "Solicitante": solicitante,
            "Cargo_Solicitante": cargo_map.get(solicitante, ""),
            "Setor_Solicitante": setor_map.get(solicitante, ""),
            "Destino": destino,
            "Finalidade": finalidade.strip(),
            "Veiculo": veiculo,
            "Data_Saida": d_saida.strftime("%d/%m/%Y"),
            "Hora_Saida": h_saida.strftime("%H:%M"),
            "Data_Retorno": d_retorno.strftime("%d/%m/%Y"),
            "Hora_Retorno": h_retorno.strftime("%H:%M"),
            "Nomes_Passageiros": ", ".join(passageiros),
        }
        try:
            with st.spinner("Enviando solicitação..."):
                sheets.salvar_formulario(dados)
            st.session_state["ultima_solicitacao"] = (solicitante, destino, d_saida, h_saida)
            st.session_state["pdf_solicitacao"] = (gerar_pdf_solicitacao(dados), solicitante)
            st.success("✅ Solicitação enviada! Ela já aparece para o Departamento de Finanças.")
        except Exception as ex:
            st.error(f"Erro ao salvar a solicitação: {ex}")

if "pdf_solicitacao" in st.session_state:
    pdf, nome = st.session_state["pdf_solicitacao"]
    st.download_button("📥 BAIXAR PEDIDO PRELIMINAR (PDF)", data=pdf,
                       file_name=f"Solicitacao_Viagem_{nome.replace(' ', '_')}.pdf",
                       mime="application/pdf", type="primary", width="stretch")
    st.info("⬆️ Baixe o PDF, assine e entregue à sua chefia.")
