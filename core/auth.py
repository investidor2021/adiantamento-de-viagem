"""Login simples por usuário/senha definidos em .streamlit/secrets.toml:

    [usuarios]
    maria = "senha-da-maria"
    joao = "senha-do-joao"

Sem a seção [usuarios] o app funciona sem login, mas exibe um aviso.
"""
from __future__ import annotations

import hmac

import streamlit as st


def _usuarios() -> dict[str, str]:
    try:
        return {str(k).strip().lower(): str(v) for k, v in dict(st.secrets["usuarios"]).items()}
    except Exception:
        return {}


def exigir_login() -> str:
    """Bloqueia o app até o login. Retorna o nome do usuário logado."""
    usuarios = _usuarios()
    if not usuarios:
        st.sidebar.warning(
            "🔓 Login desativado. Configure a seção [usuarios] no secrets.toml "
            "para proteger este app."
        )
        return "SEM LOGIN"

    usuario = st.session_state.get("usuario_logado")
    if usuario:
        st.sidebar.markdown(f"👤 **{usuario}**")
        if st.sidebar.button("Sair"):
            st.session_state.clear()
            st.rerun()
        return usuario

    st.title("🔒 Acesso restrito")
    with st.form("login"):
        nome = st.text_input("Usuário").strip().lower()
        senha = st.text_input("Senha", type="password")
        entrar = st.form_submit_button("Entrar", type="primary")
    if entrar:
        esperado = usuarios.get(nome)
        if esperado is not None and hmac.compare_digest(senha.encode(), esperado.encode()):
            st.session_state["usuario_logado"] = nome
            st.rerun()
        st.error("Usuário ou senha inválidos.")
    st.stop()
