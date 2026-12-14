# Adiantamento de Viagem — Prefeitura de Vargem Grande do Sul

Sistema em Streamlit para solicitar, calcular e emitir adiantamentos de viagem,
usando uma planilha Google como banco de dados.

## Os dois apps

| App | Quem usa | O que faz |
|---|---|---|
| `app_formulario.py` | Servidores | Solicitação prévia (sem valores). Grava na aba **Formulario** com status `PENDENTE` e gera o PDF para a chefia assinar. |
| `app_viagem.py` | Departamento de Finanças (com login) | Calcula diárias e despesas, grava na aba **Banco de Dados**, emite os PDFs e reimprime pedidos antigos. A aba **Solicitações pendentes** puxa os pedidos do formulário e já preenche o cálculo. |

## Regras de cálculo (`core/calculo.py`)

- **Motorista designado** (condutor cujo cargo contém "MOTORISTA"): Lei Municipal nº 5.262/2026.
  - Café: saída até 06h30 (e viagem com 4h ou mais, art. 3º §5º).
  - Almoço: o deslocamento precisa cobrir **todo** o intervalo 11h30–13h30.
  - Jantar: retorno **após** 19h30.
  - Valores em UFM: Grupo I (até 200 mil hab.) 4/9/9 UFM, Grupo II 5/13/13 UFM, com teto diário de 22/31 UFM.
- **Demais integrantes**: Lei nº 4.297/2018 + Portaria 303/2018, valor fixo por porte (GP/MP/PP) × nº de pessoas.
- **Despesas** (combustível, pedágio, estacionamento, km de carro próprio, despesa inesperada) entram sempre
  no adiantamento "normal". Se o motorista viaja sozinho, ele é o beneficiário desse documento.

O texto digitalizado da Lei 5.262/2026 está em `docs/lei_5262/`.

## Parâmetros (UFM, tabelas, R$/km)

Os valores padrão ficam em `core/parametros.py`. Para alterá-los **sem mexer no código**, crie a aba
**Parametros** na planilha (há um botão na barra lateral do app das Finanças, em "Parâmetros de cálculo")
e edite **somente a coluna Valor** (não renomeie a coluna A). As mudanças valem em até 5 minutos.
Se um item for apagado ou renomeado, o sistema volta a usar o valor padrão dele.

## Planilha

- **Mun**: municípios (colunas B–F: Cód, Município, UF, População, Porte), pessoas (O–R: Matrícula, Nome,
  Cargo, Setor) e veículos (Z–AC: Placa, Veículo, Ano, Combustível). O app lê **por posição**: não insira
  colunas antes dessas faixas. Se o layout mudar, aparece um aviso no app.
- **Banco de Dados**: um pedido por linha. A coluna V guarda o JSON completo usado na reimpressão.
- **Formulario**: solicitações do app do formulário. A coluna M (status) vira `ATENDIDO - Nº x/ano` ou `RECUSADO`.
- **Parametros** (opcional): Item | Valor | Explicação. Cada linha é reconhecida pelo nome do item na coluna A.

## Rodando localmente

```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # e preencha
streamlit run app_viagem.py
streamlit run app_formulario.py
```

Sem `secrets.toml`, as credenciais do Google são lidas de `credenciais.json`, que não é versionado.

### Login

Cadastre os usuários das Finanças na seção `[usuarios]` do `secrets.toml` (`nome = "senha"`).
Sem essa seção o app funciona **sem login** e mostra um aviso na barra lateral.

## Testes

```bash
python -m unittest discover tests
```
