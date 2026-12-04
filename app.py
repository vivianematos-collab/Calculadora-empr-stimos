# -*- coding: utf-8 -*-
"""
app.py - Calculadora de Empréstimo (Streamlit)
==============================================
Interface web para a classe `CalculadoraEmprestimo`. Este arquivo precisa
estar na MESMA PASTA de `calculadora_emprestimo.py`.

Instalação (uma única vez):
    pip install -r requirements.txt

Para abrir a aplicação:
    streamlit run app.py
"""

from __future__ import annotations

import base64
import io
import json
import tempfile
import urllib.error
import urllib.request
from datetime import date, datetime
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from dateutil.relativedelta import relativedelta

import importlib
import os

import calculadora_emprestimo as _modulo_calculadora

# O servidor do Streamlit mantém os módulos em memória entre as execuções.
# Se o arquivo calculadora_emprestimo.py foi atualizado depois de carregado,
# recarrega-o, para não usar uma versão antiga.
_alterado_em = os.path.getmtime(_modulo_calculadora.__file__)
if (
    getattr(_modulo_calculadora, "_carregado_em", _alterado_em) != _alterado_em
    or not hasattr(_modulo_calculadora, "ler_cotacoes")
):
    _modulo_calculadora = importlib.reload(_modulo_calculadora)
_modulo_calculadora._carregado_em = _alterado_em

CalculadoraEmprestimo = _modulo_calculadora.CalculadoraEmprestimo
ler_cronograma = _modulo_calculadora.ler_cronograma
ler_serie_indice = _modulo_calculadora.ler_serie_indice
ler_curva_b3 = _modulo_calculadora.ler_curva_b3
buscar_serie_bcb = _modulo_calculadora.buscar_serie_bcb
buscar_curva_b3 = _modulo_calculadora.buscar_curva_b3
ler_cotacoes = _modulo_calculadora.ler_cotacoes
buscar_cotacoes_bcb = _modulo_calculadora.buscar_cotacoes_bcb

st.set_page_config(page_title="Calculadora de Empréstimo", page_icon="📊", layout="wide")

# Cores das séries (ordem fixa: a cor acompanha a rubrica, não a posição)
COR_AMORTIZACAO = "#2a78d6"
COR_JUROS = "#eb6834"
COR_CORRECAO = "#1baf7a"
# Rótulos dos eixos com ponto como separador de milhar (padrão brasileiro)
EIXO_BR = "replace(format(datum.value, ',.0f'), /,/g, '.')"


# ---------------------------------------------------------------------- #
# Funções auxiliares
# ---------------------------------------------------------------------- #
def fmt_br(valor: float, casas: int = 2) -> str:
    """Número no padrão brasileiro: 1.234.567,89"""
    texto = f"{valor:,.{casas}f}"
    return texto.replace(",", "#").replace(".", ",").replace("#", ".")


def simbolo_moeda() -> str:
    """Símbolo da moeda do contrato (só muda a apresentação dos valores)."""
    return st.session_state.get("c_moeda", "R$")


def moeda(valor: float) -> str:
    return f"{simbolo_moeda()} " + fmt_br(valor)


def exibir_tabela(dados: pd.DataFrame, altura: int = 460) -> None:
    """Mostra um DataFrame com datas em dd/mm/aaaa e valores no padrão brasileiro."""
    formatos = {}
    for coluna in dados.columns:
        if pd.api.types.is_datetime64_any_dtype(dados[coluna]):
            formatos[coluna] = lambda d: d.strftime("%d/%m/%Y")
        elif coluna == "Cotação":
            formatos[coluna] = lambda v: fmt_br(v, 4)
        elif pd.api.types.is_float_dtype(dados[coluna]):
            formatos[coluna] = fmt_br
    pd.set_option("styler.render.max_elements", max(262_144, dados.size + 1))
    st.dataframe(dados.style.format(formatos), hide_index=True, height=altura,
                 width="stretch")


# As consultas externas ficam guardadas por 3 horas, para não repetir o acesso
# ao Banco Central e à B3 a cada alteração na tela.
@st.cache_data(ttl=3 * 3600, show_spinner="Consultando o Banco Central...")
def consultar_bcb(nome: str, inicio: date, fim: date):
    serie = buscar_serie_bcb(nome, inicio, fim)
    return serie, dict(serie.attrs)


@st.cache_data(ttl=3 * 3600, show_spinner="Consultando o Banco Central...")
def consultar_cambio(moeda_contrato: str, inicio: date, fim: date):
    serie = buscar_cotacoes_bcb(moeda_contrato, inicio, fim)
    return serie, dict(serie.attrs)


@st.cache_data(ttl=3 * 3600, show_spinner="Consultando a B3...")
def consultar_b3(hoje: date):
    curva = buscar_curva_b3()
    return curva, dict(curva.attrs)


MESES_POR_PERIODO = {
    "mensal": 1, "bimestral": 2, "trimestral": 3,
    "quadrimestral": 4, "semestral": 6, "anual": 12,
}


def cronograma_padrao(inicio, periodicidade, parcelas, carencia, total) -> pd.DataFrame:
    """Cronograma inicial: datas pela periodicidade e amortização em partes
    iguais após a carência (a última parcela absorve o arredondamento)."""
    meses = MESES_POR_PERIODO[periodicidade]
    datas = [pd.Timestamp(inicio) + relativedelta(months=meses * k)
             for k in range(1, parcelas + 1)]
    carencia = min(max(carencia, 0), parcelas - 1)
    pagantes = parcelas - carencia
    valores = [0.0] * carencia + [round(total / pagantes, 2)] * pagantes
    valores[-1] = round(total - sum(valores[:-1]), 2)
    return pd.DataFrame({"Data": pd.to_datetime(datas), "Amortização": valores})


def cronograma_em_excel(cronograma: pd.DataFrame, rotulo: str) -> bytes:
    """Planilha-modelo do cronograma, para editar no Excel e enviar de volta."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Cronograma"
    ws.append(["Data de vencimento", rotulo])
    for data, valor in cronograma.itertuples(index=False, name=None):
        ws.append([pd.Timestamp(data).to_pydatetime(), float(valor)])
    for linha in ws.iter_rows(min_row=2):
        linha[0].number_format = "DD/MM/YYYY"
        linha[1].number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 22
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def excel_em_bytes(calculadora: CalculadoraEmprestimo) -> bytes:
    with tempfile.TemporaryDirectory() as pasta:
        caminho = calculadora.exportar_excel(Path(pasta) / "tabela_emprestimo.xlsx")
        return caminho.read_bytes()


# ---------------------------------------------------------------------- #
# Contratos salvos
# ---------------------------------------------------------------------- #
# Cada campo da barra lateral tem uma chave em st.session_state. Salvar um
# contrato é guardar esses valores (e o cronograma); carregar é devolvê-los
# às chaves antes de os campos serem desenhados.
ARQUIVO_CONTRATOS = Path(__file__).with_name("contratos.json")
NOVO_CONTRATO = "(novo contrato)"

# chave do campo -> (nome no arquivo de contratos, valor padrão)
CAMPOS = {
    "c_valor": ("valor_contrato", 10_000_000.00),
    "c_data": ("data_contratacao", None),          # padrão: hoje
    "c_indice": ("indice", "Sem correção"),
    "c_nome_indice": ("nome_indice", "INDICE"),
    "c_historico": ("historico_indice", "nenhum"),
    "c_projecao": ("projecao_indice", "taxa"),
    "c_taxa_indice": ("taxa_indice_pct", 4.50),
    "c_correcao": ("cobranca_correcao", "pagar"),
    "c_spread": ("spread_pct", 5.00),
    "c_base": ("base_dias", "365"),
    "c_regime": ("regime_juros", "composto"),
    "c_moeda": ("moeda", "R$"),
    "c_cambio": ("cotacao_moeda", "nenhuma"),
    "c_vencimentos": ("vencimentos", "periodicidade"),
    "sistema_amortizacao": ("sistema_amortizacao", "SAC"),
    "c_periodicidade": ("periodicidade", "mensal"),
    "c_prazo": ("prazo_total", 60),
    "c_carencia": ("carencia", 0),
    "c_juros_carencia": ("juros_carencia", "capitalizar"),
    "c_fee_tipo": ("fee_tipo", "percentual"),
    "c_fee_pct": ("fee_pct", 0.0),
    "c_fee_valor": ("fee_valor", 0.0),
    "c_fee_modo": ("fee_modo", "deduzir"),
}
OPCOES_VALIDAS = {
    "c_indice": ["Sem correção", "IPCA", "CDI", "Selic", "IGPM", "Outro"],
    "c_historico": ["nenhum", "arquivo", "bcb"],
    "c_projecao": ["taxa", "curva_arquivo", "curva_b3"],
    "c_correcao": ["pagar", "incorporar"],
    "c_base": ["365", "252", "360"],
    "c_regime": ["composto", "simples"],
    "c_moeda": ["R$", "US$", "€"],
    "c_cambio": ["nenhuma", "arquivo", "bcb"],
    "c_vencimentos": ["periodicidade", "cronograma"],
    "sistema_amortizacao": ["SAC", "PRICE", "valor", "percentual"],
    "c_periodicidade": list(MESES_POR_PERIODO),
    "c_juros_carencia": ["capitalizar", "pagar"],
    "c_fee_tipo": ["percentual", "fixo"],
    "c_fee_modo": ["deduzir", "financiar"],
}


def valor_padrao(chave: str):
    padrao = CAMPOS[chave][1]
    return date.today() if chave == "c_data" else padrao


def contrato_da_tela() -> dict:
    """Monta o registro do contrato a partir do que está na tela."""
    estado = st.session_state
    parametros = {}
    for chave, (nome, _) in CAMPOS.items():
        valor = estado.get(chave, valor_padrao(chave))
        parametros[nome] = valor.isoformat() if isinstance(valor, date) else valor
    registro = {"salvo_em": date.today().isoformat(), "parametros": parametros, "cronograma": None}
    if estado.get("c_vencimentos") == "cronograma":
        tabela = estado.get("cronograma_editado", estado.get("cronograma_base"))
        if tabela is not None and len(tabela):
            registro["cronograma"] = [
                {"data": pd.Timestamp(d).date().isoformat(), "amortizacao": float(v)}
                for d, v in zip(tabela["Data"], tabela["Amortização"])
            ]
    return registro


def aplicar_contrato(registro: dict) -> None:
    """Leva um contrato salvo para os campos da tela (só valores reconhecidos)."""
    estado = st.session_state
    parametros = registro.get("parametros", {}) if isinstance(registro, dict) else {}
    for chave, (nome, _) in CAMPOS.items():
        padrao = valor_padrao(chave)
        valor = parametros.get(nome, padrao)
        try:
            if chave == "c_data":
                valor = date.fromisoformat(str(valor)[:10])
            elif chave in OPCOES_VALIDAS:
                valor = valor if valor in OPCOES_VALIDAS[chave] else padrao
            elif isinstance(padrao, int):
                valor = max(int(valor), 1 if chave == "c_prazo" else 0)
            elif isinstance(padrao, float):
                valor = float(valor)
            else:
                valor = str(valor)
        except (TypeError, ValueError):
            valor = padrao
        estado[chave] = valor

    informada = estado["sistema_amortizacao"] in ("valor", "percentual")
    # Mantém as escolhas do contrato, sem reaplicar sugestões automáticas.
    estado["_modo_juros_carencia"] = informada
    estado["_manter_taxa_indice"] = True

    cronograma = registro.get("cronograma") if isinstance(registro, dict) else None
    estado.pop("cronograma_editado", None)
    estado.pop("cronograma_aviso", None)
    estado.pop("cronograma_erro", None)
    if cronograma:
        try:
            tabela = pd.DataFrame({
                "Data": pd.to_datetime([item["data"] for item in cronograma]),
                "Amortização": [float(item.get("amortizacao", 0.0)) for item in cronograma],
            })
        except (KeyError, TypeError, ValueError):
            tabela = None
        if tabela is not None:
            estado["cronograma_base"] = tabela
            estado["cronograma_versao"] = estado.get("cronograma_versao", 0) + 1
            estado["cronograma_unidade"] = (
                "percentual" if estado["sistema_amortizacao"] == "percentual" else "valor"
            )
            estado["cronograma_importado"] = informada
    else:
        estado.pop("cronograma_base", None)
        estado["cronograma_importado"] = False


def ler_arquivo_de_contratos(texto: str) -> dict:
    """Converte o conteúdo de um contratos.json em {nome: registro}."""
    dados = json.loads(texto)
    lista = dados.get("contratos", []) if isinstance(dados, dict) else dados
    contratos = {}
    for item in lista:
        if isinstance(item, dict) and str(item.get("nome", "")).strip() and isinstance(item.get("parametros"), dict):
            contratos[str(item["nome"]).strip()] = {
                "salvo_em": str(item.get("salvo_em", "")),
                "parametros": item["parametros"],
                "cronograma": item.get("cronograma"),
            }
    return contratos


def arquivo_de_contratos() -> str:
    contratos = st.session_state["contratos"]
    lista = [{"nome": nome, **contratos[nome]} for nome in sorted(contratos)]
    return json.dumps({"versao": 1, "contratos": lista}, ensure_ascii=False, indent=2)


def ao_escolher_contrato() -> None:
    estado = st.session_state
    escolhido = estado.get("contrato_selecionado")
    estado.pop("contratos_mensagem", None)
    if escolhido in estado["contratos"]:
        aplicar_contrato(estado["contratos"][escolhido])
        estado["nome_contrato"] = escolhido
    else:
        aplicar_contrato({"parametros": {}})  # volta aos valores padrão
        estado["nome_contrato"] = ""


# ---- Gravação permanente das regras ------------------------------------
# O Streamlit Cloud não guarda arquivos entre uma abertura e outra. Para as
# regras ficarem salvas de verdade, o aplicativo grava o cadastro em um
# repositório PRIVADO do GitHub, usando um token guardado nos Secrets:
#
#     [armazenamento]
#     repositorio = "usuario/nome-do-repositorio-privado"
#     token = "github_pat_..."
#
# Com isso, Salvar e Excluir gravam na hora, sem arquivo para baixar ou enviar.
def configuracao_armazenamento() -> dict | None:
    try:
        secao = st.secrets.get("armazenamento")
    except Exception:  # sem Secrets configurados
        return None
    if not secao:
        return None
    repositorio = str(secao.get("repositorio", "")).strip().strip("/")
    token = str(secao.get("token", "")).strip()
    if not repositorio or not token or repositorio.count("/") != 1:
        return None
    return {
        "repositorio": repositorio,
        "token": token,
        "arquivo": str(secao.get("arquivo", "contratos.json")).strip() or "contratos.json",
        "api": str(secao.get("api", "https://api.github.com")).rstrip("/"),
    }


def _github(config: dict, metodo: str, corpo: dict | None = None):
    """Chamada à API de conteúdo do GitHub. Devolve (código HTTP, resposta)."""
    url = f"{config['api']}/repos/{config['repositorio']}/contents/{config['arquivo']}"
    requisicao = urllib.request.Request(
        url,
        method=metodo,
        data=None if corpo is None else json.dumps(corpo).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {config['token']}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
            "User-Agent": "calculadora-emprestimo",
            "Content-Type": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(requisicao, timeout=20) as resposta:
            return resposta.status, json.loads(resposta.read().decode("utf-8") or "{}")
    except urllib.error.HTTPError as erro:
        return erro.code, {}
    except (urllib.error.URLError, OSError) as erro:
        raise RuntimeError(f"sem conexão com o GitHub ({erro})") from erro


def ler_contratos_gravados(config: dict):
    """Lê o cadastro gravado. Devolve ({nome: registro}, sha do arquivo)."""
    codigo, resposta = _github(config, "GET")
    if codigo == 404:
        return {}, None  # ainda não há cadastro gravado
    if codigo in (401, 403):
        raise RuntimeError("o token não tem acesso ao repositório (confira os Secrets)")
    if codigo != 200:
        raise RuntimeError(f"o GitHub respondeu com o código {codigo}")
    texto = base64.b64decode(resposta.get("content", "")).decode("utf-8-sig")
    return (ler_arquivo_de_contratos(texto) if texto.strip() else {}), resposta.get("sha")


def gravar_alteracao(config: dict, nome: str, registro: dict | None) -> dict:
    """Grava a inclusão/alteração (ou a exclusão, se registro=None) de um
    contrato, partindo sempre do cadastro mais recente, para não desfazer o
    que outra pessoa tenha salvo. Devolve o cadastro atualizado."""
    for _ in range(2):  # uma nova tentativa se o arquivo mudou no meio do caminho
        contratos, sha = ler_contratos_gravados(config)
        if registro is None:
            contratos.pop(nome, None)
        else:
            contratos[nome] = registro
        lista = [{"nome": n, **contratos[n]} for n in sorted(contratos)]
        texto = json.dumps({"versao": 1, "contratos": lista}, ensure_ascii=False, indent=2)
        corpo = {
            "message": f"{'Exclui' if registro is None else 'Salva'} contrato: {nome}",
            "content": base64.b64encode(texto.encode("utf-8")).decode("ascii"),
        }
        if sha:
            corpo["sha"] = sha
        codigo, _resposta = _github(config, "PUT", corpo)
        if codigo in (200, 201):
            return contratos
        if codigo not in (409, 422):
            break
    if codigo in (401, 403, 404):
        raise RuntimeError("o token não tem permissão de escrita no repositório (confira os Secrets)")
    raise RuntimeError(f"o GitHub respondeu com o código {codigo}")


def salvar_contrato() -> None:
    estado = st.session_state
    nome = str(estado.get("nome_contrato", "")).strip()
    if not nome or nome == NOVO_CONTRATO:
        estado["contratos_mensagem"] = ("erro", "Digite um nome para o contrato antes de salvar.")
        return
    existia = nome in estado["contratos"]
    registro = contrato_da_tela()
    config = configuracao_armazenamento()
    if config:
        try:
            estado["contratos"] = gravar_alteracao(config, nome, registro)
        except Exception as erro:
            estado["contratos_mensagem"] = (
                "erro", f"Não foi possível gravar o contrato: {erro}. Nada foi alterado."
            )
            return
        complemento = " As regras ficam guardadas para as próximas vezes."
    else:
        estado["contratos"][nome] = registro
        estado["contratos_alterados"] = True
        complemento = ""
    estado["contrato_selecionado"] = nome
    estado["contratos_mensagem"] = (
        "ok", f"Contrato \"{nome}\" {'atualizado' if existia else 'salvo'}.{complemento}"
    )


def excluir_contrato() -> None:
    estado = st.session_state
    nome = estado.get("contrato_selecionado")
    if nome not in estado["contratos"]:
        return
    config = configuracao_armazenamento()
    if config:
        try:
            estado["contratos"] = gravar_alteracao(config, nome, None)
        except Exception as erro:
            estado["contratos_mensagem"] = (
                "erro", f"Não foi possível excluir o contrato: {erro}. Nada foi alterado."
            )
            return
    else:
        del estado["contratos"][nome]
        estado["contratos_alterados"] = True
    estado["contrato_selecionado"] = NOVO_CONTRATO
    estado["nome_contrato"] = ""
    estado["contratos_mensagem"] = ("ok", f"Contrato \"{nome}\" excluído.")


# Primeira execução: contratos que acompanham o aplicativo (contratos.json na
# mesma pasta) e valores padrão dos campos.
if "contratos" not in st.session_state:
    st.session_state["contratos"] = {}
    if ARQUIVO_CONTRATOS.exists():
        try:
            st.session_state["contratos"] = ler_arquivo_de_contratos(
                ARQUIVO_CONTRATOS.read_text(encoding="utf-8-sig")
            )
        except Exception:
            st.session_state["contratos_mensagem"] = (
                "erro", "O arquivo contratos.json do aplicativo está inválido e foi ignorado."
            )
    # Contratos guardados de forma privada nos "Secrets" do Streamlit Cloud
    # (chave `contratos`, com o mesmo conteúdo do contratos.json).
    try:
        _segredo = st.secrets.get("contratos")
    except Exception:  # sem arquivo de secrets
        _segredo = None
    if _segredo:
        try:
            st.session_state["contratos"].update(ler_arquivo_de_contratos(str(_segredo)))
        except Exception:
            st.session_state["contratos_mensagem"] = (
                "erro", "Os contratos gravados nos Secrets estão inválidos e foram ignorados."
            )
    # Cadastro gravado no repositório privado (quando configurado): é a fonte
    # principal e prevalece sobre as anteriores.
    _config = configuracao_armazenamento()
    if _config:
        try:
            _gravados, _ = ler_contratos_gravados(_config)
            st.session_state["contratos"].update(_gravados)
        except Exception as _erro:
            st.session_state["contratos_mensagem"] = (
                "erro", f"Não foi possível ler os contratos gravados: {_erro}."
            )
for _chave in CAMPOS:
    st.session_state.setdefault(_chave, valor_padrao(_chave))


# ---------------------------------------------------------------------- #
# Entrada de dados (barra lateral)
# ---------------------------------------------------------------------- #
st.title("Calculadora de Empréstimo")
st.caption(
    "Tabela de pagamentos, apropriação diária de juros e correção monetária "
    "e resumo mensal para contabilização."
)

with st.sidebar:
    st.header("Contratos salvos")
    _estado = st.session_state
    _nomes = [NOVO_CONTRATO] + sorted(_estado["contratos"])
    if _estado.get("contrato_selecionado") not in _nomes:
        _estado["contrato_selecionado"] = NOVO_CONTRATO
    st.selectbox(
        "Contrato", _nomes, key="contrato_selecionado", on_change=ao_escolher_contrato,
        help="Escolha um contrato salvo para preencher todos os campos com as regras dele.",
    )
    _gravacao_permanente = configuracao_armazenamento() is not None
    with st.expander("Salvar ou excluir regras do contrato",
                     expanded=bool(_estado.get("contratos_alterados"))):
        st.text_input("Nome do contrato", key="nome_contrato",
                      placeholder="Ex.: Banco X - CCB 123")
        _col_salvar, _col_excluir = st.columns(2)
        _col_salvar.button("Salvar", on_click=salvar_contrato, type="primary", width="stretch",
                           help="Guarda as regras que estão na tela com esse nome.")
        _col_excluir.button(
            "Excluir", on_click=excluir_contrato, width="stretch",
            disabled=_estado["contrato_selecionado"] == NOVO_CONTRATO,
            help="Exclui o contrato selecionado acima.",
        )
        if _estado.get("contratos_mensagem"):
            _tipo, _texto = _estado["contratos_mensagem"]
            (st.success if _tipo == "ok" else st.error)(_texto)
        if not _gravacao_permanente:
            st.warning(
                "A gravação permanente ainda não está configurada: o que for salvo "
                "vale só enquanto esta página estiver aberta."
            )
            if _estado["contratos"]:
                with st.popover("Guardar manualmente nos Secrets", width="stretch"):
                    st.markdown(
                        "Enquanto a gravação automática não estiver configurada, dá para "
                        "guardar as regras à mão: em share.streamlit.io, abra **Settings > "
                        "Secrets** do aplicativo, cole o texto abaixo e salve."
                    )
                    st.code("contratos = \'\'\'\n" + arquivo_de_contratos() + "\n\'\'\'", language="toml")

    _contrato_salvo = _estado["contrato_selecionado"] != NOVO_CONTRATO
    # As taxas ficam em destaque; as regras do contrato ficam recolhidas quando
    # um contrato salvo está selecionado (já vêm preenchidas).
    area_taxas = st.container()
    area_regras = st.expander(
        "Regras do contrato" + (f": {_estado['contrato_selecionado']}" if _contrato_salvo else ""),
        expanded=not _contrato_salvo,
    )

with area_regras:
    st.subheader("Dados do contrato")

    valor_contrato = st.number_input(
        "Valor do contrato", min_value=0.01, step=100_000.00, format="%.2f",
        key="c_valor",
    )
    st.radio(
        "Moeda do contrato", OPCOES_VALIDAS["c_moeda"], key="c_moeda", horizontal=True,
        help="O contrato é calculado na moeda escolhida. Para moeda estrangeira, "
             "informe as cotações em 'Taxas para o cálculo' para converter para "
             "reais e apurar a variação cambial.",
    )
    data_contratacao = st.date_input(
        "Data da contratação", format="DD/MM/YYYY", key="c_data"
    )

    st.subheader("Correção monetária")
    opcao_indice = st.selectbox(
        "Índice", OPCOES_VALIDAS["c_indice"], key="c_indice"
    )
    indice = None
    taxa_indice = None
    curva_projecao = None
    data_curva = None
    correcao_modo = "pagar"
    if opcao_indice != "Sem correção":
        nome_indice = opcao_indice
        if opcao_indice == "Outro":
            nome_indice = st.text_input("Nome do índice", key="c_nome_indice").strip() or "INDICE"
        correcao_modo = st.radio(
            "Cobrança da correção",
            ["pagar", "incorporar"],
            format_func=lambda v: "Paga junto com a parcela"
            if v == "pagar" else "Incorporada ao saldo devedor",
            key="c_correcao",
        )

    st.subheader("Juros e amortização")
    spread = st.number_input(
        "Taxa de juros / spread ao ano (%)", min_value=-99.0, step=0.25, format="%.4f",
        key="c_spread",
        help="Taxa de juros do contrato; em contratos indexados, é o spread acima do índice.",
    ) / 100.0
    base_dias = st.radio(
        "Base de dias",
        ["365", "252", "360"],
        format_func={
            "365": "365 - dias corridos",
            "252": "252 - dias úteis (ANBIMA)",
            "360": "360 - dias corridos sobre 360",
        }.get,
        key="c_base",
    )
    regime_juros = st.radio(
        "Regime de juros",
        ["composto", "simples"],
        format_func=lambda v: "Juros compostos" if v == "composto" else "Juros simples (lineares)",
        key="c_regime",
        help="Simples: juros = saldo × taxa × dias ÷ base, usual em operações em "
             "moeda estrangeira com base 360.",
    )
    modo_vencimentos = st.radio(
        "Vencimentos das parcelas",
        ["periodicidade", "cronograma"],
        format_func=lambda v: "Periodicidade fixa" if v == "periodicidade"
        else "Cronograma informado",
        help="No cronograma informado, você define a data de cada parcela e, "
             "se quiser, quanto do principal é amortizado em cada uma.",
        key="c_vencimentos",
    )
    usa_cronograma = modo_vencimentos == "cronograma"
    rotulos_sistema = {
        "SAC": "SAC - amortização constante",
        "PRICE": "PRICE - parcelas constantes",
        "valor": "Informada no cronograma (em valor)",
        "percentual": "Informada no cronograma (% do principal)",
    }
    opcoes_sistema = ["SAC", "PRICE", "valor", "percentual"] if usa_cronograma else ["SAC", "PRICE"]
    # A escolha fica em st.session_state para poder ser ajustada automaticamente
    # quando um cronograma com amortizações é importado.
    if st.session_state.get("sistema_amortizacao") not in opcoes_sistema:
        st.session_state["sistema_amortizacao"] = "SAC"
    sistema = st.radio(
        "Sistema de amortização",
        opcoes_sistema,
        format_func=rotulos_sistema.get,
        key="sistema_amortizacao",
    )
    amortizacao_informada = sistema in ("valor", "percentual")
    if usa_cronograma:
        st.caption(
            "Periodicidade, prazo e carência abaixo servem para montar o "
            "cronograma inicial (botão **Recriar pela periodicidade**)."
        )
    periodicidade = st.selectbox(
        "Periodicidade",
        ["mensal", "bimestral", "trimestral", "quadrimestral", "semestral", "anual"],
        format_func=str.capitalize,
        key="c_periodicidade",
    )
    prazo_total = int(st.number_input(
        "Prazo total (nº de parcelas, inclui carência)", min_value=1, step=1, key="c_prazo"
    ))
    carencia = int(st.number_input(
        "Carência (períodos sem amortização)", min_value=0, step=1, key="c_carencia",
        help="Deve ser menor que o número de parcelas.",
    ))
    juros_carencia = "capitalizar"
    if carencia > 0 or amortizacao_informada:
        # No cronograma com amortização informada, uma data sem amortização é
        # uma data de pagamento só de encargos: o padrão passa a ser "pagos".
        if st.session_state.get("_modo_juros_carencia") != amortizacao_informada:
            st.session_state["c_juros_carencia"] = "pagar" if amortizacao_informada else "capitalizar"
            st.session_state["_modo_juros_carencia"] = amortizacao_informada
        juros_carencia = st.radio(
            "Parcelas sem amortização (carência): os juros são",
            ["capitalizar", "pagar"],
            key="c_juros_carencia",
            format_func=lambda v: "Capitalizados no saldo devedor (parcela zerada)"
            if v == "capitalizar" else "Pagos em cada data (parcela = encargos)",
            help="Vale para as parcelas iniciais sem amortização. Capitalizados: "
                 "nada é pago e os encargos aumentam o saldo devedor. Pagos: a "
                 "parcela traz os juros (e a correção, se ela for paga na parcela).",
        )

    st.subheader("Fee inicial")
    fee_tipo = st.radio(
        "Tipo de fee",
        ["percentual", "fixo"],
        format_func=lambda v: "Percentual do contrato" if v == "percentual"
        else "Valor fixo",
        key="c_fee_tipo",
    )
    if fee_tipo == "percentual":
        fee_inicial = st.number_input(
            "Fee (%)", min_value=0.0, step=0.25, format="%.4f", key="c_fee_pct"
        ) / 100.0
    else:
        fee_inicial = st.number_input(
            "Fee (valor)", min_value=0.0, step=1_000.0, format="%.2f", key="c_fee_valor"
        )
    fee_modo = "deduzir"
    if fee_inicial > 0:
        fee_modo = st.radio(
            "Cobrança do fee",
            ["deduzir", "financiar"],
            format_func=lambda v: "Deduzido do desembolso" if v == "deduzir"
            else "Somado ao saldo devedor",
            key="c_fee_modo",
        )

with area_taxas:
    st.header("Taxas para o cálculo")

    # ---- Cotação da moeda (contratos em moeda estrangeira) -----------------
    cotacoes = None
    falta_cotacao = False
    _moeda = simbolo_moeda()
    if _moeda != "R$":
        _nome_moeda = {"US$": "dólar", "€": "euro"}.get(_moeda, "moeda")
        fonte_cambio = st.radio(
            f"Cotação do {_nome_moeda} (conversão para reais)",
            ["nenhuma", "arquivo", "bcb"],
            format_func={
                "nenhuma": "Não converter",
                "arquivo": "Arquivo (Excel ou CSV)",
                "bcb": "Banco Central - PTAX venda (consulta automática)",
            }.get,
            key="c_cambio",
            help="Com as cotações, o cálculo é convertido para reais e a variação "
                 "cambial é apurada dia a dia e por mês.",
        )
        _atributos_cambio = None
        if fonte_cambio == "arquivo":
            arquivo_cambio = st.file_uploader(
                "Arquivo de cotações", type=["csv", "xlsx", "xls"],
                help="Data na 1ª coluna e a cotação em reais (usa a coluna 'venda', se "
                     "houver, ou a 2ª coluna). Também aceita o arquivo de cotações do "
                     "Banco Central.",
            )
            if arquivo_cambio is not None:
                try:
                    _lidas = ler_cotacoes(arquivo_cambio)
                except Exception as erro:
                    st.error(f"Não foi possível ler o arquivo de cotações: {erro}")
                    st.stop()
                st.session_state["taxas_cambio"] = (arquivo_cambio.name, _lidas, dict(_lidas.attrs))
            if "taxas_cambio" in st.session_state:
                _nome_arquivo, cotacoes, _atributos_cambio = st.session_state["taxas_cambio"]
                if arquivo_cambio is None:
                    st.caption(f"Em uso: {_nome_arquivo}, enviado nesta sessão.")
            else:
                st.info("Envie o arquivo de cotações para calcular.")
                falta_cotacao = True
        elif fonte_cambio == "bcb":
            if data_contratacao > date.today():
                st.caption("A contratação é posterior a hoje: ainda não há cotações.")
            else:
                try:
                    cotacoes, _atributos_cambio = consultar_cambio(
                        _moeda, data_contratacao - relativedelta(days=10), date.today()
                    )
                except Exception as erro:
                    st.error(
                        f"Não foi possível consultar as cotações no Banco Central: {erro}. "
                        "Tente de novo em instantes ou use a opção de arquivo."
                    )
                    st.stop()
        if cotacoes is not None:
            st.caption(
                f"Cotações de {cotacoes.index[0]:%d/%m/%Y} a {cotacoes.index[-1]:%d/%m/%Y} "
                f"({_atributos_cambio['origem']}); última: {fmt_br(float(cotacoes.iloc[-1]), 4)}."
            )

    if opcao_indice == "Sem correção":
        if _moeda == "R$":
            st.caption("Este contrato não tem correção monetária: não há taxas a informar.")
    else:
        indice = nome_indice
        indice_di = nome_indice.upper() in ("CDI", "SELIC")
        hoje = date.today()

        # ---- Histórico: taxas já realizadas -------------------------------
        rotulos_historico = {
            "nenhum": "Não usar (só projeção)",
            "arquivo": "Arquivo (Excel ou CSV)",
            "bcb": "Banco Central (consulta automática)",
        }
        _opcoes_historico = ["nenhum", "arquivo", "bcb"] if indice_di else ["nenhum", "arquivo"]
        if st.session_state.get("c_historico") not in _opcoes_historico:
            st.session_state["c_historico"] = "nenhum"
        historico = st.radio(
            "Histórico do índice (taxas já realizadas)",
            _opcoes_historico,
            format_func=rotulos_historico.get,
            key="c_historico",
        )
        atributos_serie = {}
        falta_arquivo = False  # os dois envios aparecem juntos; o cálculo espera ambos
        if historico == "arquivo":
            arquivo = st.file_uploader(
                "Arquivo da série histórica", type=["xlsx", "xls", "csv"],
                help="Aceita o arquivo de taxas diárias do Banco Central (Selic/CDI, "
                     "com a coluna 'Fator diário') ou uma tabela com a data na 1ª "
                     "coluna e o número-índice na 2ª.",
            )
            # O arquivo enviado fica guardado na sessão, para valer também nos
            # outros contratos calculados em seguida, sem novo envio.
            if arquivo is not None:
                try:
                    _serie = ler_serie_indice(arquivo)
                except Exception as erro:
                    st.error(f"Não foi possível ler o arquivo: {erro}")
                    st.stop()
                st.session_state["taxas_serie"] = (arquivo.name, _serie, dict(_serie.attrs))
            if "taxas_serie" in st.session_state:
                _nome_arquivo, indice, atributos_serie = st.session_state["taxas_serie"]
                if arquivo is None:
                    st.caption(f"Em uso: {_nome_arquivo}, enviado nesta sessão.")
            else:
                st.info("Envie o arquivo da série histórica para calcular.")
                falta_arquivo = True
        elif historico == "bcb":
            if data_contratacao >= hoje:
                st.caption("A contratação não é anterior a hoje: ainda não há taxas realizadas.")
            else:
                try:
                    # Começa alguns dias antes, para cobrir contratação em dia não útil.
                    indice, atributos_serie = consultar_bcb(
                        nome_indice, data_contratacao - relativedelta(days=10), hoje
                    )
                except Exception as erro:
                    st.error(
                        f"Não foi possível consultar o Banco Central: {erro}. "
                        "Tente de novo em instantes ou use a opção de arquivo."
                    )
                    st.stop()
        if atributos_serie:
            _inicio, _fim = atributos_serie["periodo"]
            st.caption(
                f"Histórico de {_inicio:%d/%m/%Y} a {_fim:%d/%m/%Y} "
                f"({atributos_serie['origem']})."
            )

        # ---- Projeção: datas futuras --------------------------------------
        rotulos_projecao = {
            "taxa": "Taxa anual fixa",
            "curva_arquivo": "Curva DI x pré da B3 (arquivo)",
            "curva_b3": "Curva DI x pré da B3 (consulta automática)",
        }
        _opcoes_projecao = ["taxa", "curva_arquivo", "curva_b3"] if indice_di else ["taxa"]
        if st.session_state.get("c_projecao") not in _opcoes_projecao:
            st.session_state["c_projecao"] = "taxa"
        projecao = st.radio(
            "Projeção do índice (datas futuras)",
            _opcoes_projecao,
            format_func=rotulos_projecao.get,
            key="c_projecao",
        )
        if projecao == "taxa":
            # Sugestão: a taxa anual do último dia do histórico, quando houver.
            _sugestao = atributos_serie.get("taxa_anual_final")
            _sugestao = None if _sugestao is None else round(_sugestao * 100, 2)
            if st.session_state.pop("_manter_taxa_indice", False):
                # Contrato recém-carregado: vale a taxa salva nele.
                st.session_state["_taxa_sugerida"] = _sugestao
            elif _sugestao is not None and st.session_state.get("_taxa_sugerida") != _sugestao:
                st.session_state["c_taxa_indice"] = _sugestao
                st.session_state["_taxa_sugerida"] = _sugestao
            taxa_indice = st.number_input(
                f"Taxa anual esperada do {nome_indice} (%)",
                min_value=-99.0, step=0.25, format="%.4f", key="c_taxa_indice",
            ) / 100.0
        else:
            if projecao == "curva_arquivo":
                arquivo_curva = st.file_uploader(
                    "Arquivo da curva (TaxaReferencia_PRE_AAAAMMDD.csv)", type=["csv", "xlsx", "xls"],
                    help="Arquivo de taxas referenciais DI x pré baixado no site da B3, "
                         "com as colunas 'Dias Úteis' e 'Preço/Taxa'.",
                )
                if arquivo_curva is not None:
                    try:
                        _curva = ler_curva_b3(arquivo_curva)
                    except Exception as erro:
                        st.error(f"Não foi possível ler o arquivo da curva: {erro}")
                        st.stop()
                    st.session_state["taxas_curva"] = (
                        arquivo_curva.name, _curva, _curva.attrs.get("data_referencia")
                    )
                if "taxas_curva" not in st.session_state:
                    st.info("Envie o arquivo da curva DI x pré para calcular.")
                    falta_arquivo = True
                else:
                    _nome_arquivo, curva_projecao, data_curva = st.session_state["taxas_curva"]
                    if arquivo_curva is None:
                        st.caption(f"Em uso: {_nome_arquivo}, enviado nesta sessão.")
                    if data_curva is None:
                        data_curva = st.date_input(
                            "Data de referência da curva", value=hoje, format="DD/MM/YYYY",
                            help="Não foi possível identificar a data pelo nome do arquivo.",
                        )
            else:
                try:
                    curva_projecao, _atributos_curva = consultar_b3(hoje)
                    data_curva = _atributos_curva["data_referencia"]
                except Exception as erro:
                    st.error(
                        f"Não foi possível consultar a B3 automaticamente: {erro} "
                        "Baixe o arquivo da curva no site da B3 e use a opção "
                        "'Curva DI x pré da B3 (arquivo)'."
                    )
                    st.stop()
            if curva_projecao is not None:
                data_curva = pd.Timestamp(data_curva)
                _curto = curva_projecao["Taxa (% a.a.)"].iloc[0]
                _longo = curva_projecao["Taxa (% a.a.)"].iloc[-1]
                st.caption(
                    f"Curva DI x pré de {data_curva:%d/%m/%Y}: {len(curva_projecao)} vértices, "
                    f"de {fmt_br(_curto)}% a {fmt_br(_longo)}% a.a."
                )
                if (not atributos_serie and not falta_arquivo
                        and pd.Timestamp(data_contratacao) < data_curva):
                    st.warning(
                        "A contratação é anterior à data da curva e não há histórico: "
                        "o período já decorrido é estimado pela taxa do primeiro "
                        "vértice. Para usar as taxas realizadas, informe o histórico."
                    )
        if historico == "bcb" or projecao == "curva_b3":
            if st.button("Atualizar consultas", help="Busca de novo os dados do Banco Central e da B3."):
                st.cache_data.clear()
                st.rerun()
        if falta_arquivo:
            falta_cotacao = True  # o cálculo espera todos os arquivos

    if any(chave in st.session_state for chave in ("taxas_serie", "taxas_curva", "taxas_cambio")):
        if st.button("Esquecer arquivos de taxas enviados",
                     help="Remove os arquivos de taxas e cotações guardados nesta sessão."):
            for _chave_taxa in ("taxas_serie", "taxas_curva", "taxas_cambio"):
                st.session_state.pop(_chave_taxa, None)
            st.rerun()
    if falta_cotacao:
        st.stop()

# Identificação do contrato em cálculo (as regras ficam recolhidas na lateral)
if _contrato_salvo:
    _partes = [
        moeda(valor_contrato),
        f"contratado em {data_contratacao:%d/%m/%Y}",
        (f"{nome_indice} + " if opcao_indice != "Sem correção" else "") + f"{fmt_br(spread * 100)}% a.a.",
        f"base {base_dias}" + (", juros simples" if regime_juros == "simples" else ""),
        "cronograma informado" if usa_cronograma else f"{prazo_total} parcelas, {periodicidade}",
        rotulos_sistema[sistema],
    ]
    st.subheader(f"Contrato: {st.session_state['contrato_selecionado']}")
    st.caption(" · ".join(_partes))

# ---------------------------------------------------------------------- #
# Cronograma de pagamento informado (área principal)
# ---------------------------------------------------------------------- #
cronograma = None
if usa_cronograma:
    # Total a amortizar: saldo devedor inicial (R$) ou 100 (%)
    valor_fee = valor_contrato * fee_inicial if fee_tipo == "percentual" else fee_inicial
    saldo_inicial = valor_contrato + (valor_fee if fee_modo == "financiar" else 0.0)
    total_esperado = 100.0 if sistema == "percentual" else saldo_inicial
    rotulo_amortizacao = "Amortização (%)" if sistema == "percentual" else f"Amortização ({simbolo_moeda()})"

    def novo_cronograma() -> pd.DataFrame:
        return cronograma_padrao(
            data_contratacao, periodicidade, prazo_total, carencia, total_esperado
        )

    estado = st.session_state
    if "cronograma_base" not in estado:
        estado["cronograma_base"] = novo_cronograma()
        estado["cronograma_versao"] = estado.get("cronograma_versao", -1) + 1
        estado["cronograma_unidade"] = "percentual" if sistema == "percentual" else "valor"

    # Ao trocar entre R$ e %, converte os valores já digitados para a nova unidade.
    unidade_atual = "percentual" if sistema == "percentual" else "valor"
    if amortizacao_informada and estado["cronograma_unidade"] != unidade_atual:
        convertido = estado.get("cronograma_editado", estado["cronograma_base"]).copy()
        soma_anterior = float(convertido["Amortização"].sum())
        if soma_anterior > 0:
            convertido["Amortização"] = (
                convertido["Amortização"] / soma_anterior * total_esperado
            ).round(2)
            ultima = convertido.index[convertido["Amortização"] > 0][-1]
            convertido.loc[ultima, "Amortização"] += round(
                total_esperado - float(convertido["Amortização"].sum()), 2
            )
        estado["cronograma_base"] = convertido
        estado["cronograma_versao"] += 1
        estado["cronograma_unidade"] = unidade_atual

    def ao_enviar_cronograma() -> None:
        """Executado quando um arquivo de cronograma é enviado ou removido.

        Carrega o arquivo na tabela e, se ele trouxer amortizações, já seleciona
        o sistema "Informada no cronograma", para que os valores importados
        sejam obedecidos (em SAC/PRICE a amortização seria recalculada).
        """
        enviado = estado.get("upload_cronograma")
        estado.pop("cronograma_erro", None)
        estado.pop("cronograma_aviso", None)
        if enviado is None:
            return
        try:
            lido = ler_cronograma(enviado)
        except Exception as erro:
            estado["cronograma_erro"] = f"Não foi possível ler o arquivo: {erro}"
            return
        tem_amortizacao = "Amortização" in lido.columns and float(lido["Amortização"].sum()) > 0
        if "Amortização" not in lido.columns:
            lido["Amortização"] = 0.0
        estado["cronograma_base"] = lido
        estado["cronograma_versao"] += 1
        estado["cronograma_importado"] = tem_amortizacao
        if tem_amortizacao:
            soma = float(lido["Amortização"].sum())
            unidade = "percentual" if abs(soma - 100.0) <= 0.01 else "valor"
            estado["sistema_amortizacao"] = unidade
            estado["cronograma_unidade"] = unidade  # mantém os valores como vieram
            estado["cronograma_aviso"] = (
                f"Cronograma importado com {len(lido)} parcelas. O sistema de amortização "
                f"foi ajustado para \"{rotulos_sistema[unidade]}\", para seguir os "
                "valores do arquivo."
            )
        else:
            estado["cronograma_aviso"] = (
                f"Cronograma importado com {len(lido)} datas, sem amortizações: "
                "a amortização será calculada pelo sistema selecionado."
            )

    with st.expander("Cronograma de pagamento", expanded=not _contrato_salvo):
        st.write(
            "Edite as datas"
            + (" e a amortização de cada parcela" if amortizacao_informada else "")
            + " diretamente na tabela (use a última linha para incluir parcelas e "
            "a caixa de seleção à esquerda para excluir), ou envie um arquivo."
        )
        col_tabela, col_acoes = st.columns([3, 2])

        with col_acoes:
            if st.button("Recriar pela periodicidade"):
                estado["cronograma_base"] = novo_cronograma()
                estado["cronograma_versao"] += 1
                estado["cronograma_importado"] = False
                estado.pop("cronograma_aviso", None)
            st.file_uploader(
                "Enviar cronograma (Excel ou CSV)", type=["xlsx", "xls", "csv"],
                key="upload_cronograma", on_change=ao_enviar_cronograma,
                help="1ª coluna: data de vencimento (dia/mês/ano). "
                     "2ª coluna (opcional): amortização da parcela.",
            )
            if estado.get("cronograma_erro"):
                st.error(estado["cronograma_erro"])
            if estado.get("cronograma_aviso"):
                st.success(estado["cronograma_aviso"])
            if estado.get("cronograma_importado") and not amortizacao_informada:
                st.warning(
                    f"O cronograma importado tem amortizações, mas o sistema selecionado "
                    f"é {sistema}, que recalcula a amortização e ignora esses valores. "
                    "Para segui-los, escolha \"Informada no cronograma\" em Sistema de "
                    "amortização."
                )

        with col_tabela:
            editado = st.data_editor(
                estado["cronograma_base"],
                key=f"editor_cronograma_{estado['cronograma_versao']}",
                num_rows="dynamic",
                hide_index=True,
                height=320,
                width="stretch",
                column_order=["Data", "Amortização"] if amortizacao_informada else ["Data"],
                column_config={
                    "Data": st.column_config.DateColumn(
                        "Data de vencimento", format="DD/MM/YYYY", required=True
                    ),
                    "Amortização": st.column_config.NumberColumn(
                        rotulo_amortizacao, min_value=0.0, format="%.2f"
                    ),
                },
            )

        editado = editado.dropna(subset=["Data"]).copy()
        editado["Data"] = pd.to_datetime(editado["Data"])
        editado["Amortização"] = pd.to_numeric(editado["Amortização"]).fillna(0.0)
        editado = editado.sort_values("Data").reset_index(drop=True)
        estado["cronograma_editado"] = editado
        soma_divergente = False

        with col_acoes:
            st.download_button(
                "Baixar cronograma atual (modelo Excel)",
                data=cronograma_em_excel(editado[["Data", "Amortização"]], rotulo_amortizacao),
                file_name="cronograma_pagamento.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.write(f"**Parcelas:** {len(editado)}")
            if amortizacao_informada:
                soma = float(editado["Amortização"].sum())
                unidade = "%" if sistema == "percentual" else ""
                prefixo = "" if sistema == "percentual" else f"{simbolo_moeda()} "
                st.write(
                    f"**Soma das amortizações:** {prefixo}{fmt_br(soma)}{unidade}  \n"
                    f"**Deve somar:** {prefixo}{fmt_br(total_esperado)}{unidade}"
                )
                soma_divergente = abs(soma - total_esperado) > 0.01
                if soma_divergente:
                    st.warning(
                        f"Diferença de {prefixo}{fmt_br(soma - total_esperado)}{unidade}. "
                        "Ajuste os valores para calcular."
                    )

    if editado.empty:
        st.info("Inclua ao menos uma parcela no cronograma para calcular.")
        st.stop()
    if soma_divergente:
        st.stop()
    cronograma = editado[["Data", "Amortização"]] if amortizacao_informada else editado[["Data"]]

# ---------------------------------------------------------------------- #
# Cálculo
# ---------------------------------------------------------------------- #
try:
    calculadora = CalculadoraEmprestimo(
        valor_contrato=valor_contrato,
        indice=indice,
        spread=spread,
        data_contratacao=datetime.combine(data_contratacao, datetime.min.time()),
        periodicidade=periodicidade,
        sistema_amortizacao="SAC" if amortizacao_informada else sistema,
        prazo_total=prazo_total,
        carencia=carencia,
        cronograma=cronograma,
        cronograma_tipo="percentual" if sistema == "percentual" else "valor",
        curva_projecao=curva_projecao,
        data_curva=data_curva,
        fee_inicial=fee_inicial,
        base_dias=base_dias,
        regime_juros=regime_juros,
        cotacoes=cotacoes,
        taxa_indice_projetada=taxa_indice,
        juros_carencia=juros_carencia,
        fee_tipo=fee_tipo,
        fee_modo=fee_modo,
        correcao_modo=correcao_modo,
    )
    if isinstance(indice, pd.Series):
        calculadora.definir_indice(nome=nome_indice)

    with st.spinner("Calculando..."):
        pagamentos = calculadora.gerar_tabela().reset_index()
        diaria = calculadora.gerar_tabela_diaria()
        mensal = calculadora.gerar_resumo_mensal()
        diaria_reais = calculadora.gerar_tabela_diaria_reais() if cotacoes is not None else None
        mensal_reais = calculadora.gerar_resumo_mensal_reais() if cotacoes is not None else None
        try:
            custo_efetivo = calculadora.custo_efetivo_anual()
        except ValueError:
            custo_efetivo = None
        arquivo_excel = excel_em_bytes(calculadora)
except (ValueError, ImportError) as erro:
    st.error(f"Não foi possível calcular: {erro}")
    st.stop()

# ---------------------------------------------------------------------- #
# Resultados
# ---------------------------------------------------------------------- #
c1, c2, c3 = st.columns(3)
c4, c5, _ = st.columns(3)
c1.metric("Desembolso líquido", moeda(calculadora.desembolso_liquido))
c2.metric("Total de juros", moeda(pagamentos["Juros"].sum()))
c3.metric("Total de correção", moeda(pagamentos["Correção Monetária"].sum()))
c4.metric("Total pago", moeda(pagamentos["Parcela"].sum()))
c5.metric(
    "Custo efetivo anual",
    "n/d" if custo_efetivo is None else fmt_br(custo_efetivo * 100) + "%",
)

st.download_button(
    "Baixar Excel",
    data=arquivo_excel,
    file_name=f"tabela_emprestimo_{datetime.now():%Y%m%d_%H%M}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

_titulos_abas = ["Tabela de Pagamentos", "Contabilização Mensal", "Cálculo Diário"]
if mensal_reais is not None:
    _titulos_abas += ["Contabilização em R$", "Diário em R$"]
_abas = st.tabs(_titulos_abas + ["Gráficos", "Resumo"])
aba_pag, aba_mensal, aba_diaria = _abas[:3]
aba_graficos, aba_resumo = _abas[-2:]

if mensal_reais is not None:
    with _abas[3]:
        st.caption(
            "Uma linha por mês, em reais: juros apropriados, variação cambial, pagamentos "
            "e saldo no fechamento, pela cotação do último dia de cada mês. "
            "Saldo Final = Saldo Inicial + Juros + Correção + Variação Cambial - Parcela."
        )
        exibir_tabela(mensal_reais)
    with _abas[4]:
        st.caption(
            "Cálculo diário convertido pela cotação de cada dia. A variação cambial do dia "
            "é o saldo anterior na moeda do contrato vezes a mudança da cotação."
        )
        exibir_tabela(diaria_reais)

with aba_pag:
    st.caption("Uma linha por parcela.")
    exibir_tabela(pagamentos)

with aba_mensal:
    st.caption(
        "Uma linha por mês de competência: juros e correção apropriados no mês "
        "(soma do cálculo diário), pagamentos e saldo no fechamento."
    )
    exibir_tabela(mensal)

with aba_diaria:
    st.caption(
        "Apropriação pro rata die. Em cada linha: Saldo Final = Saldo Inicial "
        "+ Correção + Juros - Parcela."
    )
    exibir_tabela(diaria)

with aba_graficos:
    # Saldo devedor no fechamento de cada mês (uma série: o título a identifica)
    st.subheader("Saldo devedor no fechamento de cada mês")
    saldo_mes = mensal[["Competência", "Saldo Devedor Final"]].copy()
    saldo_mes["Saldo"] = saldo_mes["Saldo Devedor Final"].map(moeda)
    grafico_saldo = (
        alt.Chart(saldo_mes)
        .mark_line(color=COR_AMORTIZACAO, strokeWidth=2)
        .encode(
            x=alt.X("Competência:T", title=None, axis=alt.Axis(format="%m/%Y")),
            y=alt.Y("Saldo Devedor Final:Q", title=simbolo_moeda(),
                    axis=alt.Axis(labelExpr=EIXO_BR)),
            tooltip=[
                alt.Tooltip("Competência:T", format="%d/%m/%Y"),
                alt.Tooltip("Saldo:N", title="Saldo devedor"),
            ],
        )
        .properties(height=300)
    )
    st.altair_chart(grafico_saldo, width="stretch")

    # Composição de cada parcela paga
    st.subheader("Composição das parcelas")
    composicao = (
        diaria[diaria["Parcela"] > 0][
            ["Data", "Nº Parcela", "Amortização", "Juros Pagos", "Correção Paga"]
        ]
        .rename(columns={"Juros Pagos": "Juros", "Correção Paga": "Correção monetária"})
        .melt(id_vars=["Data", "Nº Parcela"], var_name="Componente", value_name="Valor")
    )
    if composicao.empty:
        st.info("Não há parcelas pagas neste cenário.")
    else:
        ordem = ["Amortização", "Juros", "Correção monetária"]
        composicao["ordem"] = composicao["Componente"].map(ordem.index)
        composicao["Valor (R$)"] = composicao["Valor"].map(moeda)
        grafico_parcelas = (
            alt.Chart(composicao)
            .mark_bar()
            .encode(
                x=alt.X("Nº Parcela:O", title="Nº da parcela",
                        axis=alt.Axis(labelAngle=0, labelOverlap=True)),
                y=alt.Y("Valor:Q", title=simbolo_moeda(), stack="zero",
                        axis=alt.Axis(labelExpr=EIXO_BR)),
                color=alt.Color(
                    "Componente:N",
                    scale=alt.Scale(
                        domain=ordem,
                        range=[COR_AMORTIZACAO, COR_JUROS, COR_CORRECAO],
                    ),
                    legend=alt.Legend(title=None, orient="top"),
                ),
                order=alt.Order("ordem:Q"),
                tooltip=[
                    alt.Tooltip("Nº Parcela:O"),
                    alt.Tooltip("Data:T", format="%d/%m/%Y", title="Vencimento"),
                    alt.Tooltip("Componente:N"),
                    alt.Tooltip("Valor (R$):N", title="Valor"),
                ],
            )
            .properties(height=320)
        )
        st.altair_chart(grafico_parcelas, width="stretch")
    st.caption("Os valores exatos estão nas abas de tabela e no Excel.")

with aba_resumo:
    linhas = []
    for descricao, valor, formato in calculadora.resumo():
        if valor is None:
            continue
        if isinstance(valor, datetime):
            texto = valor.strftime("%d/%m/%Y")
        elif formato == "0.00%" and not isinstance(valor, str):
            texto = fmt_br(valor * 100) + "%"
        elif formato == "#,##0.00":
            texto = moeda(valor)
        else:
            texto = str(valor)
        linhas.append({"Item": descricao, "Valor": texto})
    st.dataframe(pd.DataFrame(linhas), hide_index=True, width="stretch",
                 height=38 * (len(linhas) + 1))
