from __future__ import annotations

import cgi
import html
import io
import json
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import socket
import tempfile
import threading
import uuid
import webbrowser

import pandas as pd


COLUNAS_EDITAVEIS = [
    "ID Registro",
    "DOCUMENTO",
    "CONTA",
    "DDD",
    "Numero Telefone",
    "Colaboradores SM",
    "Centro de Custo",
    "EMAIL",
    "GERENTE RESPONSAVEL",
    "Status",
    "Data Inicio",
    "Data Fim",
]

COLUNAS_OBRIGATORIAS_BASE = [
    "Numero Telefone",
    "Colaboradores SM",
    "Centro de Custo",
    "EMAIL",
    "GERENTE RESPONSAVEL",
]
COLUNAS_OBRIGATORIAS_ATUALIZACAO = [
    "Numero Telefone",
    "Colaboradores SM",
    "Centro de Custo",
    "EMAIL",
    "GERENTE RESPONSAVEL",
]

ROTULOS_COLUNAS = {
    "DOCUMENTO": "DOCUMENTO",
    "CONTA": "CONTA",
    "DDD": "DDD",
    "Numero Telefone": "Numero Telefone",
    "Colaboradores SM": "Colaboradores SM",
    "Centro de Custo": "Centro de Custo",
    "EMAIL": "EMAIL",
    "GERENTE RESPONSAVEL": "Gerente Responsavel",
}

SINONIMOS = {
    "DOCUMENTO": ["documento"],
    "CONTA": ["conta"],
    "DDD": ["ddd"],
    "Numero Telefone": ["numero telefone", "numero tefone", "telefone", "nÃºmero telefone"],
    "Colaboradores SM": ["colaboradores sm", "nome", "colaborador"],
    "Centro de Custo": ["centro de custo", "centro custo"],
    "EMAIL": ["email", "e-mail"],
    "GERENTE RESPONSAVEL": ["gerente responsavel", "gerente responsÃ¡vel", "gerente resposavel", "gerente resposÃ¡vel", "gerente"],
}

DOWNLOADS: dict[str, str] = {}
ARQUIVO_PADRAO = Path.home() / "Downloads" / "PlanilhaAutomacao" / "Projeto_Controle_Celular.xlsx"
PORTA_PADRAO = 8765


def normalizar_texto(texto: object) -> str:
    valor = str(texto).strip().lower().replace("_", " ")
    return (
        valor.replace("Ã¡", "a")
        .replace("Ã ", "a")
        .replace("Ã£", "a")
        .replace("Ã¢", "a")
        .replace("Ã©", "e")
        .replace("Ãª", "e")
        .replace("Ã­", "i")
        .replace("Ã³", "o")
        .replace("Ã´", "o")
        .replace("Ãµ", "o")
        .replace("Ãº", "u")
        .replace("Ã§", "c")
    )


def padronizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    mapa_aliases = {
        destino: {normalizar_texto(alias) for alias in aliases}
        for destino, aliases in SINONIMOS.items()
    }
    renomear: dict[str, str] = {}
    for coluna in df.columns:
        normalizado = normalizar_texto(coluna)
        for destino, aliases in mapa_aliases.items():
            if normalizado in aliases:
                renomear[str(coluna)] = destino
                break
    return df.rename(columns=renomear)


def validar_colunas(df: pd.DataFrame, obrigatorias: list[str], nome_arquivo: str) -> None:
    faltantes = [ROTULOS_COLUNAS[col] for col in obrigatorias if col not in df.columns]
    if faltantes:
        raise ValueError(
            f"O arquivo '{Path(nome_arquivo).name}' nao possui as colunas obrigatorias: {', '.join(faltantes)}."
        )


def carregar_planilha_upload(item, obrigatorias: list[str]) -> pd.DataFrame:
    if item is None or getattr(item, "file", None) is None:
        raise ValueError("Arquivo nao enviado.")
    conteudo = item.file.read()
    df = pd.read_excel(io.BytesIO(conteudo))
    df = padronizar_colunas(df)
    validar_colunas(df, obrigatorias, getattr(item, "filename", "arquivo.xlsx"))
    return preparar_dataframe(df)


def aplicar_atualizacao(base: pd.DataFrame, atualizacao: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    resultado = base.copy()
    total_alteracoes = 0

    for _, linha_atualizacao in atualizacao.iterrows():
        telefone = str(linha_atualizacao["Numero Telefone"]).strip()
        if not telefone:
            continue

        filtro = resultado["Numero Telefone"].astype(str).str.strip() == telefone
        if not filtro.any():
            continue

        indice = resultado.index[filtro][0]
        for coluna in ["Colaboradores SM", "Centro de Custo", "EMAIL", "GERENTE RESPONSAVEL"]:
            novo = str(linha_atualizacao.get(coluna, "")).strip()
            antigo = str(resultado.at[indice, coluna]).strip()
            if novo and novo != antigo:
                resultado.at[indice, coluna] = novo
                total_alteracoes += 1

    return resultado, total_alteracoes


def dataframe_para_registros(df: pd.DataFrame) -> list[dict[str, str]]:
    registros = []
    for indice, linha in df.iterrows():
        registro = {"id": str(indice)}
        for coluna in COLUNAS_EDITAVEIS:
            registro[coluna] = "" if pd.isna(linha[coluna]) else str(linha[coluna])
        registros.append(registro)
    return registros


def salvar_registros(registros: list[dict[str, str]]) -> str:
    linhas = []
    for registro in registros:
        linhas.append({coluna: str(registro.get(coluna, "")) for coluna in COLUNAS_EDITAVEIS})

    df = preparar_dataframe(pd.DataFrame(linhas, columns=COLUNAS_EDITAVEIS))
    validar_apenas_um_ativo_por_telefone(df)
    token = uuid.uuid4().hex
    pasta = Path(tempfile.gettempdir()) / f"atualizador_planilhas_{token}"
    pasta.mkdir(parents=True, exist_ok=True)
    arquivo_saida = pasta / "Projeto_Controle_Celular_editado.xlsx"
    df.to_excel(arquivo_saida, index=False)
    DOWNLOADS[token] = str(arquivo_saida)
    return token


def persistir_base(registros: list[dict[str, str]]) -> None:
    df = dataframe_de_registros(registros)
    validar_apenas_um_ativo_por_telefone(df)
    ARQUIVO_PADRAO.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(ARQUIVO_PADRAO, index=False)


def normalizar_telefone_backend(valor: object) -> str:
    return (
        str(valor or "")
        .strip()
        .replace(" ", "")
        .replace("-", "")
        .replace("(", "")
        .replace(")", "")
    )


def extrair_ddd(valor: object) -> str:
    telefone = normalizar_telefone_backend(valor)
    return telefone[:2] if len(telefone) >= 2 else ""


def normalizar_nome_backend(valor: object) -> str:
    return " ".join(normalizar_texto(valor).split())


def padronizar_nome_exibicao(valor: object) -> str:
    texto = str(valor or "").strip()
    partes_originais = [parte for parte in texto.split() if parte]
    if not partes_originais:
        return ""
    siglas = {
        "PNLD", "SM", "RJ", "SP", "MG", "ES", "BA", "PR", "SC", "RS", "MS", "MT", "GO",
        "DF", "TO", "PA", "AM", "AC", "RO", "RR", "AP", "MA", "PI", "CE", "RN", "PB",
        "PE", "AL", "SE", "NO", "NE", "CO", "PI3",
    }
    ligacoes = {"da", "de", "do", "das", "dos", "e"}
    resultado = []
    for indice, parte_original in enumerate(partes_originais):
        parte = parte_original.strip()
        parte_lower = parte.lower()
        parte_upper = parte.upper()

        if indice > 0 and parte_lower in ligacoes:
            resultado.append(parte_lower)
            continue

        if parte_upper in siglas:
            resultado.append(parte_upper)
            continue

        if "-" in parte:
            subpartes = []
            for item in parte.split("-"):
                item_lower = item.lower()
                item_upper = item.upper()
                if item_upper in siglas or (item.isupper() and (len(item) <= 5 or any(ch.isdigit() for ch in item))):
                    subpartes.append(item_upper)
                else:
                    subpartes.append(item_lower[:1].upper() + item_lower[1:])
            resultado.append("-".join(subpartes))
            continue

        if parte.isupper() and (len(parte) <= 5 or any(ch.isdigit() for ch in parte)):
            resultado.append(parte_upper)
            continue

        resultado.append(parte_lower[:1].upper() + parte_lower[1:])
    return " ".join(resultado)


def data_hoje() -> str:
    return pd.Timestamp.today().strftime("%d/%m/%Y")


def formatar_data_padrao(valor: object) -> str:
    texto = str(valor or "").strip()
    if not texto or texto.lower() == "nan":
        return ""
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return pd.to_datetime(texto, format=formato, errors="raise").strftime("%d/%m/%Y")
        except Exception:
            continue
    try:
        return pd.to_datetime(texto, dayfirst=True, errors="raise").strftime("%d/%m/%Y")
    except Exception:
        return texto


def validar_apenas_um_ativo_por_telefone(df: pd.DataFrame) -> None:
    return None


def preparar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    for coluna in COLUNAS_EDITAVEIS:
        if coluna not in df.columns:
            df[coluna] = ""
    df = df[COLUNAS_EDITAVEIS].fillna("")
    for coluna in COLUNAS_EDITAVEIS:
        df[coluna] = df[coluna].astype(str).replace("nan", "")
    if "ID Registro" in df.columns:
        ids = []
        for valor in df["ID Registro"].tolist():
            ids.append(str(valor).strip() or uuid.uuid4().hex)
        df["ID Registro"] = ids
    df["DDD"] = [extrair_ddd(valor) for valor in df["Numero Telefone"].tolist()]
    df["Status"] = df["Status"].replace("", "Ativo")
    df["Status"] = [
        "Disponivel" if str(valor).strip().lower() == "desligado" else str(valor).strip() or "Ativo"
        for valor in df["Status"].tolist()
    ]
    df["Colaboradores SM"] = [padronizar_nome_exibicao(valor) for valor in df["Colaboradores SM"].tolist()]
    df["Data Inicio"] = [valor if str(valor).strip() else data_hoje() for valor in df["Data Inicio"].tolist()]
    df["Data Inicio"] = [formatar_data_padrao(valor) or data_hoje() for valor in df["Data Inicio"].tolist()]
    df["Data Fim"] = [formatar_data_padrao(valor) for valor in df["Data Fim"].tolist()]
    return df


def adicionar_apenas_telefones_novos(base: pd.DataFrame, novos: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    base_resultado = base.copy()
    ignorados_mesmo_nome = 0
    identificados_duplicados = 0
    linhas_novas = []

    for _, linha in novos.iterrows():
        telefone = normalizar_telefone_backend(linha["Numero Telefone"])
        if not telefone:
            continue
        nome = normalizar_nome_backend(linha.get("Colaboradores SM", ""))
        existentes = base_resultado[
            base_resultado["Numero Telefone"].apply(normalizar_telefone_backend) == telefone
        ]
        if not existentes.empty:
            nomes_existentes = {
                normalizar_nome_backend(valor)
                for valor in existentes["Colaboradores SM"].tolist()
                if normalizar_nome_backend(valor)
            }
            if nome and nome in nomes_existentes:
                ignorados_mesmo_nome += 1
                continue
            identificados_duplicados += 1
        linha_nova = linha.to_dict()
        linha_nova["ID Registro"] = linha_nova.get("ID Registro") or uuid.uuid4().hex
        linha_nova["Status"] = linha_nova.get("Status") or "Ativo"
        linha_nova["Data Inicio"] = linha_nova.get("Data Inicio") or data_hoje()
        linha_nova["Data Fim"] = ""
        linhas_novas.append(linha_nova)
        base_resultado = pd.concat(
            [base_resultado, pd.DataFrame([linha_nova], columns=COLUNAS_EDITAVEIS)],
            ignore_index=True,
        )

    if not linhas_novas:
        return base.copy(), {
            "adicionados": 0,
            "ignorados_mesmo_nome": ignorados_mesmo_nome,
            "identificados_duplicados": identificados_duplicados,
        }

    df_novos = pd.DataFrame(linhas_novas, columns=COLUNAS_EDITAVEIS)
    combinado = pd.concat([base, df_novos], ignore_index=True)
    return combinado, {
        "adicionados": len(linhas_novas),
        "ignorados_mesmo_nome": ignorados_mesmo_nome,
        "identificados_duplicados": identificados_duplicados,
    }


def carregar_registros_iniciais() -> tuple[list[dict[str, str]], str]:
    if not ARQUIVO_PADRAO.exists():
        return [], "Carregue uma planilha base para comecar."

    try:
        df = pd.read_excel(ARQUIVO_PADRAO)
        df = padronizar_colunas(df)
        validar_colunas(df, COLUNAS_OBRIGATORIAS_BASE, str(ARQUIVO_PADRAO))
        df = preparar_dataframe(df)
        registros = dataframe_para_registros(df)
        return registros, f"Planilha padrao carregada automaticamente. {len(registros)} registros na tela."
    except Exception as exc:
        return [], str(exc)


def dataframe_de_registros(registros: list[dict[str, str]]) -> pd.DataFrame:
    linhas = []
    for registro in registros:
        linha = {}
        for coluna in COLUNAS_EDITAVEIS:
            linha[coluna] = str(registro.get(coluna, ""))
        linhas.append(linha)
    return preparar_dataframe(pd.DataFrame(linhas, columns=COLUNAS_EDITAVEIS))


def pagina_html(registros_iniciais: list[dict[str, str]], mensagem_inicial: str) -> str:
    dados_iniciais_json = json.dumps(registros_iniciais, ensure_ascii=True)
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>SM Educação - Brasil | Controle de Telefonia Celular</title>
  <style>
    :root {{
      --bg: #eaf1f8;
      --card: #ffffff;
      --line: #d3dfef;
      --line-strong: #b8cce6;
      --text: #13325a;
      --muted: #607390;
      --primary: #1859e8;
      --primary-dark: #113fb2;
      --soft: #eef4ff;
      --soft-hover: #e1ebff;
      --danger-bg: #fff1ee;
      --danger-text: #ff4d3d;
      --status: #1a365f;
      --shadow: 0 24px 60px rgba(24, 58, 106, 0.12);
      --shadow-soft: 0 14px 32px rgba(24, 52, 93, 0.08);
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: "Segoe UI", "Trebuchet MS", Tahoma, sans-serif;
      color: var(--text);
      background:
        radial-gradient(circle at top left, rgba(24, 89, 232, 0.14), transparent 24%),
        radial-gradient(circle at top right, rgba(19, 50, 90, 0.08), transparent 22%),
        linear-gradient(180deg, #fdfefe 0%, var(--bg) 100%);
    }}
    .page {{
      max-width: 1180px;
      margin: 0 auto;
      padding: 34px 20px 52px;
    }}
    .hero {{
      padding: 12px 4px 8px;
    }}
    .hero h1 {{
      margin: 0 0 12px;
      max-width: 820px;
      font-size: 2.75rem;
      line-height: 0.98;
      letter-spacing: -0.03em;
      text-wrap: balance;
    }}
    .hero-title-line {{
      display: block;
    }}
    .hero-title-line.sub {{
      margin-top: 6px;
      font-size: 0.76em;
      letter-spacing: -0.025em;
      color: #35557d;
    }}
    .hero p {{
      margin: 0;
      color: var(--muted);
      line-height: 1.6;
      font-size: 1rem;
      max-width: 700px;
    }}
    .card {{
      margin-top: 20px;
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 28px;
      padding: 24px 24px 26px;
      box-shadow: var(--shadow);
    }}
    .card h2 {{
      margin: 0 0 6px;
      font-size: 1.08rem;
      letter-spacing: -0.015em;
    }}
    .card p {{
      margin: 0;
      color: var(--muted);
      line-height: 1.55;
      font-size: 0.96rem;
    }}
    .upload-grid {{
      display: grid;
      grid-template-columns: 1fr;
      gap: 14px;
      margin-top: 18px;
    }}
    .field label {{
      display: block;
      margin-bottom: 9px;
      font-weight: 700;
      font-size: 0.93rem;
      letter-spacing: -0.01em;
    }}
    .field input[type="file"],
    .field input[type="text"] {{
      width: 100%;
      min-height: 52px;
      padding: 13px 16px;
      border-radius: 18px;
      border: 1px solid var(--line-strong);
      background: #ffffff;
      outline: none;
      font-size: 1rem;
      color: var(--text);
      transition: border-color 0.15s ease, box-shadow 0.15s ease, background 0.15s ease;
    }}
    .field input:focus {{
      border-color: #6f98f6;
      background: #ffffff;
      box-shadow: 0 0 0 5px rgba(24, 89, 232, 0.12);
    }}
    .actions {{
      display: flex;
      gap: 12px;
      flex-wrap: wrap;
      margin-top: 16px;
    }}
    .top-actions {{
      display: flex;
      flex-wrap: wrap;
      align-items: stretch;
      gap: 10px 12px;
      margin-top: 16px;
    }}
    .top-actions button {{
      flex: 0 1 260px;
      width: auto;
      max-width: 280px;
      min-height: 52px;
      text-align: center;
      white-space: normal;
      line-height: 1.18;
      padding: 13px 16px;
    }}
    .editor-actions {{
      margin-top: 20px;
      margin-bottom: 20px;
      max-width: 100%;
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
      align-items: stretch;
    }}
    .editor-actions button {{
      width: 100%;
      min-height: 52px;
      text-align: center;
      white-space: normal;
    }}
    button {{
      border: 0;
      border-radius: 19px;
      padding: 13px 18px;
      font-weight: 700;
      font-size: 0.98rem;
      cursor: pointer;
      transition: transform 0.15s ease, box-shadow 0.18s ease, background 0.18s ease;
    }}
    button:hover {{
      transform: translateY(-1px);
    }}
    .btn-primary {{
      background: linear-gradient(180deg, var(--primary) 0%, var(--primary-dark) 100%);
      color: #fff;
      box-shadow: 0 14px 28px rgba(24, 89, 232, 0.24);
    }}
    .btn-soft {{
      background: var(--soft);
      color: var(--text);
      box-shadow: inset 0 0 0 1px rgba(24, 89, 232, 0.05);
    }}
    .btn-soft:hover {{
      background: var(--soft-hover);
    }}
    .btn-danger {{
      background: var(--danger-bg);
      color: var(--danger-text);
    }}
    .editor-grid {{
      display: grid;
      grid-template-columns: minmax(0, 1.4fr) 340px;
      gap: 18px;
      margin-top: 18px;
      align-items: stretch;
    }}
    .info-panel {{
      min-width: 0;
    }}
    .editor-panel {{
      min-width: 0;
      align-self: stretch;
      height: 100%;
      box-sizing: border-box;
      background: linear-gradient(180deg, #ffffff 0%, #f9fbff 100%);
      border: 1px solid var(--line);
      border-radius: 26px;
      padding: 22px 18px 18px;
      box-shadow: var(--shadow-soft);
    }}
    .form-grid {{
      display: grid;
      gap: 14px;
      margin-top: 10px;
    }}
    .editor-title {{
      margin: 0 0 6px;
      font-size: 1.3rem;
      line-height: 1.1;
      letter-spacing: -0.02em;
    }}
    .editor-subtitle {{
      margin: 0;
      color: var(--muted);
      line-height: 1.55;
      font-size: 0.95rem;
    }}
    .status {{
      margin-top: 18px;
      padding: 17px 18px;
      border-radius: 22px;
      background: var(--status);
      color: #f5f8ff;
      white-space: pre-line;
      line-height: 1.5;
      box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.06);
    }}
    .download-area {{
      margin-top: 14px;
    }}
    .preview-card {{
      margin-top: 18px;
      border: 1px solid var(--line);
      border-radius: 24px;
      overflow: hidden;
      background: #ffffff;
      box-shadow: var(--shadow-soft);
    }}
    .preview-head {{
      padding: 16px 18px;
      border-bottom: 1px solid var(--line);
      background: linear-gradient(180deg, #fcfdff 0%, #f3f8ff 100%);
      font-weight: 700;
      font-size: 1.02rem;
    }}
    .preview-wrap {{
      height: 820px;
      max-height: 820px;
      overflow: auto;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      min-width: 860px;
    }}
    th, td {{
      padding: 12px 12px;
      text-align: left;
      border-bottom: 1px solid #e9eff8;
      font-size: 0.93rem;
      white-space: nowrap;
    }}
    th {{
      position: sticky;
      top: 0;
      background: #f3f8ff;
      z-index: 1;
      font-size: 0.9rem;
      letter-spacing: -0.01em;
    }}
    .preview-row {{
      cursor: pointer;
      transition: background 0.15s ease, box-shadow 0.15s ease;
    }}
    .preview-row:hover {{
      background: #edf4ff;
    }}
    .preview-row.selected {{
      background: #e4eeff;
      box-shadow: inset 4px 0 0 #2663eb;
    }}
    .preview-row.duplicate {{
      background: #fff6e2;
    }}
    .preview-row.selected.duplicate {{
      background: #ffecbf;
      box-shadow: inset 3px 0 0 #f59e0b;
    }}
    .preview-empty {{
      padding: 16px;
      color: var(--muted);
    }}
    .download-link {{
      display: inline-flex;
      align-items: center;
      min-height: 42px;
      padding: 10px 14px;
      border-radius: 999px;
      text-decoration: none;
      background: #f8fbff;
      border: 1px solid var(--line);
      color: var(--text);
      font-weight: 700;
    }}
    .search {{
      margin-top: 12px;
      margin-bottom: 14px;
      padding: 18px;
      border: 1px solid var(--line);
      border-radius: 24px;
      background: linear-gradient(180deg, #ffffff 0%, #f6faff 100%);
      box-shadow: var(--shadow-soft);
    }}
    .search-note {{
      margin-top: 10px;
      color: var(--muted);
      font-size: 0.91rem;
      line-height: 1.5;
    }}
    .search-count {{
      margin-top: 12px;
      font-size: 0.9rem;
      font-weight: 700;
      color: var(--text);
    }}
    .empty {{
      display: none;
      padding: 18px;
      border-radius: 18px;
      border: 1px dashed var(--line-strong);
      color: var(--muted);
      background: #fbfdff;
    }}
    .progress-card {{
      margin-top: 14px;
      display: none;
      gap: 8px;
    }}
    .progress-card.visible {{
      display: grid;
    }}
    .progress-track {{
      width: 100%;
      height: 14px;
      border-radius: 999px;
      background: #e7eefc;
      overflow: hidden;
      border: 1px solid var(--line);
    }}
    .progress-fill {{
      height: 100%;
      width: 0%;
      background: linear-gradient(90deg, var(--primary) 0%, #67a2ff 100%);
      transition: width 0.2s ease;
    }}
    .progress-label {{
      font-size: 0.92rem;
      font-weight: 700;
      color: var(--text);
    }}
    .ddd-summary {{
      display: none;
      margin-top: 18px;
      padding: 18px;
      border: 1px solid var(--line);
      border-radius: 22px;
      background: linear-gradient(180deg, #f9fbff 0%, #ffffff 100%);
      box-shadow: var(--shadow-soft);
    }}
    .ddd-summary.visible {{
      display: block;
    }}
    .ddd-summary-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
    }}
    .ddd-summary-head h3 {{
      margin: 0;
      font-size: 1.05rem;
    }}
    .ddd-summary-head p {{
      margin: 4px 0 0;
      color: var(--muted);
      font-size: 0.92rem;
    }}
    .ddd-close {{
      min-height: 40px;
      padding: 10px 14px;
    }}
    .ddd-bars {{
      display: grid;
      gap: 12px;
    }}
    .ddd-bar-row {{
      display: grid;
      grid-template-columns: 54px minmax(0, 1fr) 48px;
      align-items: center;
      gap: 12px;
    }}
    .ddd-bar-label,
    .ddd-bar-value {{
      font-weight: 700;
      font-size: 0.95rem;
    }}
    .ddd-bar-track {{
      height: 24px;
      border-radius: 999px;
      background: #e8efff;
      overflow: hidden;
      border: 1px solid var(--line);
    }}
    .ddd-bar-fill {{
      height: 100%;
      border-radius: 999px;
      background: linear-gradient(90deg, #ffb000 0%, #2d6af6 50%, #7b43d4 100%);
    }}
    .ddd-empty {{
      color: var(--muted);
      padding: 10px 0;
    }}
    .history-card {{
      display: none;
      margin-top: 18px;
      padding: 18px;
      border: 1px solid var(--line);
      border-radius: 22px;
      background: linear-gradient(180deg, #f9fbff 0%, #ffffff 100%);
      box-shadow: var(--shadow-soft);
    }}
    .history-card.visible {{
      display: block;
    }}
    .history-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
    }}
    .history-head h3 {{
      margin: 0;
      font-size: 1.05rem;
    }}
    .history-head p {{
      margin: 4px 0 0;
      color: var(--muted);
      font-size: 0.92rem;
    }}
    .history-actions {{
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }}
    @media (max-width: 980px) {{
      .upload-grid,
      .editor-grid {{
        grid-template-columns: 1fr;
      }}
      .hero h1 {{
        font-size: 2.3rem;
      }}
      .page {{
        padding: 16px;
      }}
    }}
    @media (max-width: 640px) {{
      .top-actions button {{
        flex-basis: 100%;
        max-width: none;
      }}
    }}
  </style>
</head>
<body>
  <div class="page">
    <section class="hero">
      <h1>
        <span class="hero-title-line">SM Educação - Brasil</span>
        <span class="hero-title-line sub">Controle de Telefonia Celular</span>
      </h1>
      <p>Aplicacao web local para revisar, editar e manter a base atualizada da operacao no Brasil.</p>
    </section>

    <section class="card">
      <h2>Carregar arquivos</h2>
      <p>Importe novos registros sem repetir numeros de telefone ja existentes e edite tudo no navegador.</p>
      <form id="uploadForm">
        <div class="upload-grid">
          <div class="field">
            <label for="baseFile">Planilha para importar</label>
            <input id="baseFile" name="base" type="file" accept=".xlsx,.xls">
          </div>
        </div>
        <div class="top-actions">
          <button class="btn-primary" type="button" id="btnCarregar">Importar novos registros</button>
          <button class="btn-soft" type="button" id="btnAtivos">Numeros Ativos</button>
          <button class="btn-soft" type="button" id="btnDisponiveis">Numeros Disponiveis</button>
          <button class="btn-soft" type="button" id="btnDuplicados">Identificar duplicados</button>
          <button class="btn-soft" type="button" id="btnHistorico">Consultar Historico</button>
          <button class="btn-soft" type="button" id="btnResumoDDD">Resumo por DDD</button>
          <button class="btn-primary" type="button" id="btnGerarResultado">Download Planilha Atualizada</button>
        </div>
        <div class="top-actions">
          <button class="btn-soft" type="button" id="btnCentroMassa">Alterar Centro de Custo - Todos</button>
          <button class="btn-soft" type="button" id="btnGerenteMassa">Alterar Gerente Responsavel - Todos</button>
        </div>
        <div class="progress-card" id="importProgressCard">
          <div class="progress-label" id="importProgressLabel">Importando registros... 0%</div>
          <div class="progress-track">
            <div class="progress-fill" id="importProgressFill"></div>
          </div>
        </div>
        <div class="ddd-summary" id="dddSummaryCard">
          <div class="ddd-summary-head">
            <div>
              <h3>Quantidade por DDD</h3>
              <p id="dddSummaryText">Resumo dos registros exibidos na tela.</p>
            </div>
            <button class="btn-soft ddd-close" type="button" id="btnFecharDDD">Fechar</button>
          </div>
          <div class="ddd-bars" id="dddBars"></div>
        </div>
        <div class="history-card" id="historyCard">
          <div class="history-head">
            <div>
              <h3>Consultar Historico</h3>
              <p id="historyText">Escolha um filtro para consultar linhas desativadas e reaproveitadas.</p>
            </div>
            <button class="btn-soft ddd-close" type="button" id="btnFecharHistorico">Fechar</button>
          </div>
          <div class="history-actions">
            <button class="btn-soft" type="button" id="btnHistoricoReaproveitado">Historico Reaproveitado</button>
            <button class="btn-soft" type="button" id="btnHistoricoDisponivel">Historico Disponivel</button>
            <button class="btn-soft" type="button" id="btnHistoricoTelefone">Historico por Numero Telefone</button>
            <button class="btn-soft" type="button" id="btnHistoricoLimpar">Limpar Historico</button>
          </div>
        </div>
      </form>
    </section>

    <section class="card">
      <div class="editor-grid">
        <div class="info-panel">
            <div class="field search">
              <label for="busca">Pesquisar</label>
            <input id="busca" type="text" placeholder="Digite telefone, nome, centro de custo, email ou gerente">
              <div class="search-note">A pesquisa funciona em tempo real enquanto voce digita.</div>
              <div class="search-count" id="searchCount">0 registros visiveis</div>
            </div>
          <div class="preview-card">
            <div class="preview-head">Informacoes da planilha</div>
            <div class="preview-wrap" id="previewWrap"></div>
          </div>
        </div>
        <div class="editor-panel">
          <h3 class="editor-title">Editor online</h3>
          <p class="editor-subtitle">Salve as alteracoes em tempo real na memoria da aplicacao.</p>
          <div class="actions editor-actions">
            <button class="btn-primary" type="button" id="btnSalvar">Salvar edicao</button>
            <button class="btn-soft" type="button" id="btnNovo">Novo registro</button>
            <button class="btn-soft" type="button" id="btnDesligar">Desligar colaborador</button>
            <button class="btn-soft" type="button" id="btnReativar">Reativar numero</button>
            <button class="btn-soft" type="button" id="btnDesfazer">Desfazer Alteração</button>
            <button class="btn-danger" type="button" id="btnExcluir">Excluir selecionado</button>
          </div>
          <div class="form-grid">
            <div class="field">
              <label for="status">Status</label>
              <input id="status" type="text" autocomplete="off">
            </div>
            <div class="field">
              <label for="ddd">DDD</label>
              <input id="ddd" type="text" autocomplete="off" readonly>
            </div>
            <div class="field">
              <label for="dataInicio">Data Inicio</label>
              <input id="dataInicio" type="text" autocomplete="off" placeholder="DD/MM/YYYY">
            </div>
            <div class="field">
              <label for="dataFim">Data Fim</label>
              <input id="dataFim" type="text" autocomplete="off" placeholder="DD/MM/YYYY">
            </div>
              <div class="field">
               <label for="telefone">Numero Telefone</label>
                <input id="telefone" type="text" autocomplete="off">
            </div>
            <div class="field">
              <label for="colaborador">Colaboradores SM</label>
              <input id="colaborador" type="text" autocomplete="off">
            </div>
            <div class="field">
              <label for="centro">Centro de Custo</label>
              <input id="centro" type="text" autocomplete="off">
            </div>
            <div class="field">
              <label for="email">EMAIL</label>
              <input id="email" type="text" inputmode="email" autocomplete="off">
            </div>
            <div class="field">
              <label for="gerente">Gerente Responsavel</label>
              <input id="gerente" type="text" autocomplete="off">
            </div>
          </div>

          <div class="status" id="statusBox">{html.escape(mensagem_inicial)}</div>
          <div class="download-area" id="downloadArea"></div>
        </div>
      </div>
    </section>
  </div>

  <script>
    const state = {{
      records: {dados_iniciais_json},
      selectedId: null,
      nextId: 1,
      query: "",
      baseLoaded: false,
      centroGrupoOrigem: null,
      duplicatePhones: new Set(),
      showOnlyDuplicates: false,
      duplicateFocusPhone: null,
      statusFilter: "todos",
      historyFilter: "nenhum",
      historyPhone: "",
      lastUndoState: null,
    }};
    let persistTimer = null;

    const fields = {{
      "DDD": document.getElementById("ddd"),
      "Status": document.getElementById("status"),
      "Data Inicio": document.getElementById("dataInicio"),
      "Data Fim": document.getElementById("dataFim"),
      "Numero Telefone": document.getElementById("telefone"),
      "Colaboradores SM": document.getElementById("colaborador"),
      "Centro de Custo": document.getElementById("centro"),
      "EMAIL": document.getElementById("email"),
      "GERENTE RESPONSAVEL": document.getElementById("gerente"),
    }};

    const statusBox = document.getElementById("statusBox");
    const downloadArea = document.getElementById("downloadArea");
    const searchInput = document.getElementById("busca");
    const searchCount = document.getElementById("searchCount");
    const baseFile = document.getElementById("baseFile");
    const previewWrap = document.getElementById("previewWrap");
    const importProgressCard = document.getElementById("importProgressCard");
    const importProgressFill = document.getElementById("importProgressFill");
    const importProgressLabel = document.getElementById("importProgressLabel");
    const dddSummaryCard = document.getElementById("dddSummaryCard");
    const dddBars = document.getElementById("dddBars");
    const dddSummaryText = document.getElementById("dddSummaryText");
    const historyCard = document.getElementById("historyCard");
    const historyText = document.getElementById("historyText");
    let importProgressTimer = null;

    function escapeHtml(value) {{
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;");
    }}

    function setStatus(text) {{
      statusBox.textContent = text;
    }}

    function dddStats(records) {{
      const counts = new Map();
      records.forEach((record) => {{
        const ddd = String(record["DDD"] || extrairDDD(record["Numero Telefone"]) || "").trim();
        if (!ddd) {{
          return;
        }}
        counts.set(ddd, (counts.get(ddd) || 0) + 1);
      }});
      return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
    }}

    function renderDDDChart() {{
      if (!dddSummaryCard || !dddBars || !dddSummaryText) {{
        return false;
      }}

      const records = orderedRecordsForDisplay(filteredRecords());
      const stats = dddStats(records);
      if (!stats.length) {{
        dddBars.innerHTML = '<div class="ddd-empty">Nenhum DDD encontrado para montar o resumo.</div>';
        dddSummaryText.textContent = "Resumo dos registros exibidos na tela.";
        return true;
      }}
      const maior = Math.max(...stats.map(([, total]) => total), 1);
      dddSummaryText.textContent = "Resumo dos registros exibidos na tela. " + stats.length + " DDDs encontrados.";
      dddBars.innerHTML = stats.map(([ddd, total]) => {{
        const largura = Math.max(10, Math.round((total / maior) * 100));
        return (
          '<div class="ddd-bar-row">' +
            '<div class="ddd-bar-label">' + escapeHtml(ddd) + '</div>' +
            '<div class="ddd-bar-track"><div class="ddd-bar-fill" style="width:' + largura + '%"></div></div>' +
            '<div class="ddd-bar-value">' + escapeHtml(total) + '</div>' +
          '</div>'
        );
      }}).join("");
      return true;
    }}

    function cloneRecords(records = state.records) {{
      return records.map((record) => ({{ ...record }}));
    }}

    function rememberUndoState(kind) {{
      state.lastUndoState = {{
        kind,
        records: cloneRecords(),
        selectedId: state.selectedId,
        query: state.query,
        showOnlyDuplicates: state.showOnlyDuplicates,
        duplicateFocusPhone: state.duplicateFocusPhone,
        statusFilter: state.statusFilter,
      }};
    }}

    function setImportProgress(percent, message = "Importando registros...") {{
      const value = Math.max(0, Math.min(100, Number(percent) || 0));
      importProgressCard.classList.add("visible");
      importProgressFill.style.width = value + "%";
      importProgressLabel.textContent = message + " " + value + "%";
    }}

    function hideImportProgress() {{
      if (importProgressTimer) {{
        clearInterval(importProgressTimer);
        importProgressTimer = null;
      }}
      setTimeout(() => {{
        importProgressCard.classList.remove("visible");
        importProgressFill.style.width = "0%";
        importProgressLabel.textContent = "Importando registros... 0%";
      }}, 700);
    }}

    function startFakeImportProgress() {{
      if (importProgressTimer) {{
        clearInterval(importProgressTimer);
      }}
      let current = 0;
      setImportProgress(current);
      importProgressTimer = setInterval(() => {{
        if (current >= 90) {{
          clearInterval(importProgressTimer);
          importProgressTimer = null;
          return;
        }}
        current += current < 60 ? 12 : 5;
        setImportProgress(Math.min(current, 90));
      }}, 180);
    }}

    function hoje() {{
      const agora = new Date();
      const dia = String(agora.getDate()).padStart(2, "0");
      const mes = String(agora.getMonth() + 1).padStart(2, "0");
      const ano = String(agora.getFullYear());
      return dia + "/" + mes + "/" + ano;
    }}

    async function persistRecords(message, options = {{ silent: false }}) {{
      let response;
      try {{
        response = await fetch("/api/persistir", {{
          method: "POST",
          headers: {{ "Content-Type": "application/json" }},
          body: JSON.stringify({{ records: state.records }}),
        }});
      }} catch (error) {{
        throw new Error("Conexao com a aplicacao foi perdida. Reabra pelo arquivo abrir_atualizador.bat e tente novamente.");
      }}

      if (!response.ok) {{
        throw new Error(await response.text());
      }}

      if (!options.silent && message) {{
        setStatus(message);
      }}
    }}

    function schedulePersist(message) {{
      if (persistTimer) {{
        clearTimeout(persistTimer);
      }}
      persistTimer = setTimeout(async () => {{
        try {{
          await persistRecords(message);
        }} catch (error) {{
          setStatus("Erro ao salvar na base: " + error.message);
        }}
      }}, 500);
    }}

    function formValues() {{
      const values = {{}};
      Object.entries(fields).forEach(([key, input]) => {{
        values[key] = input.value.trim();
      }});
      return values;
    }}

    function selectedRecord() {{
      return state.records.find((item) => item.id === state.selectedId) || null;
    }}

    function codigoCentroCusto(valor) {{
      const texto = String(valor ?? "").trim();
      const match = texto.match(/[0-9]+/);
      return match ? match[0] : texto;
    }}

    function normalizarTelefone(valor) {{
      return String(valor ?? "").replaceAll(" ", "").replaceAll("-", "").replaceAll("(", "").replaceAll(")", "");
    }}

    function extrairDDD(valor) {{
      const telefone = normalizarTelefone(valor);
      return telefone.length >= 2 ? telefone.slice(0, 2) : "";
    }}

    function statusNormalizado(record) {{
      return String(record?.["Status"] || "").trim().toLowerCase();
    }}

    function registroOculto(record) {{
      return statusNormalizado(record) === "reaproveitado";
    }}

    function visibleRecordsBase() {{
      return state.records.filter((record) => !registroOculto(record));
    }}

    function historyRecordsBase() {{
      if (state.historyFilter === "reaproveitado") {{
        return state.records.filter((record) => statusNormalizado(record) === "reaproveitado");
      }}
      if (state.historyFilter === "disponivel") {{
        return state.records.filter((record) => statusNormalizado(record) === "disponivel");
      }}
      if (state.historyFilter === "telefone") {{
        const alvo = normalizarTelefone(state.historyPhone);
        return state.records.filter((record) => normalizarTelefone(record["Numero Telefone"]) === alvo);
      }}
      return visibleRecordsBase();
    }}

    function validarUmAtivoPorTelefone() {{
      return null;
    }}

    function normalizarNome(valor) {{
      return String(valor ?? "")
        .toLowerCase()
        .split(" ")
        .filter(Boolean)
        .map((parte) => parte.charAt(0).toUpperCase() + parte.slice(1))
        .join(" ");
    }}

    function emailValido(valor) {{
      const texto = String(valor ?? "").trim();
      if (!texto) {{
        return true;
      }}
      return /^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(texto);
    }}

    function fillForm(record) {{
      const source = record || {{
        "DDD": "",
        "Status": "Ativo",
        "Data Inicio": hoje(),
        "Data Fim": "",
        "Numero Telefone": "",
        "Colaboradores SM": "",
        "Centro de Custo": "",
        "EMAIL": "",
        "GERENTE RESPONSAVEL": "",
      }};
      Object.entries(fields).forEach(([key, input]) => {{
        input.value = source[key] || "";
      }});
      state.centroGrupoOrigem = source["Centro de Custo"] || "";
    }}

    function filteredRecords() {{
      let records = historyRecordsBase();
      if (state.historyFilter === "nenhum" && state.statusFilter !== "todos") {{
        records = records.filter((record) => {{
          const status = statusNormalizado(record);
          if (state.statusFilter === "disponivel") {{
            return status === "disponivel";
          }}
          return status === state.statusFilter;
        }});
      }}
      if (state.showOnlyDuplicates) {{
        records = records.filter((record) => {{
          const telefone = normalizarTelefone(record["Numero Telefone"]);
          return state.duplicatePhones.has(telefone) || (state.duplicateFocusPhone && telefone === state.duplicateFocusPhone);
        }});
      }}
      const query = state.query.trim().toLowerCase();
      if (!query) {{
        return records;
      }}
      return records.filter((record) =>
        Object.values(record).some((value) => String(value).toLowerCase().includes(query))
      );
    }}

    function orderedRecordsForDisplay(records) {{
      const posicaoOriginal = new Map(state.records.map((record, index) => [record.id, index]));
      return [...records].sort((a, b) => {{
        const telefoneA = normalizarTelefone(a["Numero Telefone"]);
        const telefoneB = normalizarTelefone(b["Numero Telefone"]);
        const duplicadoA = state.duplicatePhones.has(telefoneA);
        const duplicadoB = state.duplicatePhones.has(telefoneB);

        if (state.showOnlyDuplicates) {{
          if (telefoneA !== telefoneB) {{
            return telefoneA.localeCompare(telefoneB);
          }}
          return (posicaoOriginal.get(a.id) ?? 0) - (posicaoOriginal.get(b.id) ?? 0);
        }}

        if (duplicadoA !== duplicadoB) {{
          return duplicadoA ? -1 : 1;
        }}
        if (duplicadoA && duplicadoB && telefoneA !== telefoneB) {{
          return telefoneA.localeCompare(telefoneB);
        }}
        return (posicaoOriginal.get(a.id) ?? 0) - (posicaoOriginal.get(b.id) ?? 0);
      }});
    }}

    function recalcularDuplicados() {{
      const counts = new Map();
      historyRecordsBase().forEach((record) => {{
        const telefone = normalizarTelefone(record["Numero Telefone"]);
        if (!telefone) {{
          return;
        }}
        counts.set(telefone, (counts.get(telefone) || 0) + 1);
      }});
      state.duplicatePhones = new Set(
        [...counts.entries()].filter(([, total]) => total > 1).map(([telefone]) => telefone)
      );
    }}

    function renderPreview() {{
      const records = orderedRecordsForDisplay(filteredRecords());
      if (!records.length) {{
        previewWrap.innerHTML = '<div class="preview-empty">Nenhum registro carregado para visualizar.</div>';
        return;
      }}

      const headers = [
        "Status",
        "DDD",
        "Numero Telefone",
        "Colaboradores SM",
        "Centro de Custo",
        "EMAIL",
        "GERENTE RESPONSAVEL",
        "Data Inicio",
        "Data Fim"
      ];

      const headHtml = headers.map((header) => '<th>' + escapeHtml(header) + '</th>').join("");
      const rowsHtml = records.map((record) => {{
        const id = escapeHtml(record.id || "");
        const isDuplicate = state.duplicatePhones.has(normalizarTelefone(record["Numero Telefone"]));
        return (
          '<tr class="preview-row' + (record.id === state.selectedId ? ' selected' : '') + (isDuplicate ? ' duplicate' : '') + '" data-record-id="' + id + '">' +
            headers.map((header) => '<td>' + escapeHtml(record[header] || "") + '</td>').join("") +
          '</tr>'
        );
      }}).join("");

      previewWrap.innerHTML =
        '<table><thead><tr>' + headHtml + '</tr></thead><tbody>' + rowsHtml + '</tbody></table>';

      previewWrap.querySelectorAll(".preview-row").forEach((row) => {{
        row.addEventListener("click", () => {{
          state.selectedId = row.dataset.recordId;
          fillForm(selectedRecord());
          renderPreview();
          setStatus("Registro carregado no editor online.");
        }});
      }});
    }}

    function renderList() {{
      recalcularDuplicados();
      const records = orderedRecordsForDisplay(filteredRecords());
      searchCount.textContent = records.length + " registros visiveis";
      if (!records.length) {{
        fillForm(null);
        renderPreview();
        return;
      }}
      if (!records.some((item) => item.id === state.selectedId)) {{
        state.selectedId = records[0].id;
      }}

      fillForm(selectedRecord());

      renderPreview();
      if (dddSummaryCard.classList.contains("visible")) {{
        renderDDDChart();
      }}
    }}

    function loadPayload(payload, successMessage) {{
      state.records = payload.records || [];
      state.nextId = state.records.length + 1;
      state.centroGrupoOrigem = null;
      state.showOnlyDuplicates = false;
      state.duplicateFocusPhone = null;
      state.statusFilter = "todos";
      state.historyFilter = "nenhum";
      state.historyPhone = "";
      state.selectedId = filteredRecords().length ? filteredRecords()[0].id : null;
      downloadArea.innerHTML = "";
      renderList();
      setStatus(successMessage);
    }}

    async function postForm(url) {{
      const formData = new FormData();
      if (baseFile.files[0]) {{
        formData.append("base", baseFile.files[0]);
      }}
      if (state.records.length) {{
        formData.append("records_json", JSON.stringify(state.records));
      }}

      const response = await fetch(url, {{
        method: "POST",
        body: formData
      }});

      if (!response.ok) {{
        throw new Error(await response.text());
      }}
      return response.json();
    }}

    document.getElementById("btnCarregar").addEventListener("click", async () => {{
      if (!baseFile.files.length) {{
        setStatus("Selecione uma planilha para importar.");
        return;
      }}
      startFakeImportProgress();
      try {{
        const payload = await postForm("/api/carregar-base");
        setImportProgress(100, "Importacao concluida.");
        state.baseLoaded = true;
        loadPayload(payload, payload.message || "Planilha base carregada com sucesso.");
      }} catch (error) {{
        setImportProgress(100, "Importacao finalizada.");
        setStatus(error.message);
      }} finally {{
        hideImportProgress();
      }}
    }});

    document.getElementById("btnGerarResultado").addEventListener("click", async () => {{
      const registro = selectedRecord();
      if (registro) {{
        Object.assign(registro, formValues());
      }}

      if (!state.records.length) {{
        setStatus("Carregue os dados antes de gerar o resultado.");
        return;
      }}

      setStatus("Gerando planilha final...");
      downloadArea.innerHTML = "";
      let response;
      try {{
        response = await fetch("/api/exportar", {{
          method: "POST",
          headers: {{ "Content-Type": "application/json" }},
          body: JSON.stringify({{ records: state.records }}),
        }});
      }} catch (error) {{
        setStatus("Conexao com a aplicacao foi perdida. Reabra pelo arquivo abrir_atualizador.bat e tente novamente.");
        return;
      }}

      if (!response.ok) {{
        setStatus(await response.text());
        return;
      }}

      const payload = await response.json();
      downloadArea.innerHTML = "";
      const link = document.createElement("a");
      link.href = payload.download_url;
      link.download = "Projeto_Controle_Celular_editado.xlsx";
      document.body.appendChild(link);
      link.click();
      link.remove();
      setStatus("Resultado gerado com sucesso.");
    }});

    document.getElementById("btnResumoDDD").addEventListener("click", () => {{
      try {{
        historyCard.classList.remove("visible");
        dddSummaryCard.classList.add("visible");
        const ok = renderDDDChart();
        if (!ok) {{
          setStatus("Nao foi possivel abrir o Resumo por DDD.");
          return;
        }}
        dddSummaryCard.scrollIntoView({{ behavior: "smooth", block: "nearest" }});
        setStatus("Resumo por DDD exibido com sucesso.");
      }} catch (error) {{
        setStatus("Erro ao abrir Resumo por DDD: " + error.message);
      }}
    }});

    document.getElementById("btnFecharDDD").addEventListener("click", () => {{
      dddSummaryCard.classList.remove("visible");
    }});

    document.getElementById("btnHistorico").addEventListener("click", () => {{
      historyCard.classList.add("visible");
      setStatus("Escolha um filtro para consultar o historico.");
    }});

    document.getElementById("btnFecharHistorico").addEventListener("click", () => {{
      state.historyFilter = "nenhum";
      state.historyPhone = "";
      historyText.textContent = "Escolha um filtro para consultar linhas desativadas e reaproveitadas.";
      historyCard.classList.remove("visible");
      renderList();
      setStatus("Modo historico fechado.");
    }});

    document.getElementById("btnHistoricoReaproveitado").addEventListener("click", () => {{
      state.historyFilter = "reaproveitado";
      state.historyPhone = "";
      historyText.textContent = "Exibindo linhas com status Reaproveitado.";
      renderList();
      setStatus("Historico reaproveitado exibido.");
    }});

    document.getElementById("btnHistoricoDisponivel").addEventListener("click", () => {{
      state.historyFilter = "disponivel";
      state.historyPhone = "";
      historyText.textContent = "Exibindo linhas com status Disponivel.";
      renderList();
      setStatus("Historico disponivel exibido.");
    }});

    document.getElementById("btnHistoricoTelefone").addEventListener("click", () => {{
      const telefone = window.prompt("Informe o Numero Telefone para consultar o historico:");
      if (telefone === null) {{
        return;
      }}
      const telefoneLimpo = normalizarTelefone(telefone);
      if (!telefoneLimpo) {{
        setStatus("Informe um Numero Telefone valido.");
        return;
      }}
      state.historyFilter = "telefone";
      state.historyPhone = telefoneLimpo;
      historyText.textContent = "Exibindo historico do telefone " + telefoneLimpo + ".";
      renderList();
      setStatus("Historico por Numero Telefone exibido.");
    }});

    document.getElementById("btnHistoricoLimpar").addEventListener("click", () => {{
      state.historyFilter = "nenhum";
      state.historyPhone = "";
      historyText.textContent = "Escolha um filtro para consultar linhas desativadas e reaproveitadas.";
      renderList();
      setStatus("Consulta de historico limpa. Nenhum registro foi apagado.");
    }});

    document.getElementById("btnDuplicados").addEventListener("click", () => {{
      recalcularDuplicados();
      state.showOnlyDuplicates = !state.showOnlyDuplicates;
      if (!state.showOnlyDuplicates) {{
        state.duplicateFocusPhone = null;
      }}
      renderList();
      const totalDuplicados = visibleRecordsBase().filter((record) =>
        state.duplicatePhones.has(normalizarTelefone(record["Numero Telefone"]))
      ).length;
      if (!totalDuplicados) {{
        setStatus("Nenhum numero de telefone duplicado foi encontrado.");
        return;
      }}
      setStatus(
        state.showOnlyDuplicates
          ? "Exibindo " + totalDuplicados + " registros com telefone duplicado."
          : "Duplicados identificados e destacados na tabela."
      );
    }});

    document.getElementById("btnAtivos").addEventListener("click", () => {{
      state.statusFilter = state.statusFilter === "ativo" ? "todos" : "ativo";
      renderList();
      setStatus(state.statusFilter === "ativo" ? "Exibindo apenas numeros Ativos." : "Filtro de Ativos removido.");
    }});

    document.getElementById("btnDisponiveis").addEventListener("click", () => {{
      state.statusFilter = state.statusFilter === "disponivel" ? "todos" : "disponivel";
      renderList();
      setStatus(state.statusFilter === "disponivel" ? "Exibindo numeros disponiveis para reutilizacao futura." : "Filtro de Disponiveis removido.");
    }});

    document.getElementById("btnNovo").addEventListener("click", () => {{
      rememberUndoState("alteracao");
      const novo = {{
        id: String(state.nextId++),
        "ID Registro": crypto.randomUUID ? crypto.randomUUID() : String(Date.now()),
        "DDD": "",
        "Status": "Ativo",
        "Data Inicio": hoje(),
        "Data Fim": "",
        "Numero Telefone": "",
        "Colaboradores SM": "",
        "Centro de Custo": "",
        "EMAIL": "",
        "GERENTE RESPONSAVEL": "",
      }};
      state.records.unshift(novo);
      state.selectedId = novo.id;
      searchInput.value = "";
      state.query = "";
      renderList();
      setStatus("Novo registro criado na memoria da aplicacao.");
      schedulePersist("Novo registro salvo na base local.");
    }});

    document.getElementById("btnReativar").addEventListener("click", async () => {{
      const registro = selectedRecord();
      if (!registro) {{
        setStatus("Selecione um numero disponivel antes de reativar.");
        return;
      }}
      if (String(registro["Status"] || "").trim().toLowerCase() !== "disponivel") {{
        setStatus("A reativacao so pode ser feita a partir de um registro com status Disponivel.");
        return;
      }}

      const telefone = (registro["Numero Telefone"] || "").trim();
      if (!telefone) {{
        setStatus("O registro selecionado nao possui Numero Telefone para reaproveitar.");
        return;
      }}

      rememberUndoState("alteracao");
      registro["Status"] = "Reaproveitado";
      if (!String(registro["Data Fim"] || "").trim()) {{
        registro["Data Fim"] = hoje();
      }}

      const novo = {{
        id: String(state.nextId++),
        "ID Registro": crypto.randomUUID ? crypto.randomUUID() : String(Date.now()),
        "DDD": extrairDDD(telefone),
        "Status": "Ativo",
        "Data Inicio": hoje(),
        "Data Fim": "",
        "Numero Telefone": telefone,
        "Colaboradores SM": "",
        "Centro de Custo": "",
        "EMAIL": "",
        "GERENTE RESPONSAVEL": "",
      }};

      state.records.unshift(novo);
      state.selectedId = novo.id;
      searchInput.value = "";
      state.query = "";
      renderList();
      try {{
        await persistRecords("Numero reativado. O historico antigo ficou como Reaproveitado e foi ocultado da tela.");
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnSalvar").addEventListener("click", async () => {{
      const registro = selectedRecord();
      if (!registro) {{
        setStatus("Nenhum registro selecionado.");
        return;
      }}
      rememberUndoState("alteracao");
      Object.assign(registro, formValues());
      if (!emailValido(registro["EMAIL"])) {{
        setStatus("Informe um email valido antes de salvar.");
        renderList();
        return;
      }}
      if (String(registro["Status"] || "").trim().toLowerCase() === "ativo" && !String(registro["Data Inicio"] || "").trim()) {{
        registro["Data Inicio"] = hoje();
      }}
      if (String(registro["Status"] || "").trim().toLowerCase() !== "ativo" && !String(registro["Data Fim"] || "").trim()) {{
        registro["Data Fim"] = hoje();
      }}
      const telefoneConflito = validarUmAtivoPorTelefone();
      if (telefoneConflito) {{
        setStatus("Ja existe mais de um registro Ativo para o telefone " + telefoneConflito + ".");
        renderList();
        return;
      }}
      renderList();
      try {{
        await persistRecords("Edicao salva na base local.");
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnExcluir").addEventListener("click", async () => {{
      if (!state.selectedId) {{
        setStatus("Nenhum registro selecionado.");
        return;
      }}
      const registro = selectedRecord();
      if (!registro) {{
        setStatus("Nenhum registro selecionado.");
        return;
      }}
      const telefoneSelecionado = normalizarTelefone(registro["Numero Telefone"]);
      const haviaDuplicado = visibleRecordsBase().filter((item) =>
        normalizarTelefone(item["Numero Telefone"]) === telefoneSelecionado
      ).length > 1;
      rememberUndoState("exclusao");

      state.records = state.records.filter((item) => item.id !== state.selectedId);
      if (haviaDuplicado && state.showOnlyDuplicates) {{
        state.duplicateFocusPhone = telefoneSelecionado;
        const restante = state.records.find((item) => normalizarTelefone(item["Numero Telefone"]) === telefoneSelecionado);
        state.selectedId = restante ? restante.id : (state.records[0]?.id || null);
      }} else {{
        state.selectedId = state.records.length ? state.records[0].id : null;
      }}
      state.centroGrupoOrigem = null;
      renderList();
      try {{
        await persistRecords(
          haviaDuplicado
            ? "Somente o registro selecionado foi excluido. O item que sobrou continua selecionado no modo de duplicados."
            : "Registro removido da base local."
        );
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnDesligar").addEventListener("click", async () => {{
      const registro = selectedRecord();
      if (!registro) {{
        setStatus("Nenhum registro selecionado.");
        return;
      }}
      rememberUndoState("alteracao");
      registro["Status"] = "Disponivel";
      if (!String(registro["Data Inicio"] || "").trim()) {{
        registro["Data Inicio"] = hoje();
      }}
      registro["Data Fim"] = hoje();
      renderList();
      try {{
        await persistRecords("Colaborador marcado como disponivel e historico salvo na base local.");
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnDesfazer").addEventListener("click", async () => {{
      if (!state.lastUndoState?.records) {{
        setStatus("Nenhuma exclusao ou alteracao recente para desfazer.");
        return;
      }}
      const payload = state.lastUndoState;
      state.records = cloneRecords(payload.records);
      state.selectedId = payload.selectedId;
      state.query = payload.query || "";
      searchInput.value = state.query;
      state.showOnlyDuplicates = Boolean(payload.showOnlyDuplicates);
      state.duplicateFocusPhone = payload.duplicateFocusPhone;
      state.statusFilter = payload.statusFilter || "todos";
      state.lastUndoState = null;
      renderList();
      try {{
        await persistRecords(
          payload.kind === "exclusao"
            ? "Ultima exclusao desfeita. A linha voltou para a tabela."
            : "Ultima alteracao desfeita com sucesso."
        );
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnCentroMassa").addEventListener("click", async () => {{
      if (!state.records.length) {{
        setStatus("Carregue os dados antes de aplicar alteracao em massa.");
        return;
      }}
      const registro = selectedRecord();
      if (!registro) {{
        setStatus("Selecione uma linha antes de alterar o centro de custo em massa.");
        return;
      }}
      const centroAtual = (registro["Centro de Custo"] || "").trim();
      const codigoAtual = codigoCentroCusto(centroAtual);
      const valor = window.prompt(
        "Informe o novo Centro de Custo para todos os registros com o mesmo valor do item selecionado:",
        centroAtual
      );
      if (valor === null) {{
        return;
      }}
      rememberUndoState("alteracao");
      let totalAlterados = 0;
      state.records.forEach((record) => {{
        if (codigoCentroCusto(record["Centro de Custo"]) === codigoAtual) {{
          record["Centro de Custo"] = valor.trim();
          totalAlterados += 1;
        }}
      }});
      renderList();
      try {{
        await persistRecords("Centro de Custo salvo na base para " + totalAlterados + " registros iguais.");
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    document.getElementById("btnGerenteMassa").addEventListener("click", async () => {{
      if (!state.records.length) {{
        setStatus("Carregue os dados antes de aplicar alteracao em massa.");
        return;
      }}
      const gerenteAntigo = window.prompt("Informe o nome do Gerente Responsavel atual que deve ser substituido:");
      if (gerenteAntigo === null) {{
        return;
      }}
      const gerenteAntigoNormalizado = gerenteAntigo.trim().toLowerCase();
      if (!gerenteAntigoNormalizado) {{
        setStatus("Informe um Gerente Responsavel antigo valido.");
        return;
      }}
      const gerenteNovo = window.prompt("Informe o novo Gerente Responsavel:");
      if (gerenteNovo === null) {{
        return;
      }}
      const gerenteNovoLimpo = gerenteNovo.trim();
      if (!gerenteNovoLimpo) {{
        setStatus("Informe um novo Gerente Responsavel valido.");
        return;
      }}
      rememberUndoState("alteracao");
      let totalAlterados = 0;
      state.records.forEach((record) => {{
        if (String(record["GERENTE RESPONSAVEL"] || "").trim().toLowerCase() === gerenteAntigoNormalizado) {{
          record["GERENTE RESPONSAVEL"] = gerenteNovoLimpo;
          totalAlterados += 1;
        }}
      }});
      if (!totalAlterados) {{
        setStatus("Nenhum registro foi encontrado com o Gerente Responsavel informado.");
        return;
      }}
      renderList();
      try {{
        await persistRecords("Gerente Responsavel alterado em " + totalAlterados + " registros.");
      }} catch (error) {{
        setStatus("Erro ao salvar na base: " + error.message);
      }}
    }});

    searchInput.addEventListener("input", (event) => {{
      state.query = event.target.value;
      renderList();
    }});

    Object.entries(fields).forEach(([key, input]) => {{
      input.addEventListener("input", () => {{
        const registro = selectedRecord();
        if (!registro) {{
          return;
        }}
        rememberUndoState("alteracao");
        if (key === "Centro de Custo") {{
          const origem = (state.centroGrupoOrigem ?? registro[key] ?? "").trim();
          const codigoOrigem = codigoCentroCusto(origem);
          const novoValor = input.value;
          let totalAlterados = 0;
          state.records.forEach((item) => {{
            if (codigoCentroCusto(item["Centro de Custo"]) === codigoOrigem) {{
              item["Centro de Custo"] = novoValor;
              totalAlterados += 1;
            }}
          }});
          registro[key] = novoValor;
          renderList();
          schedulePersist("Centro de Custo atualizado na base para " + totalAlterados + " registros iguais.");
          return;
        }}
        registro[key] = input.value;
        if (key === "Numero Telefone") {{
          registro["DDD"] = extrairDDD(registro[key]);
          fields["DDD"].value = registro["DDD"];
        }}
        if (key === "EMAIL" && !emailValido(registro[key])) {{
          setStatus("Informe um email valido.");
          return;
        }}
        if (key === "Status") {{
          const status = String(registro[key] || "").trim().toLowerCase();
          if (status === "desligado") {{
            registro[key] = "Disponivel";
            input.value = "Disponivel";
          }}
          if (String(registro[key] || "").trim().toLowerCase() === "ativo") {{
            if (!String(registro["Data Inicio"] || "").trim()) {{
              registro["Data Inicio"] = hoje();
            }}
            registro["Data Fim"] = "";
          }}
          if (String(registro[key] || "").trim().toLowerCase() === "disponivel" && !String(registro["Data Fim"] || "").trim()) {{
            registro["Data Fim"] = hoje();
          }}
          fields["Data Inicio"].value = registro["Data Inicio"] || "";
          fields["Data Fim"].value = registro["Data Fim"] || "";
          const telefoneConflito = validarUmAtivoPorTelefone();
          if (telefoneConflito) {{
            setStatus("Ja existe mais de um registro Ativo para o telefone " + telefoneConflito + ".");
            renderList();
            return;
          }}
        }}
        renderList();
        schedulePersist("Alteracoes salvas automaticamente na base local.");
      }});
    }});

    if (state.records.length) {{
      state.selectedId = state.records[0].id;
      state.nextId = state.records.length + 1;
      state.baseLoaded = true;
    }}

    renderList();
    renderPreview();
  </script>
</body>
</html>"""


class AtualizadorHandler(BaseHTTPRequestHandler):
    def do_GET(self) -> None:
        if self.path == "/":
            registros_iniciais, mensagem_inicial = carregar_registros_iniciais()
            self._send_html(pagina_html(registros_iniciais, mensagem_inicial))
            return
        if self.path.startswith("/download/"):
            self._send_download()
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        if self.path == "/api/carregar-base":
            self._carregar_base()
            return
        if self.path == "/api/atualizar-tabela":
            self._atualizar_tabela()
            return
        if self.path == "/api/persistir":
            self._persistir()
            return
        if self.path == "/api/exportar":
            self._exportar()
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def _ler_form(self):
        return cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": self.headers.get("Content-Type", ""),
            },
        )

    def _carregar_base(self) -> None:
        try:
            form = self._ler_form()
            if "base" in form and "records_json" in form and form["records_json"].value:
                registros_atuais = json.loads(form["records_json"].value)
                base_atual = dataframe_de_registros(registros_atuais)
                novos_dados = carregar_planilha_upload(form["base"], COLUNAS_OBRIGATORIAS_BASE)
                base, estatisticas = adicionar_apenas_telefones_novos(base_atual, novos_dados)
                mensagem = (
                    f"Importacao concluida. {estatisticas['adicionados']} registros adicionados, "
                    f"{estatisticas['ignorados_mesmo_nome']} iguais ignorados por terem o mesmo telefone e nome, "
                    f"e {estatisticas['identificados_duplicados']} duplicados identificados por telefone com nome diferente."
                )
                persistir_base(dataframe_para_registros(base))
            elif "base" in form:
                base = carregar_planilha_upload(form["base"], COLUNAS_OBRIGATORIAS_BASE)
                mensagem = "Planilha base carregada com sucesso."
                persistir_base(dataframe_para_registros(base))
            elif "records_json" in form and form["records_json"].value:
                registros = json.loads(form["records_json"].value)
                base = dataframe_de_registros(registros)
                mensagem = "Dados atuais recarregados com sucesso."
            else:
                registros, mensagem = carregar_registros_iniciais()
                self._send_json({"records": registros, "message": mensagem})
                return
            self._send_json({"records": dataframe_para_registros(base), "message": mensagem})
        except Exception as exc:
            self._send_text(str(exc), status=HTTPStatus.BAD_REQUEST)

    def _atualizar_tabela(self) -> None:
        try:
            form = self._ler_form()
            if "base" in form:
                base = carregar_planilha_upload(form["base"], COLUNAS_OBRIGATORIAS_BASE)
            elif "records_json" in form and form["records_json"].value:
                registros = json.loads(form["records_json"].value)
                base = dataframe_de_registros(registros)
            else:
                registros, _ = carregar_registros_iniciais()
                base = dataframe_de_registros(registros)
            atualizacao = carregar_planilha_upload(
                form["atualizacao"] if "atualizacao" in form else None,
                COLUNAS_OBRIGATORIAS_ATUALIZACAO,
            )
            resultado, total = aplicar_atualizacao(base, atualizacao)
            self._send_json(
                {
                    "records": dataframe_para_registros(resultado),
                    "message": f"Tabela atualizada com sucesso. {total} alteracoes aplicadas.",
                }
            )
        except Exception as exc:
            self._send_text(str(exc), status=HTTPStatus.BAD_REQUEST)

    def _exportar(self) -> None:
        try:
            tamanho = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(tamanho).decode("utf-8"))
            registros = payload.get("records", [])
            if not isinstance(registros, list):
                raise ValueError("Lista de registros invalida.")
            token = salvar_registros(registros)
            self._send_json({"download_url": f"/download/{token}"})
        except Exception as exc:
            self._send_text(str(exc), status=HTTPStatus.BAD_REQUEST)

    def _persistir(self) -> None:
        try:
            tamanho = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(tamanho).decode("utf-8"))
            registros = payload.get("records", [])
            if not isinstance(registros, list):
                raise ValueError("Lista de registros invalida.")
            persistir_base(registros)
            self._send_json({"ok": True})
        except Exception as exc:
            self._send_text(str(exc), status=HTTPStatus.BAD_REQUEST)

    def _send_download(self) -> None:
        token = self.path.removeprefix("/download/").strip("/")
        caminho = Path(DOWNLOADS.get(token, ""))
        if not caminho.exists():
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        conteudo = caminho.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Length", str(len(conteudo)))
        self.send_header("Content-Disposition", f'attachment; filename="{caminho.name}"')
        self.end_headers()
        self.wfile.write(conteudo)

    def _send_json(self, data: dict, status: HTTPStatus = HTTPStatus.OK) -> None:
        conteudo = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(conteudo)))
        self.end_headers()
        self.wfile.write(conteudo)

    def _send_text(self, text: str, status: HTTPStatus = HTTPStatus.OK) -> None:
        conteudo = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(conteudo)))
        self.end_headers()
        self.wfile.write(conteudo)

    def _send_html(self, content: str, status: HTTPStatus = HTTPStatus.OK) -> None:
        conteudo = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(conteudo)))
        self.end_headers()
        self.wfile.write(conteudo)

    def log_message(self, format: str, *args) -> None:
        return


def obter_porta_livre() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def obter_porta_servidor() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        try:
            sock.bind(("127.0.0.1", PORTA_PADRAO))
            return PORTA_PADRAO
        except OSError:
            return obter_porta_livre()


def abrir_navegador(url: str) -> None:
    timer = threading.Timer(1.0, lambda: webbrowser.open(url))
    timer.daemon = True
    timer.start()


def main() -> None:
    porta = obter_porta_servidor()
    servidor = ThreadingHTTPServer(("127.0.0.1", porta), AtualizadorHandler)
    url = f"http://127.0.0.1:{porta}"
    print(f"Aplicacao iniciada em {url}")
    print("Pressione Ctrl+C para encerrar.")
    abrir_navegador(url)
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        servidor.server_close()


if __name__ == "__main__":
    main()




