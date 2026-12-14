#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ANALISADOR GERAL DE DADOS com Google Gemini
===========================================

- Aceita arquivo(s) individuais OU pastas (busca recursiva).
- Planilhas (.xlsx .xlsm .xls .ods .csv .tsv): lidas direto, NADA é convertido.
- Outros formatos (.json .xml .html .parquet .pdf .docx .txt .log ...):
  convertidos para .xlsx (pasta 'convertidos') e analisados.
- Imagens e PDFs escaneados são enviados direto ao Gemini (multimodal).
- Estatísticas calculadas LOCALMENTE sobre 100% das linhas (pandas) +
  amostras representativas -> Gemini interpreta e gera o relatório.
- Gera, na pasta que você escolher: relatorio_AAAA-MM-DD_HHMM.pdf (abre sozinho ao terminar),
  perfil_dados_*.xlsx e convertidos/*.xlsx

Uso:
    export GEMINI_API_KEY="sua_chave"      # ou crie um arquivo .env (veja .env.example)
    python analisador_gemini.py                      # abre janela para escolher
    python analisador_gemini.py dados.xlsx
    python analisador_gemini.py ./minha_pasta -o relatorios   # sem -o, abre janela p/ escolher a pasta
    python analisador_gemini.py a.csv b.pdf pasta/ --modelo gemini-2.5-pro
"""
from __future__ import annotations

import argparse
import io
import json
import os
import html
import re
import subprocess
import sys
import textwrap
import time
import warnings
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

try:                                   # lê GEMINI_API_KEY de um arquivo .env, se existir
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

PASTA_PADRAO = Path(__file__).resolve().parent / "relatorios"
MODELO_PADRAO = os.getenv("GEMINI_MODEL", "gemini-3.8-flash")
# Se o modelo escolhido não existir (erro 404), o script tenta estes, em ordem:
MODELOS_ALTERNATIVOS = ["gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash",
                        "gemini-3.5-flash-lite"]
MAX_CHARS_TEXTO = 300_000      # acima disso o texto é dividido em partes
MAX_COLUNAS_PROMPT = 400       # limite de colunas detalhadas por tabela no prompt

EXT_EXCEL = {".xlsx", ".xlsm", ".xls", ".ods"}
EXT_CSV = {".csv", ".tsv"}
EXT_JSON = {".json", ".jsonl", ".ndjson"}
EXT_TEXTO = {".txt", ".log", ".md", ".ini", ".cfg", ".yaml", ".yml", ".sql", ".dat", ".tsv"}
EXT_MIDIA = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
             ".webp": "image/webp"}
ILEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

SISTEMA = (
    "Você é um analista de dados sênior. Responda SEMPRE em português do Brasil, "
    "em Markdown bem organizado. Baseie-se APENAS nos dados fornecidos: cite colunas, "
    "valores e números reais. Se algo for inferência ou hipótese, diga explicitamente. "
    "Nunca invente dados."
)


# --------------------------------------------------------------------------- #
# Modelo de dados
# --------------------------------------------------------------------------- #
@dataclass
class Arquivo:
    caminho: Path
    tipo: str                       # 'tabular' | 'texto' | 'midia'
    tabelas: dict = field(default_factory=dict)
    texto: str = ""
    mime: str = ""
    convertido: bool = False        # True = precisa gerar .xlsx
    avisos: list = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Leitura de arquivos
# --------------------------------------------------------------------------- #
def ler_texto(p: Path) -> str:
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return p.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return p.read_text(encoding="latin-1", errors="replace")


def ler_csv(p: Path) -> pd.DataFrame:
    ultimo = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(p, sep=None, engine="python", encoding=enc)
        except UnicodeDecodeError as e:
            ultimo = e
    raise ultimo


def ler_json(p: Path) -> pd.DataFrame:
    txt = ler_texto(p)
    if p.suffix.lower() in (".jsonl", ".ndjson"):
        return pd.read_json(io.StringIO(txt), lines=True)
    dados = json.loads(txt)
    if isinstance(dados, dict):
        listas = [k for k, v in dados.items()
                  if isinstance(v, list) and v and isinstance(v[0], dict)]
        return pd.json_normalize(dados[listas[0]] if listas else dados)
    if isinstance(dados, list) and dados and isinstance(dados[0], dict):
        return pd.json_normalize(dados)
    return pd.DataFrame({"valor": dados if isinstance(dados, list) else [dados]})


def tabela_de_texto(texto: str):
    """Tenta detectar texto delimitado (; \\t | ,) e devolve DataFrame."""
    linhas = [l for l in texto.splitlines() if l.strip()][:300]
    if len(linhas) < 3:
        return None
    for sep in (";", "\t", "|", ","):
        cont = [l.count(sep) for l in linhas]
        moda, freq = Counter(cont).most_common(1)[0]
        if moda >= 1 and freq / len(cont) >= 0.8:
            try:
                df = pd.read_csv(io.StringIO(texto), sep=sep, engine="python",
                                 on_bad_lines="skip")
                if df.shape[1] >= 2:
                    return df
            except Exception:
                pass
    return None


def limpar_df(df: pd.DataFrame) -> pd.DataFrame:
    """Nomes de coluna únicos/str e células list/dict viram texto JSON."""
    df = df.copy()
    vistos, novas = {}, []
    for i, c in enumerate(df.columns):
        c = str(c).strip() or f"coluna_{i + 1}"
        if c in vistos:
            vistos[c] += 1
            c = f"{c}_{vistos[c]}"
        else:
            vistos[c] = 0
        novas.append(c)
    df.columns = novas
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].apply(
                lambda v: json.dumps(v, ensure_ascii=False, default=str)
                if isinstance(v, (list, dict, set, tuple)) else v)
    return df


def carregar(p: Path) -> Arquivo:
    ext = p.suffix.lower()

    # ---- planilhas: lidas direto, sem conversão ----
    if ext in EXT_EXCEL:
        abas = pd.read_excel(p, sheet_name=None)
        return Arquivo(p, "tabular", {k: limpar_df(v) for k, v in abas.items()})
    if ext in EXT_CSV:
        return Arquivo(p, "tabular", {"dados": limpar_df(ler_csv(p))})

    # ---- formatos estruturados -> converter ----
    if ext in EXT_JSON:
        return Arquivo(p, "tabular", {"dados": limpar_df(ler_json(p))}, convertido=True)
    if ext == ".parquet":
        return Arquivo(p, "tabular", {"dados": limpar_df(pd.read_parquet(p))}, convertido=True)
    if ext == ".xml":
        return Arquivo(p, "tabular", {"dados": limpar_df(pd.read_xml(p))}, convertido=True)
    if ext in (".html", ".htm"):
        tabs = pd.read_html(io.StringIO(ler_texto(p)))
        arq = Arquivo(p, "tabular", {f"tabela_{i + 1}": limpar_df(t) for i, t in enumerate(tabs)},
                      convertido=True)
        return arq

    # ---- PDF ----
    if ext == ".pdf":
        import pdfplumber
        textos, tabelas = [], {}
        with pdfplumber.open(p) as pdf:
            for i, pg in enumerate(pdf.pages, 1):
                textos.append(pg.extract_text() or "")
                for j, t in enumerate(pg.extract_tables(), 1):
                    if t and len(t) > 1:
                        cab = [str(c) if c else f"col_{k}" for k, c in enumerate(t[0])]
                        tabelas[f"p{i}_t{j}"] = limpar_df(pd.DataFrame(t[1:], columns=cab))
        texto = "\n".join(textos).strip()
        if len(texto) < 50 and not tabelas:       # PDF escaneado -> Gemini lê direto
            return Arquivo(p, "midia", mime="application/pdf",
                           avisos=["PDF sem texto extraível; enviado direto ao Gemini."])
        return Arquivo(p, "texto", tabelas, texto, convertido=True)

    # ---- DOCX ----
    if ext == ".docx":
        import docx
        d = docx.Document(str(p))
        texto = "\n".join(par.text for par in d.paragraphs)
        tabelas = {}
        for i, t in enumerate(d.tables, 1):
            linhas = [[c.text.strip() for c in r.cells] for r in t.rows]
            if len(linhas) > 1:
                tabelas[f"tabela_{i}"] = limpar_df(pd.DataFrame(linhas[1:], columns=linhas[0]))
        return Arquivo(p, "texto", tabelas, texto, convertido=True)

    # ---- imagens ----
    if ext in EXT_MIDIA:
        return Arquivo(p, "midia", mime=EXT_MIDIA[ext])

    # ---- texto genérico (ou desconhecido, se não for binário) ----
    with open(p, "rb") as f:
        if b"\x00" in f.read(4096):
            raise ValueError("formato binário não suportado")
    texto = ler_texto(p)
    df = tabela_de_texto(texto)
    if df is not None:
        return Arquivo(p, "tabular", {"dados": limpar_df(df)}, convertido=True)
    return Arquivo(p, "texto", {}, texto, convertido=True)


# --------------------------------------------------------------------------- #
# Conversão para planilha
# --------------------------------------------------------------------------- #
def nome_aba(nome: str, usados: set) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "_", str(nome))[:31] or "aba"
    n, i = base, 1
    while n.lower() in usados:
        sufixo = f"_{i}"
        n = base[:31 - len(sufixo)] + sufixo
        i += 1
    usados.add(n.lower())
    return n


def exportar_xlsx(arq: Arquivo, destino: Path):
    destino.parent.mkdir(parents=True, exist_ok=True)
    usados: set = set()
    with pd.ExcelWriter(destino, engine="openpyxl") as w:
        for nome, df in arq.tabelas.items():
            df = df.map(lambda v: ILEGAL.sub("", v) if isinstance(v, str) else v)
            df.to_excel(w, sheet_name=nome_aba(nome, usados), index=False)
        if arq.texto:
            linhas = arq.texto.splitlines()
            pd.DataFrame({"linha": range(1, len(linhas) + 1),
                          "texto": [ILEGAL.sub("", l)[:32000] for l in linhas]}
                         ).to_excel(w, sheet_name=nome_aba("texto", usados), index=False)


# --------------------------------------------------------------------------- #
# Perfil estatístico local (100% das linhas)
# --------------------------------------------------------------------------- #
def _num(x):
    return None if pd.isna(x) else round(float(x), 6)


def perfil_df(df: pd.DataFrame) -> dict:
    n = len(df)
    perfil = {
        "linhas": n,
        "colunas": int(df.shape[1]),
        "linhas_duplicadas": int(df.duplicated().sum()) if n else 0,
        "celulas_vazias_total": int(df.isna().sum().sum()),
        "colunas_detalhe": {},
    }
    num_cols = []
    for c in df.columns:
        s = df[c]
        d = {"tipo": str(s.dtype), "nulos": int(s.isna().sum()),
             "pct_nulos": round(float(s.isna().mean() * 100), 2) if n else 0,
             "unicos": int(s.nunique(dropna=True))}
        try:
            if pd.api.types.is_bool_dtype(s):
                d["contagem"] = {str(k): int(v) for k, v in s.value_counts().items()}
            elif pd.api.types.is_numeric_dtype(s):
                x = s.dropna().astype(float)
                if len(x):
                    q1, q3 = x.quantile([.25, .75])
                    iqr = q3 - q1
                    d.update(min=_num(x.min()), max=_num(x.max()), media=_num(x.mean()),
                             mediana=_num(x.median()), desvio=_num(x.std()),
                             q1=_num(q1), q3=_num(q3),
                             zeros=int((x == 0).sum()), negativos=int((x < 0).sum()),
                             outliers_iqr=int(((x < q1 - 1.5 * iqr) | (x > q3 + 1.5 * iqr)).sum()))
                    num_cols.append(c)
            elif pd.api.types.is_datetime64_any_dtype(s):
                x = s.dropna()
                if len(x):
                    d.update(data_min=str(x.min()), data_max=str(x.max()))
            else:
                sn = s.dropna().astype(str)
                if len(sn):
                    amostra = sn.head(500)
                    if pd.to_numeric(amostra.str.replace(",", ".", regex=False),
                                     errors="coerce").notna().mean() > 0.95:
                        d["obs"] = "parece numérico armazenado como texto"
                    elif amostra.str.contains(r"[-/:]").mean() > 0.9:
                        dt = pd.to_datetime(sn, errors="coerce", dayfirst=True)
                        if dt.notna().mean() > 0.9:
                            d.update(obs="parece data armazenada como texto",
                                     data_min=str(dt.min()), data_max=str(dt.max()))
                    d["top_valores"] = {str(k)[:60]: int(v)
                                        for k, v in sn.value_counts().head(8).items()}
                    d["comprimento_medio"] = round(float(sn.str.len().mean()), 1)
                    d["comprimento_max"] = int(sn.str.len().max())
                    esp = int((sn != sn.str.strip()).sum())
                    if esp:
                        d["valores_com_espacos_extras"] = esp
                    if sn.str.lower().str.strip().nunique() < sn.nunique():
                        d["obs_variacoes"] = "mesmos valores com maiúsculas/espaços diferentes"
        except Exception as e:
            d["erro_perfil"] = str(e)[:100]
        perfil["colunas_detalhe"][c] = d

    if len(num_cols) >= 2:
        corr = df[num_cols].corr().abs()
        pares = []
        for i, a in enumerate(num_cols):
            for b in num_cols[i + 1:]:
                v = corr.loc[a, b]
                if pd.notna(v) and v >= 0.7:
                    pares.append((a, b, round(float(df[a].corr(df[b])), 3)))
        perfil["correlacoes_fortes"] = sorted(pares, key=lambda t: -abs(t[2]))[:20]
    return perfil


def amostra_csv(df: pd.DataFrame, n: int = 15) -> str:
    partes = [df.head(n), df.tail(5)]
    if len(df) > 40:
        partes.append(df.sample(n, random_state=42))
    a = pd.concat(partes)
    a = a[~a.index.duplicated()]
    a = a.map(lambda v: v[:200] + "…" if isinstance(v, str) and len(v) > 200 else v)
    return a.to_csv()


def _json(o) -> str:
    return json.dumps(o, ensure_ascii=False, indent=1,
                      default=lambda x: x.item() if hasattr(x, "item") else str(x))


def estatisticas_texto(t: str) -> dict:
    palavras = [w for w in re.findall(r"\w+", t.lower()) if len(w) >= 4]
    return {
        "caracteres": len(t), "palavras": len(re.findall(r"\w+", t)),
        "linhas": t.count("\n") + 1,
        "top_palavras": Counter(palavras).most_common(25),
        "emails": len(re.findall(r"[\w.+-]+@[\w-]+\.[\w.]+", t)),
        "urls": len(re.findall(r"https?://\S+", t)),
        "numeros": len(re.findall(r"\b\d+(?:[.,]\d+)?\b", t)),
        "datas": len(re.findall(r"\b\d{1,4}[-/]\d{1,2}[-/]\d{1,4}\b", t)),
    }


# --------------------------------------------------------------------------- #
# Gemini
# --------------------------------------------------------------------------- #
class Gemini:
    def __init__(self, api_key: str, modelo: str):
        from google import genai
        from google.genai import types
        self.types = types
        self.client = genai.Client(api_key=api_key)
        self.modelo = modelo
        self.falhos: set = set()

    def perguntar(self, prompt: str, anexos: list | None = None) -> str:
        conteudo = [prompt] + (anexos or [])
        for t in range(6):
            try:
                r = self.client.models.generate_content(
                    model=self.modelo, contents=conteudo,
                    config=self.types.GenerateContentConfig(
                        system_instruction=SISTEMA, temperature=0.2))
                return r.text or "(resposta vazia)"
            except Exception as e:
                msg = str(e)
                if "404" in msg or "NOT_FOUND" in msg:
                    self.falhos.add(self.modelo)
                    outros = [m for m in MODELOS_ALTERNATIVOS if m not in self.falhos]
                    if outros:
                        print(f"   ⚠ modelo '{self.modelo}' indisponível; usando '{outros[0]}'")
                        self.modelo = outros[0]
                        continue
                    return "_(nenhum modelo disponível; use --modelo com um nome válido)_"
                espera = min(60, 2 ** (t + 1))
                print(f"   ⚠ erro na API ({str(e)[:140]}). Nova tentativa em {espera}s...")
                time.sleep(espera)
        return "_(falha ao obter análise da API após várias tentativas)_"

    def anexo(self, caminho: Path, mime: str):
        return self.types.Part.from_bytes(data=caminho.read_bytes(), mime_type=mime)


ROTEIRO_TABELA = """Faça uma análise COMPLETA e profunda desta tabela, com as seções:
1. **Visão geral** – o que os dados parecem representar e sua provável finalidade
2. **Qualidade dos dados** – nulos, duplicatas, tipos errados, inconsistências, formatos misturados
3. **Análise por coluna** – distribuições, valores dominantes, faixas, particularidades
4. **Outliers e anomalias** – o que foge do padrão e possíveis causas
5. **Relações, correlações e padrões** – entre colunas, tendências temporais, agrupamentos
6. **Insights e conclusões** – o que os dados dizem de mais relevante
7. **Problemas e recomendações** – limpeza, tratamento, melhorias de coleta
8. **Próximas análises sugeridas** – perguntas que valeria investigar"""


def analisar_tabela(g: Gemini, arquivo: str, nome: str, df: pd.DataFrame, perfil: dict) -> str:
    p = dict(perfil)
    det = p["colunas_detalhe"]
    if len(det) > MAX_COLUNAS_PROMPT:
        p["colunas_detalhe"] = dict(list(det.items())[:MAX_COLUNAS_PROMPT])
        p["aviso"] = f"mostrando só as {MAX_COLUNAS_PROMPT} primeiras de {len(det)} colunas"
    prompt = (f"Arquivo: {arquivo} | Tabela/aba: {nome}\n\n"
              f"PERFIL ESTATÍSTICO (calculado sobre TODAS as {perfil['linhas']} linhas):\n{_json(p)}\n\n"
              f"AMOSTRA DE LINHAS (início, fim e aleatórias; CSV):\n{amostra_csv(df)}\n\n"
              f"{ROTEIRO_TABELA}")
    return g.perguntar(prompt)


def analisar_texto(g: Gemini, arquivo: str, texto: str) -> str:
    est = estatisticas_texto(texto)
    roteiro = ("Analise o texto: tema e propósito, estrutura, pontos principais, entidades "
               "(pessoas, empresas, locais, datas, valores), números e métricas citados, "
               "tom/sentimento, inconsistências, informações sensíveis, e conclusões úteis.")
    if len(texto) <= MAX_CHARS_TEXTO:
        return g.perguntar(f"Arquivo: {arquivo}\nESTATÍSTICAS:\n{_json(est)}\n\n"
                           f"CONTEÚDO COMPLETO:\n{texto}\n\n{roteiro}")
    partes = [texto[i:i + MAX_CHARS_TEXTO] for i in range(0, len(texto), MAX_CHARS_TEXTO)]
    resumos = []
    for i, parte in enumerate(partes, 1):
        print(f"      parte {i}/{len(partes)}")
        resumos.append(g.perguntar(
            f"Arquivo: {arquivo} — PARTE {i}/{len(partes)}.\n{roteiro}\n"
            f"Seja detalhado e preserve números, nomes e datas.\n\n{parte}"))
    return g.perguntar(f"Arquivo: {arquivo}\nESTATÍSTICAS GLOBAIS:\n{_json(est)}\n\n"
                       "Abaixo, análises de cada parte. Una tudo em UMA análise final coesa:\n\n"
                       + "\n\n---\n\n".join(resumos))


def analisar_midia(g: Gemini, arq: Arquivo) -> str:
    return g.perguntar(
        f"Arquivo: {arq.caminho.name}. Analise este arquivo por completo: descreva o conteúdo, "
        "extraia TODO texto, números, tabelas e dados visíveis (em Markdown), identifique "
        "padrões, problemas e conclusões relevantes.",
        [g.anexo(arq.caminho, arq.mime)])


# --------------------------------------------------------------------------- #
# Pipeline
# --------------------------------------------------------------------------- #
def coletar(entradas: list[Path], saida: Path) -> list[Path]:
    achados = []
    for e in entradas:
        if e.is_file():
            achados.append(e)
        elif e.is_dir():
            for p in sorted(e.rglob("*")):
                if (p.is_file() and not p.name.startswith((".", "~$"))
                        and saida.resolve() not in p.resolve().parents):
                    achados.append(p)
        else:
            print(f"⚠ não encontrado: {e}")
    return achados


def escolher_gui() -> list[str]:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        r = messagebox.askyesnocancel(
            "Analisador de Dados",
            "SIM = escolher ARQUIVO(S)\nNÃO = escolher uma PASTA\nCANCELAR = sair")
        if r is None:
            return []
        if r:
            return list(filedialog.askopenfilenames(title="Selecione o(s) arquivo(s)"))
        d = filedialog.askdirectory(title="Selecione a pasta com os arquivos")
        return [d] if d else []
    finally:
        root.destroy()


def escolher_pasta_saida() -> str:
    """Abre uma janela para você escolher onde salvar os resultados."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        d = filedialog.askdirectory(title="Escolha a pasta onde salvar os resultados (ex.: relatorios)")
        root.destroy()
        return d or ""
    except Exception:
        return ""


def abrir_arquivo(caminho: Path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(caminho))
        elif sys.platform == "darwin":
            subprocess.run(["open", str(caminho)])
        else:
            subprocess.run(["xdg-open", str(caminho)])
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Relatório em PDF (Markdown -> PDF, usando reportlab)
# --------------------------------------------------------------------------- #
def _limpar_pdf(t: str) -> str:
    for a, b in {"→": "->", "←": "<-", "≥": ">=", "≤": "<=", "≈": "~", "✓": "", "✔": ""}.items():
        t = t.replace(a, b)
    # remove emojis e símbolos que a fonte padrão do PDF não suporta
    return t.encode("cp1252", "ignore").decode("cp1252")


def _inline(s: str) -> str:
    s = html.escape(s, quote=False)
    s = re.sub(r"`([^`]+)`", r'<font face="Courier" color="#8B0000">\1</font>', s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    s = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r"<i>\1</i>", s)
    s = re.sub(r"(?<!\w)_(?!\s)(.+?)(?<!\s)_(?!\w)", r"<i>\1</i>", s)
    return s


def gerar_pdf(markdown: str, destino: Path):
    try:
        from reportlab.lib import colors  # type: ignore[import-not-found]
        from reportlab.lib.pagesizes import A4  # type: ignore[import-not-found]
        from reportlab.lib.styles import ParagraphStyle  # type: ignore[import-not-found]
        from reportlab.lib.units import cm  # type: ignore[import-not-found]
        from reportlab.platypus import (  # type: ignore[import-not-found]
            HRFlowable,
            Paragraph,
            Preformatted,
            SimpleDocTemplate,
            Spacer,
            Table,
            TableStyle,
        )
    except ImportError as e:
        raise RuntimeError(
            "Dependência 'reportlab' não instalada. Instale-a com: pip install reportlab"
        ) from e

    azul = colors.HexColor("#1F3A5F")
    base = ParagraphStyle("base", fontName="Helvetica", fontSize=10, leading=14, spaceAfter=4)
    est = {
        1: ParagraphStyle("h1", parent=base, fontName="Helvetica-Bold", fontSize=20, leading=24,
                          textColor=azul, spaceBefore=6, spaceAfter=10, keepWithNext=1),
        2: ParagraphStyle("h2", parent=base, fontName="Helvetica-Bold", fontSize=15, leading=19,
                          textColor=azul, spaceBefore=14, spaceAfter=6, keepWithNext=1),
        3: ParagraphStyle("h3", parent=base, fontName="Helvetica-Bold", fontSize=12, leading=16,
                          textColor=colors.HexColor("#2E5C8A"), spaceBefore=10, spaceAfter=4, keepWithNext=1),
        4: ParagraphStyle("h4", parent=base, fontName="Helvetica-Bold", fontSize=10.5, spaceBefore=6,
                          keepWithNext=1),
    }
    cit = ParagraphStyle("cit", parent=base, leftIndent=10, textColor=colors.HexColor("#555555"),
                         backColor=colors.HexColor("#F3F5F8"), borderPadding=4, spaceBefore=4, spaceAfter=8)
    cod = ParagraphStyle("cod", parent=base, fontName="Courier", fontSize=8, leading=10,
                         backColor=colors.HexColor("#F3F3F3"), borderPadding=4, spaceAfter=8)
    cel = ParagraphStyle("cel", parent=base, fontSize=8, leading=10, spaceAfter=0)
    celh = ParagraphStyle("celh", parent=cel, fontName="Helvetica-Bold")

    def par(texto, estilo, **kw):
        try:
            return Paragraph(_inline(texto), estilo, **kw)
        except Exception:
            plano = html.escape(re.sub(r"[*`]", "", texto), quote=False)
            return Paragraph(plano, estilo, **kw)

    doc = SimpleDocTemplate(str(destino), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm, title="Relatório de Análise de Dados")
    largura = A4[0] - 4 * cm
    fluxo, linhas = [], _limpar_pdf(markdown).splitlines()
    i = 0
    while i < len(linhas):
        l = linhas[i].rstrip()
        if not l.strip():
            i += 1
            continue
        # bloco de código
        if l.strip().startswith("```"):
            i += 1
            bloco = []
            while i < len(linhas) and not linhas[i].strip().startswith("```"):
                bloco += textwrap.wrap(linhas[i], 100, replace_whitespace=False,
                                       drop_whitespace=False) or [""]
                i += 1
            i += 1
            fluxo.append(Preformatted("\n".join(bloco), cod))
            continue
        # tabela
        if l.lstrip().startswith("|"):
            linhas_tab = []
            while i < len(linhas) and linhas[i].lstrip().startswith("|"):
                cels = [c.strip() for c in linhas[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c) for c in cels if c):
                    linhas_tab.append(cels)
                i += 1
            if linhas_tab:
                n = max(len(r) for r in linhas_tab)
                linhas_tab = [r + [""] * (n - len(r)) for r in linhas_tab]
                pesos = [min(40, max(6, max(len(r[c]) for r in linhas_tab))) for c in range(n)]
                larguras = [largura * p / sum(pesos) for p in pesos]
                dados = [[par(c, celh if k == 0 else cel) for c in r] for k, r in enumerate(linhas_tab)]
                t = Table(dados, colWidths=larguras, repeatRows=1)
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCE6F2")),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B0B7C3")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ]))
                fluxo += [t, Spacer(1, 8)]
            continue
        # título
        m = re.match(r"^(#{1,6})\s+(.*)", l)
        if m:
            fluxo.append(par(m.group(2), est[min(len(m.group(1)), 4)]))
            i += 1
            continue
        # linha horizontal
        if re.fullmatch(r"\s*([-*_])\1{2,}\s*", l):
            fluxo.append(HRFlowable(width="100%", thickness=0.6, color=colors.HexColor("#C5CCD6"),
                                    spaceBefore=6, spaceAfter=6))
            i += 1
            continue
        # citação
        if l.lstrip().startswith(">"):
            fluxo.append(par(l.lstrip()[1:].strip(), cit))
            i += 1
            continue
        # listas
        m = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)", l)
        if m:
            nivel = len(m.group(1).replace("\t", "    ")) // 2
            marc = "•" if m.group(2) in "-*+" else m.group(2)
            ind = 14 + nivel * 12
            fluxo.append(par(m.group(3), ParagraphStyle("li", parent=base, leftIndent=ind,
                                                       bulletIndent=ind - 12, spaceAfter=2),
                             bulletText=marc))
            i += 1
            continue
        # parágrafo (junta linhas seguidas)
        texto = l.strip()
        i += 1
        while (i < len(linhas) and linhas[i].strip()
               and not re.match(r"^(\s*([-*+]|\d+[.)])\s|#{1,6}\s|>|\||```|\s*([-*_])\3{2,}\s*$)", linhas[i])):
            texto += " " + linhas[i].strip()
            i += 1
        fluxo.append(par(texto, base))

    def rodape(c, d):
        c.saveState()
        c.setFont("Helvetica", 8)
        c.setFillColor(colors.HexColor("#777777"))
        c.drawRightString(A4[0] - 2 * cm, 1.1 * cm, f"Página {d.page}")
        c.drawString(2 * cm, 1.1 * cm, "Analisador de Dados com Gemini")
        c.restoreState()

    doc.build(fluxo, onFirstPage=rodape, onLaterPages=rodape)


def main():
    ap = argparse.ArgumentParser(description="Analisador geral de dados com Gemini")
    ap.add_argument("caminhos", nargs="*", help="arquivo(s) e/ou pasta(s)")
    ap.add_argument("-o", "--saida", default=None,
                    help="pasta onde salvar os resultados (se omitido, abre uma janela para escolher)")
    ap.add_argument("--modelo", default=MODELO_PADRAO)
    ap.add_argument("--api-key", default=os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY"))
    a = ap.parse_args()

    if not a.api_key:
        sys.exit("Chave da API não encontrada. Defina GEMINI_API_KEY (variável de ambiente ou arquivo .env) ou use --api-key.")
    saida_arg = Path(a.saida).resolve() if a.saida else None
    caminhos = [str(Path(c).resolve()) for c in a.caminhos] or escolher_gui()
    if not caminhos:
        sys.exit("Nada selecionado.")

    if saida_arg:
        saida = saida_arg
    else:
        escolhida = escolher_pasta_saida()
        saida = Path(escolhida).resolve() if escolhida else PASTA_PADRAO
    carimbo = datetime.now().strftime("%Y-%m-%d_%H%M")
    (saida / "convertidos").mkdir(parents=True, exist_ok=True)
    print(f"Salvando resultados em: {saida}")
    arquivos = coletar([Path(c) for c in caminhos], saida)
    if not arquivos:
        sys.exit("Nenhum arquivo encontrado.")

    g = Gemini(a.api_key, a.modelo)
    print(f"▶ {len(arquivos)} arquivo(s) | modelo: {a.modelo}\n")

    relatorio = [f"# Relatório de Análise de Dados\n\n_Gerado em {datetime.now():%d/%m/%Y %H:%M} "
                 f"— modelo {a.modelo}_\n"]
    linhas_perfil, resumos, colunas_por_tabela = [], [], {}
    relatorio_path = saida / f"relatorio_{carimbo}.md"
    pdf_path = saida / f"relatorio_{carimbo}.pdf"
    def salvar():
        saida.mkdir(parents=True, exist_ok=True)
        relatorio_path.write_text("\n".join(relatorio), encoding="utf-8")

    for idx, caminho in enumerate(arquivos, 1):
        print(f"[{idx}/{len(arquivos)}] {caminho.name}")
        relatorio.append(f"\n\n---\n\n## 📄 {caminho.name}\n`{caminho}`\n")
        try:
            arq = carregar(caminho)
            for av in arq.avisos:
                relatorio.append(f"> ⚠ {av}\n")

            if arq.convertido and (arq.tabelas or arq.texto):
                destino = saida / "convertidos" / f"{caminho.stem}.xlsx"
                exportar_xlsx(arq, destino)
                relatorio.append(f"> 🔄 Convertido para planilha: `{destino}`\n")
                print(f"   convertido -> {destino.name}")
            elif arq.tipo == "tabular":
                relatorio.append("> ✅ Já é planilha — analisado sem conversão.\n")

            for nome, df in arq.tabelas.items():
                print(f"   analisando tabela '{nome}' ({len(df)} linhas x {df.shape[1]} colunas)")
                if df.empty:
                    relatorio.append(f"\n### Tabela `{nome}`\n_Vazia._\n")
                    continue
                perfil = perfil_df(df)
                for col, d in perfil["colunas_detalhe"].items():
                    linhas_perfil.append({"arquivo": caminho.name, "tabela": nome, "coluna": col,
                                          **{k: (json.dumps(v, ensure_ascii=False)
                                                 if isinstance(v, (dict, list)) else v)
                                             for k, v in d.items()}})
                colunas_por_tabela[f"{caminho.name}::{nome}"] = list(df.columns)
                texto = analisar_tabela(g, caminho.name, nome, df, perfil)
                relatorio.append(f"\n### 📊 Tabela `{nome}` — {len(df)} linhas × {df.shape[1]} colunas\n\n{texto}\n")
                resumos.append(f"## {caminho.name} / {nome} ({len(df)}x{df.shape[1]})\n{texto[:6000]}")

            if arq.texto.strip():
                print("   analisando texto")
                texto = analisar_texto(g, caminho.name, arq.texto)
                relatorio.append(f"\n### 📝 Conteúdo textual\n\n{texto}\n")
                resumos.append(f"## {caminho.name} (texto)\n{texto[:6000]}")

            if arq.tipo == "midia":
                print("   enviando ao Gemini (multimodal)")
                texto = analisar_midia(g, arq)
                relatorio.append(f"\n### 🖼 Análise\n\n{texto}\n")
                resumos.append(f"## {caminho.name} (mídia)\n{texto[:6000]}")
        except Exception as e:
            print(f"   ✖ erro: {e}")
            relatorio.append(f"\n> ✖ Não foi possível processar: {e}\n")
        salvar()   # salva a cada arquivo, para não perder progresso

    # ---- análise cruzada ----
    if len(resumos) >= 2:
        print("\nGerando análise consolidada...")
        comuns = {}
        for t, cols in colunas_por_tabela.items():
            for c in cols:
                comuns.setdefault(c.lower().strip(), []).append(t)
        comuns = {c: ts for c, ts in comuns.items() if len(ts) >= 2}
        final = g.perguntar(
            "Abaixo estão as análises individuais de vários arquivos/tabelas. Produza uma ANÁLISE "
            "CONSOLIDADA: panorama geral, relações possíveis entre os arquivos (chaves em comum, "
            "complementaridade, duplicidade, contradições), qualidade geral, principais insights "
            "cruzados, riscos e um plano de ação priorizado.\n\n"
            f"COLUNAS PRESENTES EM MAIS DE UMA TABELA:\n{_json(comuns)}\n\n"
            + "\n\n".join(resumos))
        relatorio.insert(1, f"\n## 🧭 Análise consolidada\n\n{final}\n")
        salvar()

    if linhas_perfil:
        perfil_path = saida / f"perfil_dados_{carimbo}.xlsx"
        saida.mkdir(parents=True, exist_ok=True)
        pd.DataFrame(linhas_perfil).to_excel(perfil_path, index=False)

    salvar()
    print("\nGerando PDF...")
    pdf_ok = False
    try:
        gerar_pdf(relatorio_path.read_text(encoding="utf-8"), pdf_path)
        relatorio_path.unlink()          # o PDF substitui o .md
        pdf_ok = True
    except Exception as e:
        print(f"⚠ Não consegui gerar o PDF ({e}). O relatório ficou em: {relatorio_path.name}")

    print(f"\n✔ Concluído! Resultados em: {saida.resolve()}")
    print(f"  - {pdf_path.name if pdf_ok else relatorio_path.name}  (relatório completo)")
    if linhas_perfil:
        print(f"  - {perfil_path.name}  (estatísticas por coluna)")
    print("  - convertidos/  (arquivos convertidos para .xlsx)")
    if pdf_ok:
        abrir_arquivo(pdf_path)


if __name__ == "__main__":
    main()
