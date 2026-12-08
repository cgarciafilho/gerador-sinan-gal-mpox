"""leitura.py — reading and normalisation helpers of the generator: tolerant reading of .csv and .xlsx exports in blocks
(encoding, separator, repeated column names), normalisation of CPF, CNS, names, codes, sex and dates, and the closed
lists of accepted labels."""
from __future__ import annotations

import codecs
import csv
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterator
import numpy as np
import pandas as pd


FORMATOS_SUPORTADOS = {".csv": "csv", ".txt": "csv", ".dbf": "dbf", ".xlsx": "xlsx", ".xlsm": "xlsx"}

PARTICULAS = {"DE", "DA", "DO", "DOS", "DAS", "E"}

@dataclass
class Contexto:
    etapa: str = "inicio"
    coluna: str | None = None


CTX = Contexto()

def etapa(nome: str, coluna: str | None = None) -> None:
    CTX.etapa, CTX.coluna = nome, coluna


def sem_acento(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")


def chave_coluna(nome: str) -> str:
    """Key used to match column names: no accents, upper case, only letters and digits.
    'DT_\\nNOTIFIC', 'dt_notific' and 'DT NOTIFIC' all become 'DTNOTIFIC'; 'dataNotificação' -> 'DATANOTIFICACAO'."""
    return re.sub(r"[^A-Z0-9]", "", sem_acento(str(nome)).upper())


def nome_exibicao(nome: str) -> str:
    """Column name as shown to people: whitespace (including line breaks inside a header) collapsed."""
    return " ".join(str(nome).split())


def normaliza_nome(s: pd.Series) -> pd.Series:
    """Person name for linkage: upper case, no accents, no punctuation, single spaces, without DE/DA/DO/DOS/DAS/E."""
    def f(v):
        t = re.sub(r"[^A-Z ]+", " ", sem_acento(str(v)).upper())
        toks = [x for x in t.split() if x not in PARTICULAS]
        return " ".join(toks) if toks else pd.NA
    return s.map(f, na_action="ignore").astype("object")


def _so_digitos(s: pd.Series) -> pd.Series:
    t = s.astype(str).str.strip()
    t = t.str.replace(r"^(\d+)\.0+$", r"\1", regex=True)      # '898001234567890.0' (number exported as float)
    return t.str.replace(r"\D", "", regex=True)


def cpf_valido(d: str) -> bool:
    if len(d) != 11 or d == d[0] * 11:
        return False
    for n in (9, 10):
        soma = sum(int(d[i]) * (n + 1 - i) for i in range(n))
        dv = (soma * 10) % 11 % 10
        if dv != int(d[n]):
            return False
    return True


def normaliza_cpf(s: pd.Series) -> tuple[pd.Series, int, int]:
    """Valid CPF as 11 digits, else missing. A 9-10 digit value is left-padded (spreadsheet dropped the zeros).
    Returns (series, n_filled, n_invalid)."""
    m = s.notna()
    d = _so_digitos(s[m])
    d = d.where(~d.str.len().between(9, 10), d.str.zfill(11))
    ok = d.map(cpf_valido)
    out = pd.Series(pd.NA, index=s.index, dtype="object")
    out[d[ok].index] = d[ok]
    return out, int(m.sum()), int((~ok).sum())


def cns_valido(d: str, checar_digito: bool = True) -> bool:
    """15 digits starting with 1, 2, 7, 8 or 9; weighted sum (weights 15..1) divisible by 11.
    The weighted-sum rule is 'de memoria, nao conferido' (see relatorio); the spec can switch it off."""
    if len(d) != 15 or d[0] not in "12789":
        return False
    if not checar_digito:
        return True
    return sum(int(c) * (15 - i) for i, c in enumerate(d)) % 11 == 0


def normaliza_cns(s: pd.Series, checar_digito: bool = True) -> tuple[pd.Series, int, int]:
    m = s.notna()
    d = _so_digitos(s[m])
    ok = d.map(lambda x: cns_valido(x, checar_digito))
    out = pd.Series(pd.NA, index=s.index, dtype="object")
    out[d[ok].index] = d[ok]
    return out, int(m.sum()), int((~ok).sum())


def normaliza_codigo(s: pd.Series) -> pd.Series:
    """Record numbers (DO, GAL requisition): upper case letters and digits only; all-digit codes lose leading zeros."""
    def f(v):
        t = sem_acento(str(v)).upper().strip()
        t = re.sub(r"^(\d+)\.0+$", r"\1", t)        # "5000000.0" (number read as float) -> "5000000"; before stripping
        t = re.sub(r"[^A-Z0-9]", "", t)             # the dot (2026-11-02, E11: the old order made this rule dead code)
        if t.isdigit():
            t = t.lstrip("0")
        return t or pd.NA
    return s.map(f, na_action="ignore").astype("object")


def normaliza_sexo(s: pd.Series, mapa: dict[str, list[str]]) -> pd.Series:
    inv = {sem_acento(str(v)).upper().strip(): k for k, vs in mapa.items() for v in vs}
    return s.map(lambda v: inv.get(sem_acento(str(v)).upper().strip(), pd.NA), na_action="ignore").astype("object")


_RE_DATA_HORA = re.compile(r"^(\d{4}-\d{2}-\d{2}|\d{2}/\d{2}/\d{4})[ T].*$")

_RE_SERIAL = r"\d{1,5}(\.\d+)?"   # "excel_serial" in formatos_data: 1 to 73050 = 1900-01-01 to 2099-12-31

def parse_datas(s: pd.Series, formatos: list[str], estrito: bool = False) -> tuple[pd.Series, int]:
    """Parse a text column with the spec formats, in order; year outside 1880-2100 is treated as invalid.
    The format "excel_serial" reads a plain number as an Excel date serial (the fraction, a time, is dropped).
    Returns (datetime series, n_invalid). With estrito=True an invalid value raises (the safe runner hides it)."""
    t = s.astype("object").where(s.notna(), None)
    t = pd.Series([_RE_DATA_HORA.sub(r"\1", v) if isinstance(v, str) else v for v in t], index=s.index, dtype="object")
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    falta = t.notna()
    for fmt in formatos:
        if not falta.any():
            break
        if fmt == "excel_serial":   # XLSX cell stored as a plain number: days since 1899-12-30 (2026-10-06, GAL)
            num = pd.to_numeric(t[falta].where(t[falta].astype(str).str.fullmatch(_RE_SERIAL)), errors="coerce")
            p = pd.to_datetime("1899-12-30") + pd.to_timedelta(num.where(num.between(1, 73050)).apply(np.floor), unit="D")
        else:
            p = pd.to_datetime(t[falta], format=fmt, errors="coerce")
        p = p.where((p.dt.year >= 1880) & (p.dt.year <= 2100))
        ok = p.notna()
        out[p[ok].index] = p[ok]
        falta = falta & out.isna()
    n_inv = int(falta.sum())
    if estrito and n_inv:
        pd.to_datetime(t[falta], format=formatos[0], errors="raise")   # raises with pandas' own message
    return out, n_inv


@dataclass
class InfoLeitura:
    arquivo: str
    formato: str
    codificacao: str | None = None
    separador: str | None = None
    aba: str | None = None
    nul_removidos: int = 0
    colunas: list[str] = field(default_factory=list)      # display names, in file order
    linhas: int = 0


class _FiltroNul:
    """Text stream that drops NUL characters (a NUL byte inside a CSV line breaks the pandas parser)."""
    def __init__(self, fh, info: InfoLeitura):
        self.fh, self.info = fh, info

    def read(self, n=-1):
        s = self.fh.read(n)
        c = s.count("\x00")
        if c:
            self.info.nul_removidos += c
            s = s.replace("\x00", "")
        return s

    def __iter__(self):
        return self

    def __next__(self):
        line = self.fh.readline()
        if not line:
            raise StopIteration
        return line.replace("\x00", "")


def detectar_codificacao(path: Path) -> str:
    """utf-8 (or utf-8-sig) if the WHOLE file decodes as utf-8, else latin-1. Reads the file once, in blocks."""
    with open(path, "rb") as fh:
        inicio = fh.read(3)
        bom = inicio == codecs.BOM_UTF8
        fh.seek(0)
        dec = codecs.getincrementaldecoder("utf-8")()
        try:
            while True:
                b = fh.read(1 << 20)
                if not b:
                    dec.decode(b"", final=True)
                    break
                dec.decode(b)
        except UnicodeDecodeError:
            return "latin-1"
    return "utf-8-sig" if bom else "utf-8"


def detectar_separador(path: Path, codificacao: str) -> str:
    """Count ; , tab and | in the header record (quotes respected, a header may contain a line break)."""
    with open(path, encoding=codificacao, errors="replace", newline="") as fh:
        amostra = fh.read(65536).replace("\x00", "")
    cont = {";": 0, ",": 0, "\t": 0, "|": 0}
    dentro = False
    for ch in amostra:
        if ch == '"':
            dentro = not dentro
        elif not dentro and ch in "\r\n":
            break
        elif not dentro and ch in cont:
            cont[ch] += 1
    sep = max(cont, key=cont.get)
    return sep if cont[sep] > 0 else ";"


def _desduplicar(nomes: list[str]) -> list[str]:
    """Repeated header names get the suffix pandas gives them in a CSV (X, X.1, X.2), so that a DataFrame column is
    always one Series. The display list (info.colunas) keeps the repeats; the spec matches the first occurrence.
    (2026-10-30: an XLSX with DOENCA_TRA twice, as the e-SUS Sinan mpox export has, aborted in _limpar.)"""
    vistos: dict[str, int] = {}
    out = []
    for n in nomes:
        k = vistos.get(n, 0)
        out.append(n if k == 0 else f"{n}.{k}")
        vistos[n] = k + 1
    return out


def _limpar(df: pd.DataFrame) -> pd.DataFrame:
    for c in df.columns:
        s = df[c].astype("object")
        m = s.notna()
        s[m] = s[m].astype(str).str.replace("\x00", "", regex=False).str.strip()
        df[c] = s.where(s.ne("") & s.notna(), None)
    return df


def _texto_celula(v):
    """XLSX cell -> text. Numbers that are integers lose the '.0'; dates become ISO dates."""
    import datetime as dt
    if v is None:
        return None
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if (v.hour, v.minute, v.second) == (0, 0, 0) else v.isoformat(sep=" ")
    if isinstance(v, dt.date):
        return v.isoformat()
    return str(v)


def ler_em_blocos(path: Path, tamanho: int = 100_000, codificacao: str | None = None, separador: str | None = None,
                  aba: str | None = None, pular_linhas_ruins: bool = False) -> tuple[InfoLeitura, Iterator[pd.DataFrame]]:
    """Return (info, iterator of DataFrames). Columns keep the display name; every cell is text or None."""
    path = Path(path)
    fmt = FORMATOS_SUPORTADOS.get(path.suffix.lower())
    if fmt is None:
        raise ValueError(f"formato nao suportado: {path.suffix}")
    info = InfoLeitura(arquivo=path.name, formato=fmt)

    if fmt == "csv":
        etapa("detectar codificacao")
        info.codificacao = codificacao or detectar_codificacao(path)
        etapa("detectar separador")
        info.separador = separador or detectar_separador(path, info.codificacao)

        def gen():
            etapa("ler csv")
            with open(path, encoding=info.codificacao, errors="strict", newline="") as fh:
                rd = pd.read_csv(_FiltroNul(fh, info), sep=info.separador, dtype=str, keep_default_na=False,
                                 na_values=[], chunksize=tamanho, quotechar='"', engine="c",
                                 on_bad_lines="skip" if pular_linhas_ruins else "error")
                for ch in rd:
                    ch.columns = [nome_exibicao(c) for c in ch.columns]
                    if not info.colunas:
                        info.colunas = list(ch.columns)
                    info.linhas += len(ch)
                    yield _limpar(ch)
        # read the header now so that info.colunas is known before the first chunk is consumed
        with open(path, encoding=info.codificacao, errors="replace", newline="") as fh:
            cab = next(csv.reader(_FiltroNul(fh, InfoLeitura(path.name, fmt)), delimiter=info.separador), [])
        info.colunas = [nome_exibicao(c) for c in cab]
        return info, gen()

    if fmt == "dbf":
        from dbfread import DBF
        info.codificacao = codificacao or "latin-1"
        etapa("abrir dbf")
        tabela = DBF(str(path), encoding=info.codificacao, raw=True, load=False, char_decode_errors="replace")
        info.colunas = [nome_exibicao(f.name) for f in tabela.fields]

        def gen():
            etapa("ler dbf")
            bloco = []
            for rec in tabela:
                bloco.append({nome_exibicao(k): (v.decode(info.codificacao, "replace") if isinstance(v, bytes) else v)
                              for k, v in rec.items()})
                if len(bloco) >= tamanho:
                    info.linhas += len(bloco)
                    yield _limpar(pd.DataFrame(bloco, columns=_desduplicar(info.colunas), dtype="object"))
                    bloco = []
            if bloco:
                info.linhas += len(bloco)
                yield _limpar(pd.DataFrame(bloco, columns=_desduplicar(info.colunas), dtype="object"))
        return info, gen()

    # xlsx
    import openpyxl
    etapa("abrir xlsx")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[aba] if aba else wb.worksheets[0]
    info.aba = ws.title
    linhas = ws.iter_rows(values_only=True)
    cab = next(linhas, ())
    info.colunas = [nome_exibicao(_texto_celula(c) or f"SEM_NOME_{i + 1}") for i, c in enumerate(cab)]

    def gen():
        etapa("ler xlsx")
        bloco = []
        n = len(info.colunas)
        for row in linhas:
            vals = [_texto_celula(v) for v in row[:n]] + [None] * max(0, n - len(row))
            if all(v is None for v in vals):
                continue
            bloco.append(vals)
            if len(bloco) >= tamanho:
                info.linhas += len(bloco)
                yield _limpar(pd.DataFrame(bloco, columns=_desduplicar(info.colunas), dtype="object"))
                bloco = []
        if bloco:
            info.linhas += len(bloco)
            yield _limpar(pd.DataFrame(bloco, columns=_desduplicar(info.colunas), dtype="object"))
        wb.close()
    return info, gen()


RE_CATEGORIA = re.compile(r"^[a-z0-9_]{1,40}$")

def normaliza_texto_livre(v) -> str:
    """Key used to match an open-text value with the released list: no accents, upper case, single spaces."""
    return " ".join(sem_acento(str(v)).upper().split())


def carregar_liberados(p: Path, colunas: list[str]) -> dict[str, dict[str, str]]:
    """Reads the released-values file (coluna;valor;categoria). Returns {column key: {normalised value: category}}.
    Refuses a category outside [a-z0-9_] (no free text leaks through the category) and a column not in the spec.
    Error messages give the line number, never the value."""
    chaves = {chave_coluna(c) for c in colunas}
    out: dict[str, dict[str, str]] = {k: {} for k in chaves}
    with open(p, encoding="utf-8", newline="") as fh:
        leitor = csv.DictReader(fh, delimiter=";")
        if leitor.fieldnames is None or [x.strip() for x in leitor.fieldnames] != ["coluna", "valor", "categoria"]:
            raise SystemExit(f"Arquivo de liberados recusado ({p.name}): cabecalho deve ser coluna;valor;categoria")
        for n, row in enumerate(leitor, 2):
            k = chave_coluna(row.get("coluna") or "")
            cat = (row.get("categoria") or "").strip()
            val = normaliza_texto_livre(row.get("valor") or "")
            if k not in chaves:
                raise SystemExit(f"Arquivo de liberados recusado ({p.name}), linha {n}: coluna fora da spec")
            if not RE_CATEGORIA.match(cat):
                raise SystemExit(f"Arquivo de liberados recusado ({p.name}), linha {n}: categoria deve ter so a-z, 0-9 e _")
            if not val:
                raise SystemExit(f"Arquivo de liberados recusado ({p.name}), linha {n}: valor vazio")
            if out[k].get(val, cat) != cat:
                raise SystemExit(f"Arquivo de liberados recusado ({p.name}), linha {n}: mesmo valor com duas categorias")
            out[k][val] = cat
    return out
