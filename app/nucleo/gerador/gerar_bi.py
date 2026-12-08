"""gerar_bi.py — builds the BI sheet of the IntegraSUS mpox panel from the e-SUS Sinan export (base), the GAL export
(completes and updates the classification) and the current BI sheet (kept as it is). The outputs carry the
notification number: run it only where the input files may be opened. Rules: bi_regras.py.

    python gerar_bi.py --rodada AAAA-MM-DD --esus <e-SUS.xlsx> --gal <gal.csv> --bi <BI.xlsx> --saida <pasta>
                       [--anterior <espelho da rodada anterior>] [--ano 2026] [--ano-fim AAAA]

What it does to the rows whose "Data de notificação" is from --ano (first year, 2026) to the year of the run (the first four
digits of --rodada, or --ano-fim); rows of other years and rows without number leave untouched:
  existing row   nothing changes, except "Classificação Final" of a row under investigation (or blank) when the rule gives
                 a final class; with --anterior, a cell also changes when the e-SUS value changed since that run
  new row        e-SUS notification of those years that is not in the BI and is not a second record of the same person
                 within 90 days; appended at the end
Everything the team has to check is painted (one colour per situation) and explained in CONFERIR_<rodada>.txt.

Writes in --saida: the full sheet (36 columns), the Integra sheet (6 columns), the txt, a zip with the three
and espelho_<rodada>.json (the memory of the run; input of the next one).
The terminal shows COUNTS ONLY: no number, name, label or date of a record is ever printed.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
import sys
import zipfile
from collections import Counter
from copy import copy
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import PatternFill

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bi_layout as L  # noqa: E402
import bi_regras as RG  # noqa: E402

try:
    import tomllib
except ModuleNotFoundError:  # pragma: no cover
    import tomli as tomllib

ABA = "DADOS BI"
FORMATO_DATA_PADRAO = "dd/mm/yyyy"       # used when a date column of the sheet has no date-formatted cell to copy the format from
COLUNAS_INTEGRA = [L.COL_MUN, L.COL_CLASSE, L.COL_IDADE, L.COL_DT_SIN, L.COL_SEXO, L.COL_DT_NOT]
# situation -> (fill colour, name of the colour, scope, explanation for the team)
SIT = {
    "NOVA": ("C6EFCE", "verde", "linha",
             "Linha nova, incluída pelo gerador: notificação do e-SUS que ainda não estava na planilha. Conferir e, se estiver certo, não precisa fazer nada."),
    "CLASSIF_ATUALIZADA": ("9DC3E6", "azul", "célula",
                           "Classificação Final atualizada pelo gerador: a linha estava em investigação (ou em branco) e o GAL ou o e-SUS já trazem a classificação."),
    "ESUS_MUDOU": ("7FE0D0", "verde-água", "célula",
                   "Célula atualizada pelo gerador porque o valor no e-SUS mudou desde a rodada anterior."),
    "DATA_PREENCHIDA": ("E6CFA9", "bege", "célula",
                        "Data de notificação ou Data Sintomas estava em branco na planilha e foi preenchida pelo gerador com a data do e-SUS. "
                        "Conferir."),
    "SEM_SINTOMAS": ("B5835A", "marrom", "célula",
                     "Data Sintomas em branco em linha do ano, sem data que o gerador pudesse buscar no e-SUS. A linha fica fora do que conta "
                     "o ano pela data de início dos sintomas. Conferir a ficha e preencher à mão; as confirmadas vêm primeiro na lista."),
    "DIFERE_ESUS": ("FFEB9C", "amarelo", "célula",
                    "Célula diferente do e-SUS. NÃO foi alterada (o que já estava na planilha vale). Conferir qual dos dois está certo."),
    "CONTRADIZ_GAL": ("FF7C80", "vermelho", "célula",
                      "Classificação Final da planilha contradiz o resultado do GAL para a pessoa. NÃO foi alterada. Conferir e corrigir à mão, se for o caso."),
    "REPETIDO": ("F4B183", "laranja", "número",
                 "Número de notificação repetido na planilha (duas ou mais linhas com o mesmo número). Nada foi alterado nem removido."),
    "FORA_ESUS": ("CC99FF", "lilás", "número",
                  "Número de notificação que não está na exportação do e-SUS (excluído na origem, digitado errado ou de outro agravo). Nada foi alterado."),
    "SEGUNDA_FICHA": ("BFBFBF", "cinza", "número",
                      "Segunda ficha da mesma pessoa em até 90 dias de outra ficha (pela regra, ficaria só a mais antiga). A linha foi mantida."),
    "NAO_LI": ("FF99CC", "rosa", "célula",
               "Rótulo que o gerador não reconheceu (grafia fora da lista) ou valor que ele não soube escrever. A célula não foi comparada; conferir à mão."),
}
ORDEM_SIT = list(SIT)
PRIORIDADE = {s: i for i, s in enumerate(["CONTRADIZ_GAL", "NAO_LI", "ESUS_MUDOU", "CLASSIF_ATUALIZADA", "DATA_PREENCHIDA", "SEM_SINTOMAS", "DIFERE_ESUS",
                                         "REPETIDO", "FORA_ESUS", "SEGUNDA_FICHA", "NOVA"])}
ROT_CLASSE = {"confirmado_laboratorial": "confirmado", "descartado": "descartado", "provavel": "provável", "em_investigacao": "em investigação",
              "perda_seguimento": "perda de seguimento", "exclusao": "exclusão"}


class Parou(SystemExit):
    def __init__(self, msg: str):
        super().__init__(f"PAROU: {msg}")


def texto(v):
    """Cell -> text, as the package reader does (integers without '.0', dates in ISO)."""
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
    t = str(v).strip()
    return t or None


def data_de(v) -> pd.Timestamp:
    if v is None or (isinstance(v, str) and not v.strip()):
        return pd.NaT
    if isinstance(v, (dt.datetime, dt.date)):
        return pd.Timestamp(v).normalize()
    t = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return pd.Timestamp(dt.datetime.strptime(t, fmt)).normalize()
        except ValueError:
            pass
    return pd.NaT


def fmt_data(d) -> str:
    return "(em branco)" if pd.isna(d) else pd.Timestamp(d).strftime("%d/%m/%Y")


def achar(df: pd.DataFrame, candidatos: list[str], dc, obrigatoria: bool = True, quem: str = "") -> str | None:
    mapa = {dc.chave_coluna(c): c for c in df.columns}
    for c in candidatos:
        if dc.chave_coluna(c) in mapa:
            return mapa[dc.chave_coluna(c)]
    if obrigatoria:
        raise Parou(f"{quem}: coluna ausente ({' ou '.join(candidatos)}).")
    return None


def ler_tabela(path: Path, dc) -> pd.DataFrame:
    _, blocos = dc.ler_em_blocos(path)
    partes = list(blocos)
    if not partes:
        raise Parou(f"{path.name}: sem linhas de dados.")
    return pd.concat(partes, ignore_index=True)


def chaves_pessoa(df: pd.DataFrame, spec: dict, dc, quem: str) -> pd.DataFrame:
    """Person keys with the normalisation of leitura.py (CPF, CNS, name|birth|sex); plain values, memory only."""
    ident, fm = spec["identificacao"], spec.get("formatos_data", ["%d/%m/%Y", "%Y-%m-%d"])
    vazio = pd.Series(pd.NA, index=df.index, dtype="object")
    c = achar(df, ident["cpf"], dc, False)
    cpf = dc.normaliza_cpf(df[c])[0] if c and df[c].notna().any() else vazio.copy()      # the package fails on an all-empty column
    c = achar(df, ident["cns"], dc, False)
    cns = dc.normaliza_cns(df[c], bool(ident.get("validar_digito_cns", True)))[0] if c and df[c].notna().any() else vazio.copy()
    c = achar(df, ident["nome"], dc, False)
    nome = dc.normaliza_nome(df[c]) if c else vazio.copy()
    c = achar(df, ident["data_nascimento"], dc, False)
    nasc = dc.parse_datas(df[c], fm)[0] if c else pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    c = achar(df, ident["sexo"], dc, False)
    sexo = dc.normaliza_sexo(df[c], spec.get("sexo_mapa", {})) if c else vazio.copy()
    nasc_txt = nasc.dt.strftime("%Y-%m-%d").astype("object").where(nasc.notna(), pd.NA)
    ok = nome.notna() & nasc_txt.notna() & sexo.notna()
    nns = vazio.copy()
    if ok.any():
        nns[ok] = nome[ok].astype(str) + "|" + nasc_txt[ok].astype(str) + "|" + sexo[ok].astype(str)
    out = pd.DataFrame({"pessoa_id_cpf": cpf.astype("object"), "pessoa_id_cns": cns.astype("object"), "pessoa_id_nns": nns})
    out = out.where(out.notna(), None)
    pessoa = out["pessoa_id_cpf"].map(lambda v: f"cpf:{v}" if v else None)
    pessoa = pessoa.where(pessoa.notna(), out["pessoa_id_cns"].map(lambda v: f"cns:{v}" if v else None))
    out["pessoa_id"] = pessoa.where(pessoa.notna(), out["pessoa_id_nns"].map(lambda v: f"nns:{v}" if v else None))
    if out["pessoa_id"].isna().all():
        raise Parou(f"{quem}: nenhuma linha com CPF, CNS ou nome+nascimento+sexo; não dá para ligar pessoas.")
    return out


def cod(s: pd.Series) -> pd.Series:
    """Code cell as text: stripped, '1.0' -> '1', empty -> NA."""
    def f(v):
        t = str(v).strip()
        if t.endswith(".0") and t[:-2].isdigit():
            t = t[:-2]
        return t or pd.NA
    return s.map(f, na_action="ignore").astype("object")


def carregar_esus(path: Path, spec: dict, dc) -> pd.DataFrame:
    df = ler_tabela(path, dc)
    fm = spec.get("formatos_data", ["%d/%m/%Y", "%Y-%m-%d"])
    q = "e-SUS"
    e = chaves_pessoa(df, spec, dc, q)
    e["sinan_notif_id"] = dc.normaliza_codigo(df[achar(df, ["NU_NOTIFIC", "NU_NOTIFICACAO"], dc, quem=q)])
    e["DT_NOTIFIC_d"] = dc.parse_datas(df[achar(df, ["DT_NOTIFIC"], dc, quem=q)], fm)[0]
    e["dt_sin"] = dc.parse_datas(df[achar(df, ["DT_SIN_PRI"], dc, quem=q)], fm)[0]
    e["CLASSI_FIN"] = cod(df[achar(df, ["CLASSI_FIN"], dc, quem=q)])
    e["sexo_cod"] = cod(df[achar(df, ["CS_SEXO"], dc, quem=q)])
    e["hiv_cod"] = cod(df[achar(df, ["HIV"], dc, quem=q)])
    uf = cod(df[achar(df, ["CO_UF_RES"], dc, quem=q)])
    mun = cod(df[achar(df, ["ID_MN_RESI"], dc, quem=q)]).map(lambda v: v[:6] if v[:6].isdigit() and len(v) >= 6 else pd.NA, na_action="ignore")
    idade = pd.to_numeric(cod(df[achar(df, ["NU_IDADE_N"], dc, quem=q)]), errors="coerce")
    idade = idade.where(idade < 1000, idade.where(idade // 1000 == 4) % 1000)        # 4xxx = years (SINAN coding), if used
    e["idade"] = idade.where((idade >= 0) & (idade <= 130)).astype("Int64")
    e["mun"] = ("m" + mun.astype(str)).where(mun.notna())
    uf = uf.where(uf.notna(), mun.map(lambda v: v[:2], na_action="ignore"))            # UF blank in the export: from the municipality
    e["uf"] = ("uf" + uf.astype(str)).where(uf.notna())
    e["sexo"] = e["sexo_cod"].map(RG.SEXO)
    e["hiv"] = e["hiv_cod"].map(RG.HIV)
    return e


def carregar_gal(path: Path, spec: dict, dc) -> pd.DataFrame:
    df = ler_tabela(path, dc)
    fm = spec.get("formatos_data", ["%d/%m/%Y", "%Y-%m-%d"])
    q = "GAL"
    g = chaves_pessoa(df, spec, dc, q)
    g["MPOX"] = df[achar(df, ["MPOX"], dc, quem=q)].map(lambda v: str(v).strip(), na_action="ignore")
    g["requisicao"] = df[achar(df, ["Requisição"], dc, quem=q)].map(lambda v: str(v).strip(), na_action="ignore")
    g["liberacao"] = dc.parse_datas(df[achar(df, ["Data da Liberação"], dc, quem=q)], fm)[0]
    c = achar(df, ["Estado de Residência"], dc, False)
    g["uf_res"] = df[c].map(lambda v: str(v).strip().upper(), na_action="ignore") if c else None
    return g                 # results other than Detectável / Não Detectável do not classify; main() counts them


class Planilha:
    """The BI workbook: values as exported (formulas as their cached value), rows in sheet order."""

    def __init__(self, path: Path, dc, liberados: dict):
        self.dc, self.lib = dc, liberados
        self.wb = openpyxl.load_workbook(path, data_only=True)
        if ABA not in self.wb.sheetnames:
            raise Parou(f"a planilha do BI não tem a aba '{ABA}'.")
        for nome in list(self.wb.sheetnames):
            if nome != ABA:
                del self.wb[nome]
        self.ws = self.wb[ABA]
        cab = [(" ".join(str(c.value).split()) if c.value is not None else None) for c in self.ws[1]][:len(L.COLUNAS_BI)]
        if cab != L.COLUNAS_BI:
            raise Parou(f"o cabeçalho da aba '{ABA}' não é o das 36 colunas conhecidas (difere em {sum(a != b for a, b in zip(cab, L.COLUNAS_BI)) + abs(len(cab) - len(L.COLUNAS_BI))} posição(ões)).")
        self.ix = {c: i + 1 for i, c in enumerate(L.COLUNAS_BI)}
        self.ultima = 1
        for r in range(self.ws.max_row, 1, -1):
            if any(self.ws.cell(r, j).value not in (None, "") for j in range(1, len(L.COLUNAS_BI) + 1)):
                self.ultima = r
                break
        self.ultima_original = self.ultima
        # 0.1.4 (2026-12-03): the format of the dates the generator writes is the most frequent date format of the column
        # itself, not the one of the last row (a last row with text or an empty "General" cell gave yyyy-mm-dd h:mm:ss).
        self.fmt_data, self.datas_formato = {}, {}
        for col in L.DATAS:
            fm, txt_n = Counter(), 0
            for r in range(2, self.ultima + 1):
                c = self.ws.cell(r, self.ix[col])
                if isinstance(c.value, (dt.datetime, dt.date)):
                    fm[c.number_format] += 1
                elif texto(c.value) is not None:
                    txt_n += 1
            self.fmt_data[col] = fm.most_common(1)[0][0] if fm else FORMATO_DATA_PADRAO
            self.datas_formato[col] = {"formato_escrito": self.fmt_data[col], "celulas_de_data_com_outro_formato": sum(fm.values()) - fm.get(self.fmt_data[col], 0),
                                       "celulas_com_texto_no_lugar_da_data": txt_n}

    def v(self, linha: int, col: str):
        return self.ws.cell(linha, self.ix[col]).value

    def cat(self, col: str, valor) -> str | None:
        t = texto(valor)
        if t is None:
            return None
        return self.lib[self.dc.chave_coluna(col)].get(self.dc.normaliza_texto_livre(t))

    def numero(self, linha: int):
        t = texto(self.v(linha, L.COL_NOTIF))
        if t is None:
            return None
        n = self.dc.normaliza_codigo(pd.Series([t]))[0]
        return None if pd.isna(n) else n


def rotulos_da_planilha(P: Planilha, ano: int, fim: int | None = None) -> dict:
    """category -> the most frequent spelling in the sheet itself (rows of the years ano..fim first, then the whole sheet)."""
    fim = ano if fim is None else fim
    cont = {c: ({}, {}) for c in (L.COL_CLASSE, L.COL_SEXO, L.COL_UF, L.COL_HIV, L.COL_MUN)}
    forma_mun = Counter()
    nomes = dict(L.municipios_ce())
    c7 = L.codigo7()
    for r in range(2, P.ultima_original + 1):
        do_ano = ano <= data_de(P.v(r, L.COL_DT_NOT)).year <= fim if not pd.isna(data_de(P.v(r, L.COL_DT_NOT))) else False
        for col, (a, t) in cont.items():
            v = P.v(r, col)
            k = P.cat(col, v)
            if k is None:
                continue
            t.setdefault(k, Counter())[v] += 1
            if do_ano:
                a.setdefault(k, Counter())[v] += 1
            if col == L.COL_MUN and k[1:] in nomes:
                alvo = P.dc.normaliza_texto_livre(texto(v))
                for i, var in enumerate(L.variantes_municipio(k[1:], c7[k[1:]], nomes[k[1:]])):
                    if P.dc.normaliza_texto_livre(var) == alvo:
                        forma_mun[i] += 1
                        break
    rot = {col: {k: (a.get(k) or t[k]).most_common(1)[0][0] for k in t} for col, (a, t) in cont.items()}
    rot["_forma_mun"] = forma_mun.most_common(1)[0][0] if forma_mun else None
    return rot


def rotulo(rot: dict, col: str, categoria):
    """Label to write for a category; None when the sheet never showed one (the caller flags the cell)."""
    if categoria is None or pd.isna(categoria):
        return None
    if categoria in rot[col]:
        return rot[col][categoria]
    if col == L.COL_MUN and rot["_forma_mun"] is not None:
        nomes, c7 = dict(L.municipios_ce()), L.codigo7()
        c6 = categoria[1:]
        if c6 in nomes:
            return L.variantes_municipio(c6, c7[c6], nomes[c6])[rot["_forma_mun"]]
    return None


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--rodada", required=True)
    ap.add_argument("--esus", required=True)
    ap.add_argument("--gal", required=True)
    ap.add_argument("--bi", required=True)
    ap.add_argument("--saida", required=True)
    ap.add_argument("--anterior", help="espelho_<rodada>.json da rodada anterior; sem ele, é a primeira rodada (nenhuma célula antiga muda, fora a classificação em investigação)")
    ap.add_argument("--ano", type=int, default=2026, help="primeiro ano das linhas que o gerador acompanha")
    ap.add_argument("--ano-fim", type=int, help="último ano das linhas que o gerador acompanha; sem ele, o ano da rodada")
    ap.add_argument("--pacote", default=str(HERE.parent / "pacote"))
    ap.add_argument("--refazer", action="store_true", help="sobrescreve as saídas desta rodada na pasta")
    a = ap.parse_args(argv)
    sys.path.insert(0, a.pacote)
    import leitura as dc

    # 0.1.5 (2026-12-08): the generator follows the rows notified from --ano to the year of the run, not one fixed year
    m = re.match(r"(\d{4})-\d{2}-\d{2}", a.rodada)
    fim = a.ano_fim if a.ano_fim is not None else int(m.group(1)) if m else None
    if fim is None:
        raise Parou("o nome da rodada não começa por uma data (AAAA-MM-DD); informe --ano-fim.")
    if fim < a.ano:
        raise Parou(f"a data da rodada é de {fim}, antes de {a.ano}, o primeiro ano que o gerador acompanha. Confira a data do computador.")
    de_per = f"de {a.ano}" if fim == a.ano else f"de {a.ano} a {fim}"
    em_per = f"em {a.ano}" if fim == a.ano else de_per

    def no_periodo(s: pd.Series) -> pd.Series:
        return pd.to_numeric(s, errors="coerce").between(a.ano, fim)

    saida = Path(a.saida)
    nomes = {"completa": f"BI_mpox_completa_{a.rodada}.xlsx", "integra": f"BI_mpox_integra_{a.rodada}.xlsx", "txt": f"CONFERIR_{a.rodada}.txt",
             "zip": f"bi_mpox_{a.rodada}.zip", "espelho": f"espelho_{a.rodada}.json"}
    if not a.refazer and any((saida / n).exists() for n in nomes.values()):
        raise Parou("a pasta de saída já tem arquivos desta rodada; use --refazer para sobrescrever.")
    spec_e = tomllib.loads((HERE / "spec" / "esus_sinan_mpox.toml").read_text(encoding="utf-8"))
    spec_g = tomllib.loads((HERE / "spec" / "gal_mpox.toml").read_text(encoding="utf-8"))
    lib = dc.carregar_liberados(HERE / "spec" / "bi_mpox_liberados.csv", L.CATEGORICAS)
    anterior = json.loads(Path(a.anterior).read_text(encoding="utf-8")) if a.anterior else None
    if anterior is not None and anterior.get("ano") != a.ano:
        raise Parou("o espelho da rodada anterior é de outro ano.")

    E = carregar_esus(Path(a.esus), spec_e, dc)
    G = carregar_gal(Path(a.gal), spec_g, dc)
    P = Planilha(Path(a.bi), dc, lib)
    rot = rotulos_da_planilha(P, a.ano, fim)

    # ------------------------------------------------------------------ the sheet, row by row
    linhas = []
    for r in range(2, P.ultima_original + 1):
        d = data_de(P.v(r, L.COL_DT_NOT))
        linhas.append({"linha": r, "num": P.numero(r), "ano": None if pd.isna(d) else int(d.year)})
    B = pd.DataFrame(linhas)
    nums_bi = set(B["num"].dropna())
    rep_bi = {k for k, n in Counter(B["num"].dropna()).items() if n > 1}

    # ------------------------------------------------------------------ the rule on the e-SUS
    E["classe"], E["det"], E["nd"] = RG.regra_gal(E, G)
    E["aberta"] = RG.txt(E["CLASSI_FIN"]).isin(RG.ABERTA)
    E["fica"] = RG.uma_por_episodio(E, nums_bi)
    E["ano"] = E["DT_NOTIFIC_d"].dt.year
    rep_e = {k for k, n in Counter(E["sinan_notif_id"].dropna()).items() if n > 1}
    por_num = {n: i for i, n in E["sinan_notif_id"].dropna().items() if n not in rep_e}
    esp_ant = anterior["registros"] if anterior else {}

    # rows with an EMPTY notification date (0.1.2, 2026-12-03): completed from the e-SUS when the number appears once in
    # the sheet and links to one e-SUS record of the years followed; the others stay as they came and are listed in the txt.
    completar: set[int] = set()
    nao_completadas: list[tuple[int, object, str]] = []
    for _, b in B[B["ano"].isna()].iterrows():
        r, num = int(b["linha"]), b["num"]
        if all(P.ws.cell(r, j).value in (None, "") for j in range(1, len(L.COLUNAS_BI) + 1)):
            continue                                           # a fully empty row in the middle of the sheet
        if texto(P.v(r, L.COL_DT_NOT)) is not None:
            motivo = "a célula tem um valor que o gerador não leu como data"
        elif num is None or pd.isna(num):
            motivo = "linha sem número de notificação"
        elif num in rep_bi:
            motivo = "número repetido na planilha"
        elif num in rep_e:
            motivo = "número em mais de uma ficha na exportação do e-SUS"
        elif num not in por_num:
            motivo = "número fora da exportação do e-SUS"
        elif pd.isna(E.at[por_num[num], "DT_NOTIFIC_d"]):
            motivo = "ficha do e-SUS sem data de notificação"
        elif not a.ano <= E.at[por_num[num], "ano"] <= fim:
            motivo = f"ficha do e-SUS com notificação fora {de_per}"
        else:
            completar.add(r)
            continue
        nao_completadas.append((r, None if num is None or pd.isna(num) else num, motivo))
    B["do_ano"] = no_periodo(B["ano"]) | B["linha"].isin(completar)

    itens: list[dict] = []
    pintar: dict[tuple[int, str | None], str] = {}          # (row, column or None for the whole row) -> situation

    def marcar(sit, linha, col, num, bi="", fonte="", obs=""):
        itens.append({"sit": sit, "linha": linha, "num": num, "coluna": col or "", "bi": bi, "fonte": fonte, "obs": obs})
        k = (linha, col)
        if k not in pintar or PRIORIDADE[sit] < PRIORIDADE[pintar[k]]:
            pintar[k] = sit

    def gal_da_pessoa(i) -> str:
        m = pd.Series(False, index=G.index)
        for c in RG.LIG:
            if E.at[i, c] is not None and not pd.isna(E.at[i, c]):
                m |= G[c] == E.at[i, c]
        g = G[m].sort_values("liberacao")
        return "; ".join(f"requisição {q} {res} liberado em {fmt_data(d)}" for q, res, d in zip(g["requisicao"], g["MPOX"], g["liberacao"]))

    def fonte_classe(i) -> str:
        if E.at[i, "aberta"] and (E.at[i, "det"] or E.at[i, "nd"]):
            return "GAL: " + gal_da_pessoa(i)
        cf = E.at[i, "CLASSI_FIN"]
        return f"e-SUS: CLASSI_FIN {'em branco' if pd.isna(cf) else cf}"

    def espelho_de(i) -> dict:
        g = lambda c: None if pd.isna(E.at[i, c]) else E.at[i, c]  # noqa: E731
        return {"classe": g("classe"), "mun": g("mun"), "uf": g("uf"), "sexo": g("sexo"), "hiv": g("hiv"),
                "idade": None if pd.isna(E.at[i, "idade"]) else int(E.at[i, "idade"]),
                "dt_not": None if pd.isna(E.at[i, "DT_NOTIFIC_d"]) else E.at[i, "DT_NOTIFIC_d"].strftime("%Y-%m-%d"),
                "dt_sin": None if pd.isna(E.at[i, "dt_sin"]) else E.at[i, "dt_sin"].strftime("%Y-%m-%d")}

    def escrever(linha, col, valor):
        P.ws.cell(linha, P.ix[col]).value = valor
        if col in P.fmt_data and isinstance(valor, (dt.datetime, dt.date)):
            P.ws.cell(linha, P.ix[col]).number_format = P.fmt_data[col]

    cont = Counter()
    difere_por_coluna = Counter()
    classif_para = Counter()
    for _, b in B[B["do_ano"] & B["num"].notna()].iterrows():
        r, num = int(b["linha"]), b["num"]
        if num in rep_bi:
            marcar("REPETIDO", r, L.COL_NOTIF, num, obs="o número está no e-SUS" if num in set(E["sinan_notif_id"]) else "o número não está no e-SUS")
            continue
        if num in rep_e:
            marcar("NAO_LI", r, L.COL_NOTIF, num, obs="o número aparece em mais de uma ficha na exportação do e-SUS; linha não comparada")
            continue
        if num not in por_num:
            marcar("FORA_ESUS", r, L.COL_NOTIF, num)
            continue
        i = por_num[num]
        ant = esp_ant.get(str(num))
        agora = espelho_de(i)
        if not E.at[i, "fica"]:
            marcar("SEGUNDA_FICHA", r, L.COL_NOTIF, num)
        if r in completar:                                     # same look as the date cell of the last row of the sheet
            P.ws.cell(r, P.ix[L.COL_DT_NOT])._style = copy(P.ws.cell(P.ultima_original, P.ix[L.COL_DT_NOT])._style)
            escrever(r, L.COL_DT_NOT, E.at[i, "DT_NOTIFIC_d"].to_pydatetime())
            marcar("DATA_PREENCHIDA", r, L.COL_DT_NOT, num, "(em branco)", fmt_data(E.at[i, "DT_NOTIFIC_d"]))

        # --- Classificação Final
        bruto = P.v(r, L.COL_CLASSE)
        c_bi, c_regra = P.cat(L.COL_CLASSE, bruto), agora["classe"]
        if texto(bruto) is None or c_bi == "em_investigacao":
            if c_regra != "em_investigacao":
                novo = rotulo(rot, L.COL_CLASSE, c_regra)
                if novo is None:
                    marcar("NAO_LI", r, L.COL_CLASSE, num, texto(bruto) or "(em branco)", ROT_CLASSE.get(c_regra, c_regra),
                           "a planilha não tem nenhuma linha com essa classificação para o gerador copiar a grafia; preencher à mão. " + fonte_classe(i))
                else:
                    escrever(r, L.COL_CLASSE, novo)
                    marcar("CLASSIF_ATUALIZADA", r, L.COL_CLASSE, num, texto(bruto) or "(em branco)", str(novo), fonte_classe(i))
                    classif_para[c_regra] += 1
        elif c_bi is None:
            marcar("NAO_LI", r, L.COL_CLASSE, num, texto(bruto), ROT_CLASSE.get(c_regra, c_regra), fonte_classe(i))
        elif c_bi != c_regra:
            novo = rotulo(rot, L.COL_CLASSE, c_regra)
            if ant is not None and ant.get("classe") != c_regra and novo is not None:
                escrever(r, L.COL_CLASSE, novo)
                marcar("ESUS_MUDOU", r, L.COL_CLASSE, num, texto(bruto), str(novo), fonte_classe(i))
            elif E.at[i, "aberta"] and (E.at[i, "det"] or E.at[i, "nd"]):
                marcar("CONTRADIZ_GAL", r, L.COL_CLASSE, num, texto(bruto), ROT_CLASSE.get(c_regra, c_regra), fonte_classe(i))
            else:
                marcar("DIFERE_ESUS", r, L.COL_CLASSE, num, texto(bruto), ROT_CLASSE.get(c_regra, c_regra), fonte_classe(i))
                difere_por_coluna[L.COL_CLASSE] += 1

        # --- the other typed columns
        for col, chave, tipo in ((L.COL_MUN, "mun", "cat"), (L.COL_UF, "uf", "cat"), (L.COL_SEXO, "sexo", "cat"), (L.COL_HIV, "hiv", "cat"),
                                 (L.COL_IDADE, "idade", "int"), (L.COL_DT_NOT, "dt_not", "data"), (L.COL_DT_SIN, "dt_sin", "data")):
            bruto = P.v(r, col)
            es = agora[chave]
            if tipo == "cat":
                v_bi = P.cat(col, bruto)
                if texto(bruto) is not None and v_bi is None:
                    marcar("NAO_LI", r, col, num, texto(bruto), "" if es is None else str(rotulo(rot, col, es) or es))
                    continue
                txt_es = "(em branco)" if es is None else str(rotulo(rot, col, es) or es)
            elif tipo == "int":
                t = texto(bruto)
                v_bi = int(t) if t is not None and t.isdigit() else (None if t is None else t)
                txt_es = "(em branco)" if es is None else str(es)
            else:
                d = data_de(bruto)
                v_bi = None if pd.isna(d) else d.strftime("%Y-%m-%d")
                txt_es = "(em branco)" if es is None else fmt_data(pd.Timestamp(es))
            if v_bi == es:
                continue
            if col == L.COL_HIV and (v_bi is None or es is None):       # only filled x filled counts for HIV (2026-11-13)
                continue
            if col == L.COL_DT_SIN and texto(bruto) is None:           # 0.1.3 (2026-12-03): an EMPTY cell gets the e-SUS date
                P.ws.cell(r, P.ix[col])._style = copy(P.ws.cell(P.ultima_original, P.ix[col])._style)
                escrever(r, col, pd.Timestamp(es).to_pydatetime())
                marcar("DATA_PREENCHIDA", r, col, num, "(em branco)", txt_es)
                continue
            mudou = ant is not None and ant.get(chave) != es and es is not None
            if mudou:
                novo = rotulo(rot, col, es) if tipo == "cat" else es if tipo == "int" else pd.Timestamp(es).to_pydatetime()
                if novo is not None:
                    escrever(r, col, novo)
                    marcar("ESUS_MUDOU", r, col, num, texto(bruto) or "(em branco)", txt_es)
                    continue
            marcar("DIFERE_ESUS", r, col, num, texto(bruto) or "(em branco)", txt_es)
            difere_por_coluna[col] += 1

    # ------------------------------------------------------------------ new rows
    novas = E[no_periodo(E["ano"]) & E["sinan_notif_id"].notna() & ~E["sinan_notif_id"].isin(nums_bi) & ~E["sinan_notif_id"].isin(rep_e)]
    fora_segunda = novas[~novas["fica"]]
    novas = novas[novas["fica"]].sort_values(["DT_NOTIFIC_d", "sinan_notif_id"])
    modelo = P.ultima_original
    for i in novas.index:
        P.ultima += 1
        r, num = P.ultima, E.at[i, "sinan_notif_id"]
        for col in L.COLUNAS_BI:                               # same look as the last row of the sheet
            src, dst = P.ws.cell(modelo, P.ix[col]), P.ws.cell(r, P.ix[col])
            dst._style = copy(src._style)
            dst.value = None
        agora = espelho_de(i)
        escrever(r, L.COL_NOTIF, int(num) if str(num).isdigit() else num)
        marcar("NOVA", r, None, num, obs=fonte_classe(i))
        for col, chave in ((L.COL_CLASSE, "classe"), (L.COL_MUN, "mun"), (L.COL_UF, "uf"), (L.COL_SEXO, "sexo"), (L.COL_HIV, "hiv")):
            if agora[chave] is None:
                continue
            v = rotulo(rot, col, agora[chave])
            if v is None:
                marcar("NAO_LI", r, col, num, "(linha nova)", ROT_CLASSE.get(agora[chave], agora[chave]),
                       "a planilha não tem a grafia desse valor para o gerador copiar; preencher à mão")
            else:
                escrever(r, col, v)
        if agora["idade"] is not None:
            escrever(r, L.COL_IDADE, agora["idade"])
        for col, chave in ((L.COL_DT_NOT, "dt_not"), (L.COL_DT_SIN, "dt_sin")):
            if agora[chave] is not None:
                escrever(r, col, pd.Timestamp(agora[chave]).to_pydatetime())

    # ------------------------------------------------------------------ rows of the year without a symptom date (0.1.3)
    # Nothing is written here: the cell is painted and the row is listed, confirmed ones first (2026-12-03).
    sem_sintomas: list[dict] = []
    do_ano_saida = [(int(b["linha"]), b["num"]) for _, b in B[B["do_ano"]].iterrows()]
    do_ano_saida += [(r, P.numero(r)) for r in range(P.ultima_original + 1, P.ultima + 1)]
    for r, num in do_ano_saida:
        if texto(P.v(r, L.COL_DT_SIN)) is not None:
            continue
        num = None if num is None or pd.isna(num) else num
        if num is None:
            motivo = "linha sem número de notificação, não comparada com o e-SUS"
        elif num in rep_bi:
            motivo = "número repetido na planilha, linha não comparada com o e-SUS"
        elif num in rep_e:
            motivo = "número em mais de uma ficha na exportação do e-SUS, linha não comparada"
        elif num not in por_num:
            motivo = "número fora da exportação do e-SUS"
        else:
            motivo = "a ficha do e-SUS também está sem a data de início dos sintomas"
        bruto = P.v(r, L.COL_CLASSE)
        c = P.cat(L.COL_CLASSE, bruto)
        confirmada = c == "confirmado_laboratorial"
        classe_txt = "(em branco)" if texto(bruto) is None else ROT_CLASSE.get(c, texto(bruto))
        sem_sintomas.append({"linha": r, "confirmada": confirmada})
        marcar("SEM_SINTOMAS", r, L.COL_DT_SIN, "(sem número)" if num is None else num,
               obs=("CONFIRMADO | " if confirmada else "") + f"classificação: {classe_txt} | {motivo}")
    n_sem_sin, n_sem_sin_conf = len(sem_sintomas), sum(x["confirmada"] for x in sem_sintomas)
    confirmadas_sem = {x["linha"] for x in sem_sintomas if x["confirmada"]}

    # ------------------------------------------------------------------ GAL positives without a record
    det = G[G["MPOX"] == RG.DET]
    sem_ficha = det[~RG.em(det, E)]
    avisos = []
    for _, g in sem_ficha.groupby(sem_ficha["pessoa_id"].fillna("?")):
        avisos.append({"requisicoes": sorted(set(g["requisicao"].dropna())), "liberacao": g["liberacao"].min(), "uf": next(iter(g["uf_res"].dropna()), "")})

    # ------------------------------------------------------------------ paint and write
    fills = {s: PatternFill("solid", start_color=v[0], end_color=v[0]) for s, v in SIT.items()}
    for (r, col), s in pintar.items():
        for c in (L.COLUNAS_BI if col is None else [col]):
            if col is None and (r, c) in pintar:
                continue
            P.ws.cell(r, P.ix[c]).fill = fills[s]
    saida.mkdir(parents=True, exist_ok=True)
    P.wb.save(saida / nomes["completa"])

    # the Integra sheet: the same file without the other 30 columns (same rows, same order, same look)
    por_linha = {}
    for (r, col), s in pintar.items():
        if col is None or col == L.COL_NOTIF:
            por_linha[r] = s if r not in por_linha or PRIORIDADE[s] < PRIORIDADE[por_linha[r]] else por_linha[r]
    wb2 = openpyxl.load_workbook(saida / nomes["completa"])
    ws2 = wb2[ABA]
    for j in range(len(L.COLUNAS_BI), 0, -1):
        if L.COLUNAS_BI[j - 1] not in COLUNAS_INTEGRA:
            ws2.delete_cols(j)
    assert [ws2.cell(1, j).value for j in range(1, len(COLUNAS_INTEGRA) + 1)] == COLUNAS_INTEGRA
    for r, s in por_linha.items():
        for j, c in enumerate(COLUNAS_INTEGRA, 1):
            if (r, c) not in pintar:
                ws2.cell(r, j).fill = fills[s]
    wb2.save(saida / nomes["integra"])

    # ------------------------------------------------------------------ the txt for the team
    T = [f"BI de mpox — o que conferir — rodada {a.rodada} (gerado em {dt.datetime.now().strftime('%d/%m/%Y %H:%M')})", "",
         f"Planilhas: {nomes['completa']} (36 colunas) e {nomes['integra']} (6 colunas, mesmas linhas e mesma ordem).",
         f"O gerador só mexe nas linhas com Data de notificação {em_per}. As outras saem como entraram.",
         f"Linha com a Data de notificação em branco: se o número liga a uma ficha {de_per} no e-SUS, o gerador preenche a data (bege) e "
         "trata a linha como as demais; se não liga, a linha sai como entrou e está listada no fim deste arquivo.",
         f"Data Sintomas em branco em linha {de_per}: se a ficha do e-SUS tem a data, o gerador preenche (bege); se não tem, ou se a "
         "linha não pôde ser comparada com o e-SUS, a célula fica em branco, pintada de marrom, e a linha está na lista MARROM abaixo.",
         f"LINHAS {de_per.upper()} SEM DATA SINTOMAS: {n_sem_sin}, das quais {n_sem_sin_conf} confirmada(s).",
         "As colunas que eram fórmula (sintomas, IST) saem como valor.",
         "ESTE ARQUIVO TEM NÚMERO DE NOTIFICAÇÃO E DE REQUISIÇÃO: uso interno da equipe.", "", "CORES", "-----"]
    n_sit = Counter(x["sit"] for x in itens)
    for s in ORDEM_SIT:
        cor, nome_cor, escopo, exp = SIT[s]
        onde = {"linha": "a linha inteira", "célula": "a célula", "número": "a célula do número (na planilha de 6 colunas, a linha inteira)"}[escopo]
        T.append(f"{nome_cor.upper()} ({onde}) — {n_sit.get(s, 0)} item(ns). {exp}")
    for s in ORDEM_SIT:
        grupo = sorted((x for x in itens if x["sit"] == s),
                       key=lambda x: (s == "SEM_SINTOMAS" and x["linha"] not in confirmadas_sem, x["linha"], x["coluna"]))
        if not grupo:
            continue
        T += ["", f"{SIT[s][1].upper()} — {len(grupo)} item(ns)", "-" * 40]
        for x in grupo:
            partes = [f"linha {x['linha']}", f"notificação {x['num']}"]
            if x["coluna"] and x["coluna"] != L.COL_NOTIF:
                partes.append(f"coluna {x['coluna']}")
            if x["bi"]:
                partes.append(f"planilha: {x['bi']}")
            if x["fonte"]:
                partes.append(("agora: " if s in ("CLASSIF_ATUALIZADA", "ESUS_MUDOU", "DATA_PREENCHIDA") else "e-SUS/GAL: ") + x["fonte"])
            if x["obs"]:
                partes.append(x["obs"])
            T.append(" | ".join(partes))
    T += ["", f"NOTIFICAÇÕES DO e-SUS {de_per.upper()} QUE NÃO ENTRARAM — {len(fora_segunda)} (segunda ficha da mesma pessoa em até {RG.JANELA} dias)", "-" * 40]
    T += [f"notificação {n} de {fmt_data(d)}" for n, d in zip(fora_segunda["sinan_notif_id"], fora_segunda["DT_NOTIFIC_d"])]
    T += ["", f"GAL: PESSOAS COM MPOX DETECTÁVEL SEM FICHA NO e-SUS — {len(avisos)}", "-" * 40,
          "Não entram na planilha (não há notificação). Buscar pela requisição no GAL e providenciar a notificação."]
    T += [f"requisição {', '.join(x['requisicoes']) or '(sem número)'} | primeira liberação em {fmt_data(x['liberacao'])} | UF de residência {x['uf'] or '(em branco)'}"
          for x in sorted(avisos, key=lambda x: (pd.Timestamp.max if pd.isna(x["liberacao"]) else x["liberacao"]))]
    T += ["", f"LINHAS SEM DATA DE NOTIFICAÇÃO QUE O GERADOR NÃO COMPLETOU — {len(nao_completadas)}", "-" * 40,
          "Saíram como entraram. Sem a Data de notificação o gerador não atualiza a linha: preencher à mão."]
    T += [f"linha {r} | notificação {'(sem número)' if n is None else n} | {motivo}" for r, n, motivo in nao_completadas]
    (saida / nomes["txt"]).write_text("\n".join(T) + "\n", encoding="utf-8")

    espelho = {"rodada": a.rodada, "ano": a.ano, "registros": {str(E.at[i, "sinan_notif_id"]): espelho_de(i) for i in E.index
                                                              if a.ano <= E.at[i, "ano"] <= fim and E.at[i, "sinan_notif_id"] in por_num}}
    (saida / nomes["espelho"]).write_text(json.dumps(espelho, ensure_ascii=False), encoding="utf-8")
    with zipfile.ZipFile(saida / nomes["zip"], "w", zipfile.ZIP_DEFLATED) as z:
        for k in ("completa", "integra", "txt"):
            z.write(saida / nomes[k], nomes[k])

    # ------------------------------------------------------------------ counts for the terminal (no value of any record)
    def cartoes() -> dict:
        c = Counter()
        for r in range(2, P.ultima + 1):
            d = data_de(P.v(r, L.COL_DT_NOT))
            if not pd.isna(d) and a.ano <= d.year <= fim:
                c[P.cat(L.COL_CLASSE, P.v(r, L.COL_CLASSE)) or ("(em branco)" if texto(P.v(r, L.COL_CLASSE)) is None else "(não lido)")] += 1
        return dict(sorted(c.items()))

    n_ano_antes = int(no_periodo(B["ano"]).sum())
    resumo = {
        "rodada": a.rodada, "ano": a.ano, "ano_fim": fim, "primeira_rodada": anterior is None,
        "entradas": {"esus_linhas": len(E), "esus_do_ano": int(no_periodo(E["ano"]).sum()), "gal_linhas": len(G),
                     "gal_pessoas_detectavel": int(det["pessoa_id"].nunique()), "bi_linhas": len(B), "bi_do_ano": n_ano_antes},
        "linhas_do_ano": {"antes": n_ano_antes, "sem_data_completadas": len(completar), "novas": len(novas),
                          "depois": n_ano_antes + len(completar) + len(novas)},
        "linhas_sem_data_nao_completadas": len(nao_completadas),
        "datas_formato": P.datas_formato,
        "data_sintomas": {"preenchidas_pelo_esus": sum(x["sit"] == "DATA_PREENCHIDA" and x["coluna"] == L.COL_DT_SIN for x in itens),
                          "em_branco": n_sem_sin, "em_branco_confirmadas": n_sem_sin_conf},
        "situacoes": {s: n_sit.get(s, 0) for s in ORDEM_SIT},
        "linhas_com_numero_repetido": n_sit.get("REPETIDO", 0), "numeros_repetidos": len({x["num"] for x in itens if x["sit"] == "REPETIDO"}),
        "classificacao_atualizada_para": dict(classif_para), "difere_do_esus_por_coluna": dict(difere_por_coluna),
        "nao_entraram_por_segunda_ficha": len(fora_segunda), "gal_detectavel_sem_ficha": len(avisos),
        "gal_linhas_com_outro_resultado_ou_em_branco": int((~G["MPOX"].isin([RG.DET, RG.NDET])).sum()),
        "esus_numeros_repetidos": len(rep_e), "municipio_grafia_dominante": rot["_forma_mun"],
        "classificacao_do_ano_depois": cartoes(),
    }
    print(f"Gerador do BI de mpox — rodada {a.rodada}, {f'ano {a.ano}' if fim == a.ano else f'anos {a.ano} a {fim}'} ({'primeira rodada' if anterior is None else 'com espelho da rodada anterior'})")
    print(json.dumps(resumo, ensure_ascii=False, indent=1))
    z = saida / nomes["zip"]
    print(f"gravado em {saida.name}/: {', '.join(nomes.values())}")
    print(f"zip: {z.stat().st_size} bytes, sha256 {hashlib.sha256(z.read_bytes()).hexdigest()[:12]}…")
    return 0


def seguro() -> int:
    """Runs main(); an unexpected error shows its type and the lines of this script, never the message (it may carry a value)."""
    import traceback
    import warnings
    warnings.simplefilter("ignore")
    try:
        return main()
    except SystemExit:
        raise
    except BaseException as e:  # noqa: BLE001
        onde = [f"{Path(f.filename).name}:{f.lineno} ({f.name})" for f in traceback.extract_tb(e.__traceback__)]
        print(f"ERRO: {type(e).__name__} em {' > '.join(onde[-4:])}. Mensagem omitida (pode conter valor). Nada foi gravado; envie esta linha a quem mantém o programa.")
        return 1


if __name__ == "__main__":
    sys.exit(seguro())
