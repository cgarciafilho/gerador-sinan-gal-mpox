"""rodar_bi.py — launcher of the BI generator for the team's Windows machines.

It does not compute anything of its own: it recognises the dragged files by their content, chooses the name of the run and
the memory of the previous run, calls the generator (gerar_bi.main) and then checks the output
against the input (A1-A5). The package for Windows is this same folder plus an embeddable Python (build_windows_zip.sh).

    gerar_bi_mpox.bat <e-SUS> <GAL> <planilha do BI> [memória espelho_*.json]        (drag the files onto the .bat)
    options, for tests: --pasta <working folder> --data AAAA-MM-DD --nao-abrir --respostas S,N (answers to the questions,
    in order, when the keyboard cannot be scripted)

Screen and registro_<rodada>.txt carry COUNTS ONLY: no value of a record, and the registro carries no file name either.
"""
from __future__ import annotations

import argparse
import contextlib
import datetime as dt
import io
import json
import os
import platform
import re
import shutil
import sys
import time
import traceback
import warnings
from pathlib import Path

VERSAO = "0.1.5"
NOME = "Gerador da planilha do BI de mpox"
HERE = Path(__file__).resolve().parent
GERADOR, PACOTE, RAIZ = HERE / "nucleo" / "gerador", HERE / "nucleo" / "pacote", HERE.parent
TIPOS = {"esus": "exportação do e-SUS Sinan", "gal": "exportação do GAL", "bi": "planilha do BI", "memoria": "memória da rodada anterior"}
OBRIGATORIOS = ("esus", "gal", "bi")
PREFIXO_RUIM = "NAO_USAR_"
QUEM = "a quem lhe enviou o programa"


class Parar(Exception):
    """Expected stop, with a message that carries no value of a record."""


def _modulos():
    for p in (str(GERADOR), str(PACOTE)):
        if p not in sys.path:
            sys.path.insert(0, p)
    import bi_layout as L
    import leitura as dc
    import gerar_bi as GB
    return GB, L, dc


# --------------------------------------------------------------------------------------------- recognising the files
def reconhecer(path: Path, dc) -> tuple[str | None, int]:
    """(kind, number of columns) of one file, by content only. kind is None when it is none of the four."""
    suf = path.suffix.lower()
    if suf == ".json":
        try:
            d = json.loads(path.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            return None, 0
        ok = isinstance(d, dict) and {"rodada", "ano", "registros"} <= set(d) and isinstance(d["registros"], dict)
        return ("memoria" if ok else None), 0
    if suf not in dc.FORMATOS_SUPORTADOS or suf == ".dbf":
        return None, 0
    if suf in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        nomes = list(wb.sheetnames)
        wb.close()
        if "DADOS BI" in nomes:
            return "bi", 0
    info, blocos = dc.ler_em_blocos(path, tamanho=5)
    primeiro = next(iter(blocos), None)
    colunas = list(primeiro.columns) if primeiro is not None else list(info.colunas)
    ch = {dc.chave_coluna(c) for c in colunas}
    if ({"NUNOTIFIC", "NUNOTIFICACAO"} & ch) and {"DTNOTIFIC", "CLASSIFIN"} <= ch:
        return "esus", len(colunas)
    if {"REQUISICAO", "MPOX"} <= ch:
        return "gal", len(colunas)
    return None, len(colunas)


def separar(arquivos: list[Path], dc) -> tuple[dict[str, Path], list[str]]:
    """{kind: path} and the description of each dragged file (position, extension, kind), without its name."""
    por_tipo: dict[str, list[Path]] = {}
    descr = []
    for k, p in enumerate(arquivos, 1):
        if not p.is_file():
            raise Parar(f"o {k}º item arrastado não é um arquivo (é uma pasta ou não existe mais).")
        try:
            tipo, ncol = reconhecer(p, dc)
        except Exception as e:  # noqa: BLE001
            tipo, ncol = None, 0
            descr.append(f"{k}º arquivo ({p.suffix.lower() or 'sem extensão'}): NÃO RECONHECIDO (não consegui ler como planilha: {type(e).__name__})")
            por_tipo.setdefault("?", []).append(p)
            continue
        descr.append(f"{k}º arquivo ({p.suffix.lower() or 'sem extensão'}, {p.stat().st_size} bytes"
                     + (f", {ncol} colunas" if ncol else "") + f"): {TIPOS.get(tipo, 'NÃO RECONHECIDO')}")
        por_tipo.setdefault(tipo or "?", []).append(p)
    erros = []
    if "?" in por_tipo:
        erros.append(f"{len(por_tipo['?'])} arquivo(s) não reconhecido(s)")
    for t in OBRIGATORIOS:
        n = len(por_tipo.get(t, []))
        if n == 0:
            erros.append(f"faltou a {TIPOS[t]}")
        elif n > 1:
            erros.append(f"{n} arquivos são {TIPOS[t]} (precisa ser um só)")
    if len(por_tipo.get("memoria", [])) > 1:
        erros.append("mais de um arquivo de memória")
    if erros:
        raise Parar("os arquivos arrastados não servem: " + "; ".join(erros) + ".\n  " + "\n  ".join(descr)
                    + "\nArraste juntos: a exportação do e-SUS Sinan, a exportação do GAL e a planilha do BI baixada do Google.")
    return {t: v[0] for t, v in por_tipo.items()}, descr


def conferir_cabecalho(bi: Path, L) -> None:
    """Stops, saying WHERE, when row 1 of "DADOS BI" is not the known header (the generator only says how many positions
    differ). Reads row 1 only. A found label is shown only when the row is clearly a header (at most 5 positions differ)."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(bi, read_only=True, data_only=True)
    linha = next(wb["DADOS BI"].iter_rows(min_row=1, max_row=1, values_only=True), ())
    wb.close()
    n = len(L.COLUNAS_BI)
    cab = [(" ".join(str(c).split()) if c is not None and str(c).strip() else None) for c in linha[:n]]
    cab += [None] * (n - len(cab))
    dif = [i for i in range(n) if cab[i] != L.COLUNAS_BI[i]]
    if not dif:
        return
    if len(dif) > 5:
        raise Parar(f"a primeira linha da aba 'DADOS BI' não é o cabeçalho de sempre: {len(dif)} das {n} colunas não batem. Parece que uma coluna "
                    "foi inserida, removida ou mudada de lugar, ou que a primeira linha não é o cabeçalho. Confira a planilha do Google e baixe de novo. Nada foi feito.")
    partes = [f"coluna {get_column_letter(i + 1)}: devia ser \"{L.COLUNAS_BI[i]}\" e está " + ("vazia" if cab[i] is None else f"\"{cab[i]}\"") for i in dif]
    raise Parar(f"o cabeçalho da aba 'DADOS BI' mudou em {len(dif)} coluna(s):\n  " + "\n  ".join(partes)
                + "\nCorrija o nome na primeira linha da planilha do Google, baixe de novo e arraste outra vez. Nada foi feito.")


# --------------------------------------------------------------------------------------------- working folder and runs
def pasta_de_trabalho(opcao: str | None) -> tuple[Path, str]:
    if opcao:
        return Path(opcao), "indicada na linha de comando"
    cfg = RAIZ / "pasta_de_trabalho.txt"
    if cfg.is_file():
        linhas = [ln.strip().strip('"') for ln in cfg.read_text(encoding="utf-8-sig").splitlines() if ln.strip() and not ln.lstrip().startswith("#")]
        if linhas:
            p = Path(linhas[0])
            if not p.is_dir():
                raise Parar("a pasta escrita em pasta_de_trabalho.txt não existe ou não está acessível agora "
                            "(se é uma pasta do Google Drive, confira se o Drive está aberto no computador). Nada foi feito.")
            return p, "configurada em pasta_de_trabalho.txt"
    return Path.home() / "BI_mpox", "padrão"


def rodadas_prontas(rodadas: Path) -> list[str]:
    """Names of the finished runs (folder with its own memory file), oldest first."""
    if not rodadas.is_dir():
        return []
    return sorted(d.name for d in rodadas.iterdir() if d.is_dir() and re.fullmatch(r"\d{4}-\d{2}-\d{2}[a-z]?", d.name)
                  and (d / f"espelho_{d.name}.json").is_file())


RESPOSTAS: list[str] = []                                        # --respostas, tests only


def perguntar(texto: str) -> bool:
    while True:
        if RESPOSTAS:
            r = RESPOSTAS.pop(0).strip().upper()
            print(f"{texto} (S/N): {r}   [resposta dada na linha de comando]")
        else:
            try:
                r = input(texto + " (S/N): ").strip().upper()
            except EOFError:
                raise Parar("não houve resposta à pergunta. Nada foi feito.")
        if r in ("S", "SIM"):
            return True
        if r in ("N", "NAO", "NÃO"):
            return False


def escolher_rodada(rodadas: Path, hoje: str, memoria_arrastada: Path | None) -> tuple[str, Path | None, str]:
    """(name of this run, memory file of the previous one or None, how the memory was found)."""
    prontas = rodadas_prontas(rodadas)
    futuras = [r for r in prontas if r[:10] > hoje]
    if futuras:
        raise Parar(f"a pasta de trabalho tem rodada com data depois de hoje ({futuras[-1]}). Confira a data do computador. Nada foi feito.")
    de_hoje = [r for r in prontas if r[:10] == hoje]
    antes = [r for r in prontas if r[:10] < hoje]
    if not de_hoje:
        nome, base = hoje, antes
    else:
        print(f"Já existe rodada de hoje nesta máquina ({de_hoje[-1]}).")
        if perguntar("A planilha dessa rodada já foi colada na planilha do Google?"):
            letras = "bcdefghijklmnopqrstuvwxyz"
            usadas = {r[10:] for r in de_hoje}
            livre = next((c for c in letras if c not in usadas), None)
            if livre is None:
                raise Parar("rodadas demais no mesmo dia.")
            nome, base = hoje + livre, prontas
        else:
            nome = de_hoje[-1]
            base = [r for r in prontas if r < nome]
            print(f"A rodada {nome} será refeita (as saídas anteriores dela são substituídas).")
    if memoria_arrastada is not None:
        return nome, memoria_arrastada, "arquivo de memória arrastado"
    if base:
        return nome, rodadas / base[-1] / f"espelho_{base[-1]}.json", f"achada na pasta de trabalho (rodada {base[-1]})"
    print("Não achei a memória de nenhuma rodada anterior nesta máquina.")
    if not perguntar("É a primeira vez que o gerador roda para esta planilha?"):
        raise Parar("sem a memória da rodada anterior o gerador não sabe o que mudou no e-SUS. Arraste junto o arquivo espelho_<data>.json "
                    "da última rodada (fica na pasta da rodada, na máquina em que ela foi feita) ou rode na máquina de sempre. Nada foi feito.")
    return nome, None, "nenhuma (primeira rodada)"


# --------------------------------------------------------------------------------------------- self-check A1-A5
def autoconferir(bi_entrada: Path, completa: Path, integra: Path, resumo: dict, ano: int, GB, L, fim: int | None = None) -> list[tuple[str, bool, str]]:
    """Checks the output against the input, independently of the generator's own counts. [(check, passed, counts)].
    0.1.5: the rows followed are those notified from `ano` to `fim` (the year of the run); without `fim`, one year."""
    fim = ano if fim is None else fim
    per = str(ano) if fim == ano else f"{ano} a {fim}"
    import openpyxl
    import pandas as pd
    n = len(L.COLUNAS_BI)
    ent = openpyxl.load_workbook(bi_entrada, data_only=True)["DADOS BI"]
    sai = openpyxl.load_workbook(completa, data_only=True)["DADOS BI"]
    itg = openpyxl.load_workbook(integra, data_only=True)["DADOS BI"]

    def ultima(ws) -> int:
        for r in range(ws.max_row, 1, -1):
            if any(ws.cell(r, j).value not in (None, "") for j in range(1, n + 1)):
                return r
        return 1

    def do_ano(ws, r) -> bool:
        d = GB.data_de(ws.cell(r, ix[L.COL_DT_NOT]).value)
        return (not pd.isna(d)) and ano <= d.year <= fim

    ix = {c: i + 1 for i, c in enumerate(L.COLUNAS_BI)}
    u_ent, u_sai = ultima(ent), ultima(sai)
    novas = int(resumo["linhas_do_ano"]["novas"])
    compl = int(resumo["linhas_do_ano"].get("sem_data_completadas", 0))   # 0.1.2: rows whose empty notification date was filled
    ano_ent = sum(do_ano(ent, r) for r in range(2, u_ent + 1))
    ano_sai = sum(do_ano(sai, r) for r in range(2, u_sai + 1))
    viraram = sum((not do_ano(ent, r)) and do_ano(sai, r) and ent.cell(r, ix[L.COL_DT_NOT]).value in (None, "") for r in range(2, u_ent + 1))
    out = [("A1 linhas antes + novas = depois", u_sai == u_ent + novas and viraram == compl
            and ano_sai == ano_ent + compl + novas == int(resumo["linhas_do_ano"]["depois"]),
            f"linhas {u_ent - 1} + {novas} novas → {u_sai - 1}; do ano {ano_ent} + {compl} com a data completada + {novas} novas → {ano_sai}")]
    fora_dif = ano_dif = num_dif = 0
    for r in range(2, u_ent + 1):
        dif = sum(sai.cell(r, j).value != ent.cell(r, j).value for j in range(1, n + 1))
        if sai.cell(r, 1).value != ent.cell(r, 1).value:
            num_dif += 1
        if do_ano(ent, r) or (do_ano(sai, r) and ent.cell(r, ix[L.COL_DT_NOT]).value in (None, "")):
            ano_dif += dif
        else:
            fora_dif += dif
    out.append((f"A2 nenhuma célula alterada em linha fora de {per}", fora_dif == 0, f"{fora_dif} célula(s) alterada(s)"))
    out.append(("A3 número de notificação igual nas linhas antigas", num_dif == 0, f"{num_dif} linha(s) com número diferente"))
    esperado = (int(resumo["situacoes"]["CLASSIF_ATUALIZADA"]) + int(resumo["situacoes"]["ESUS_MUDOU"])
                + int(resumo["situacoes"].get("DATA_PREENCHIDA", 0)))
    out.append((f"A4 células alteradas nas linhas antigas de {per} = atualizações do resumo", ano_dif == esperado,
                f"{ano_dif} alterada(s), {esperado} no resumo"))
    cols = [ix[c] for c in GB.COLUNAS_INTEGRA]
    dif6 = sum(itg.cell(r, k).value != sai.cell(r, j).value for r in range(1, u_sai + 1) for k, j in enumerate(cols, 1))
    out.append(("A5 planilha de 6 colunas igual às mesmas colunas da completa", dif6 == 0 and ultima(itg) == u_sai,
                f"{dif6} célula(s) diferente(s); {ultima(itg) - 1} × {u_sai - 1} linhas"))
    # A6 (0.1.4): the dates of the new rows carry the date format of the column, as the summary says
    fm = resumo.get("datas_formato") or {}
    fora_fmt = sum(sai.cell(r, ix[c]).value is not None and sai.cell(r, ix[c]).number_format != fm[c]["formato_escrito"]
                   for r in range(u_ent + 1, u_sai + 1) for c in L.DATAS if c in fm)
    out.append(("A6 datas das linhas novas no formato de data da coluna", bool(fm) and fora_fmt == 0,
                f"{fora_fmt} célula(s) com outro formato"))
    return out


# --------------------------------------------------------------------------------------------- main
def versoes() -> str:
    import numpy
    import openpyxl
    import pandas
    return (f"Python {platform.python_version()}, pandas {pandas.__version__}, numpy {numpy.__version__}, openpyxl {openpyxl.__version__}, "
            f"{platform.system()} {platform.release()}")


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        with contextlib.suppress(Exception):
            s.reconfigure(encoding="utf-8", errors="replace")
    warnings.simplefilter("ignore")
    ap = argparse.ArgumentParser(add_help=False)
    ap.add_argument("arquivos", nargs="*")
    ap.add_argument("--pasta")
    ap.add_argument("--data")
    ap.add_argument("--nao-abrir", action="store_true")
    ap.add_argument("--respostas")
    a = ap.parse_args(argv)
    RESPOSTAS[:] = [x for x in (a.respostas or "").split(",") if x.strip()]
    print(f"{NOME} — versão {VERSAO}")
    print()
    if not a.arquivos:
        print("Como usar: selecione os três arquivos do dia (a exportação do e-SUS Sinan, a exportação do GAL e a planilha do BI")
        print("baixada do Google) e arraste os três juntos sobre gerar_bi_mpox.bat. A ordem e os nomes não importam.")
        print("O passo a passo está em LEIA-ME.txt.")
        return 2

    reg: list[str] = [f"{NOME} — versão {VERSAO}", f"início: {dt.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"]
    destino: Path | None = None
    nome = "sem_rodada"
    t0 = time.time()
    rc = 1

    def gravar_registro():
        """In the folder of the run when it succeeded; next to the runs, marked, when it did not."""
        if destino is None:
            return
        with contextlib.suppress(Exception):
            alvo = destino / f"registro_{nome}.txt" if rc == 0 else destino.parent / f"registro_{nome}_NAO_GEROU.txt"
            alvo.parent.mkdir(parents=True, exist_ok=True)
            alvo.write_text("\n".join(reg) + "\n", encoding="utf-8")

    def descartar_parcial():
        """What a failed run wrote never stays under a usable name."""
        if destino is None:
            return
        parcial, ruim = destino.parent / f"{nome}.parcial", destino.parent / f"{PREFIXO_RUIM}{nome}"
        with contextlib.suppress(Exception):
            if parcial.is_dir():
                if ruim.is_dir():
                    shutil.rmtree(ruim)
                parcial.rename(ruim)

    try:
        GB, L, dc = _modulos()
        reg.append(versoes())
        if a.data and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", a.data):
            raise Parar("--data precisa ser AAAA-MM-DD.")
        hoje = a.data or dt.date.today().isoformat()
        tipos, descr = separar([Path(p) for p in a.arquivos], dc)
        print("Arquivos reconhecidos pelo conteúdo:")
        for t in (*OBRIGATORIOS, "memoria"):
            if t in tipos:
                print(f"  {TIPOS[t]}: {tipos[t].name}")
        reg += ["arquivos:"] + ["  " + d for d in descr]
        conferir_cabecalho(tipos["bi"], L)
        trabalho, como = pasta_de_trabalho(a.pasta)
        rodadas = trabalho / "rodadas"
        rodadas.mkdir(parents=True, exist_ok=True)
        nome, memoria, achada = escolher_rodada(rodadas, hoje, tipos.get("memoria"))
        destino = rodadas / nome
        reg += [f"pasta de trabalho: {como}", f"rodada: {nome}", f"memória da rodada anterior: {achada}"]
        print(f"Rodada: {nome}")
        print(f"Memória da rodada anterior: {achada}")
        print()
        print("Gerando as planilhas (pode levar alguns minutos)...")
        parcial = rodadas / f"{nome}.parcial"                    # the run is written apart and only moved in after the checks
        if parcial.is_dir():
            shutil.rmtree(parcial)
        args = ["--rodada", nome, "--esus", str(tipos["esus"]), "--gal", str(tipos["gal"]), "--bi", str(tipos["bi"]),
                "--saida", str(parcial), "--pacote", str(PACOTE)]
        if memoria is not None:
            args += ["--anterior", str(memoria)]
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                GB.main(args)
        except SystemExit as e:
            msg = str(e.code) if isinstance(e.code, str) else f"o gerador parou (código {e.code})."
            raise Parar(msg.removeprefix("PAROU: "))
        saida_gerador = buf.getvalue()
        resumo = json.loads(saida_gerador[saida_gerador.index("{"):saida_gerador.rindex("}") + 1])
        reg += ["resumo do gerador (só contagens):", json.dumps(resumo, ensure_ascii=False, indent=1)]

        completa, integra = parcial / f"BI_mpox_completa_{nome}.xlsx", parcial / f"BI_mpox_integra_{nome}.xlsx"
        ano_fim = int(resumo.get("ano_fim", resumo["ano"]))
        per = str(resumo["ano"]) if ano_fim == int(resumo["ano"]) else f"{resumo['ano']} a {ano_fim}"
        conf = autoconferir(tipos["bi"], completa, integra, resumo, int(resumo["ano"]), GB, L, ano_fim)
        reg.append("conferências:")
        print()
        print("Conferências da saída contra a planilha de entrada:")
        for titulo, ok, contas in conf:
            linha = f"  {'OK      ' if ok else 'REPROVOU'} {titulo} ({contas})"
            reg.append(linha)
            print(linha)
        if not all(ok for _, ok, _ in conf):
            raise Parar(f"uma conferência reprovou. O que esta rodada gravou ficou na pasta {PREFIXO_RUIM}{nome} e NÃO deve ser usado. "
                        f"Envie o arquivo registro_{nome}_NAO_GEROU.txt {QUEM} (ele só tem contagens).")
        destino.mkdir(parents=True, exist_ok=True)
        for f in sorted(parcial.iterdir()):
            os.replace(f, destino / f.name)
        parcial.rmdir()
        for resto in (rodadas / f"{PREFIXO_RUIM}{nome}", rodadas / f"registro_{nome}_NAO_GEROU.txt"):   # of a failed attempt of this same run
            with contextlib.suppress(Exception):
                shutil.rmtree(resto) if resto.is_dir() else resto.unlink()

        sit = resumo["situacoes"]
        print()
        compl = resumo["linhas_do_ano"].get("sem_data_completadas", 0)
        print(f"Linhas de {per} na planilha: {resumo['linhas_do_ano']['antes']} antes, "
              + (f"{compl} sem Data de notificação completadas, " if compl else "")
              + f"{resumo['linhas_do_ano']['novas']} novas, {resumo['linhas_do_ano']['depois']} depois.")
        print("O que conferir, por cor (detalhe em CONFERIR_" + nome + ".txt):")
        for s in GB.ORDEM_SIT:
            if sit.get(s):
                print(f"  {GB.SIT[s][1]:<11} {sit[s]:>4}  {GB.SIT[s][3].split(':')[0].split('.')[0]}")
        if resumo.get("gal_detectavel_sem_ficha"):
            print(f"  GAL: {resumo['gal_detectavel_sem_ficha']} pessoa(s) com mpox Detectável sem ficha no e-SUS (lista no fim do txt).")
        if resumo.get("linhas_sem_data_nao_completadas"):
            print(f"  {resumo['linhas_sem_data_nao_completadas']} linha(s) sem Data de notificação que o programa não conseguiu completar "
                  "(lista no fim do txt): preencher à mão.")
        ds = resumo.get("data_sintomas") or {}                  # 0.1.3: symptom dates filled from the e-SUS, and rows still without one
        if ds.get("preenchidas_pelo_esus"):
            print(f"  {ds['preenchidas_pelo_esus']} Data Sintomas em branco preenchida(s) pela data do e-SUS (bege).")
        if ds.get("em_branco"):
            print(f"  {ds['em_branco']} linha(s) de {per} sem Data Sintomas, das quais {ds.get('em_branco_confirmadas', 0)} confirmada(s) "
                  "(marrom; lista no txt): conferir a ficha e preencher à mão.")
        if resumo.get("nao_entraram_por_segunda_ficha"):
            print(f"  {resumo['nao_entraram_por_segunda_ficha']} notificação(ões) não entraram por serem segunda ficha da mesma pessoa.")
        print()
        print(f"Saídas em: {destino}")
        print(f"  BI_mpox_completa_{nome}.xlsx   BI_mpox_integra_{nome}.xlsx   CONFERIR_{nome}.txt")
        print("ATENÇÃO: os arquivos desta pasta têm número de notificação e de requisição. Uso interno da equipe.")
        reg.append("RESULTADO: OK")
        print()
        print("RESULTADO: OK")
        rc = 0
        if not a.nao_abrir and hasattr(os, "startfile"):
            with contextlib.suppress(Exception):
                os.startfile(str(destino))  # noqa: S606
    except Parar as e:
        msg = str(e)
        limpa = msg
        for p in a.arquivos:                                    # the registro never carries a file name
            limpa = limpa.replace(Path(p).name, "<arquivo>")
        reg.append("PAROU: " + limpa)
        print()
        print("PAROU: " + msg)
        print("RESULTADO: NÃO GEROU")
        reg.append("RESULTADO: NÃO GEROU")
    except BaseException as e:  # noqa: BLE001 — the message of an unexpected error may carry a value: type and place only
        onde = [f"{Path(f.filename).name}:{f.lineno} ({f.name})" for f in traceback.extract_tb(e.__traceback__)]
        linha = f"ERRO: {type(e).__name__} em {' > '.join(onde[-5:])}. Mensagem omitida (pode conter valor de um registro)."
        reg.append(linha)
        reg.append("RESULTADO: NÃO GEROU")
        print()
        print(linha)
        print(f"RESULTADO: NÃO GEROU. Nada desta rodada deve ser usado. Envie esta linha {QUEM}.")
    reg.append(f"duração: {time.time() - t0:.0f} s")
    if rc != 0:
        descartar_parcial()
    gravar_registro()
    return rc


if __name__ == "__main__":
    sys.exit(main())
