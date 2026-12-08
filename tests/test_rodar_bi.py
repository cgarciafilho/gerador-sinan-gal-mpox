"""rodar_bi.py (launcher of the Windows package) on the INVENTED scenario of test_gerar_bi.py. Criterion W1-W8, the part that can
be checked on Linux. Nothing real is read.

    python -m pytest tests/test_rodar_bi.py -q
"""
from __future__ import annotations

import builtins
import datetime as dt
import contextlib
import io
import json
import shutil
import sys
from pathlib import Path

import openpyxl
import pytest

HERE = Path(__file__).resolve().parent
APP = HERE.parent / "app"
for p in (str(APP), str(APP / "nucleo" / "gerador"), str(HERE)):
    if p not in sys.path:
        sys.path.insert(0, p)
import gerar_bi as GB  # noqa: E402
import rodar_bi as RB  # noqa: E402
import test_gerar_bi as TG  # noqa: E402

D1, D2 = "2026-11-12", "2026-11-13"


def rodar(args: list[str], respostas: list[str] | None = None, monkeypatch=None) -> tuple[int, str]:
    fila = list(respostas or [])

    def falso_input(prompt=""):
        print(prompt, end="")
        if not fila:
            raise EOFError
        return fila.pop(0)

    buf = io.StringIO()
    velho = builtins.input
    builtins.input = falso_input
    try:
        with contextlib.redirect_stdout(buf):
            rc = RB.main([*args, "--nao-abrir"])
    finally:
        builtins.input = velho
    return rc, buf.getvalue()


def resumo_do_registro(p: Path) -> dict:
    t = p.read_text(encoding="utf-8")
    return json.loads(t[t.index("{"):t.rindex("}") + 1])


def txt_sem_hora(p: Path) -> list[str]:
    return [ln for ln in p.read_text(encoding="utf-8").splitlines() if "gerado em" not in ln]


@pytest.fixture(scope="module")
def cen(tmp_path_factory):
    return TG.montar_cenario(tmp_path_factory.mktemp("programa_bi"))


@pytest.fixture(scope="module")
def ref(cen):
    """The generator called directly: day 1 (first run) and day 2 (with the mirror of day 1)."""
    s1, s2 = cen["tmp"] / "ref1", cen["tmp"] / "ref2"
    r1 = TG._rodar(["--rodada", D1, "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]), "--saida", str(s1)])
    r2 = TG._rodar(["--rodada", D2, "--esus", str(cen["esus2"]), "--gal", str(cen["gal"]), "--bi", str(s1 / f"BI_mpox_completa_{D1}.xlsx"),
                    "--saida", str(s2), "--anterior", str(s1 / f"espelho_{D1}.json")])
    return dict(s1=s1, s2=s2, r1=r1, r2=r2)


@pytest.fixture(scope="module")
def dia1(cen, ref):
    trab = cen["tmp"] / "trabalho"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", D1], ["S"])
    return dict(trab=trab, rc=rc, out=out, pasta=trab / "rodadas" / D1)


def igual_a_referencia(pasta: Path, nome: str, sref: Path, rref: dict, nome_ref: str | None = None):
    nome_ref = nome_ref or nome
    for k in ("completa", "integra"):
        assert TG._celulas(pasta / f"BI_mpox_{k}_{nome}.xlsx") == TG._celulas(sref / f"BI_mpox_{k}_{nome_ref}.xlsx"), k
    a, b = txt_sem_hora(pasta / f"CONFERIR_{nome}.txt"), txt_sem_hora(sref / f"CONFERIR_{nome_ref}.txt")
    assert [ln.replace(nome, "R") for ln in a] == [ln.replace(nome_ref, "R") for ln in b]
    r = resumo_do_registro(pasta / f"registro_{nome}.txt")
    assert {k: v for k, v in r.items() if k != "rodada"} == {k: v for k, v in rref.items() if k != "rodada"}


def test_w2_primeira_rodada_igual_ao_gerador(dia1, ref):
    assert dia1["rc"] == 0 and "RESULTADO: OK" in dia1["out"] and "primeira vez" in dia1["out"]
    igual_a_referencia(dia1["pasta"], D1, ref["s1"], ref["r1"])
    assert sorted(f.name for f in dia1["pasta"].iterdir()) == sorted(
        [f"BI_mpox_completa_{D1}.xlsx", f"BI_mpox_integra_{D1}.xlsx", f"CONFERIR_{D1}.txt", f"bi_mpox_{D1}.zip", f"espelho_{D1}.json", f"registro_{D1}.txt"])
    assert not list((dia1["trab"] / "rodadas").glob("*.parcial")) and not list((dia1["trab"] / "rodadas").glob("NAO_USAR*"))
    assert all(f"OK       A{i}" in dia1["out"] for i in range(1, 6))


def test_w3_ordem_e_nomes_nao_importam(cen, ref):
    odd = cen["tmp"] / "nomes estranhos"
    odd.mkdir()
    e, g, b = odd / "relatório (1).xlsx", odd / "baixado hoje (2).csv", odd / "planilha do BI (1).xlsx"
    shutil.copy(cen["esus1"], e), shutil.copy(cen["gal"], g), shutil.copy(cen["bi"], b)
    for k, ordem in enumerate(([b, g, e], [g, e, b], [e, b, g])):
        trab = cen["tmp"] / f"trab_ordem{k}"
        rc, out = rodar([*map(str, ordem), "--pasta", str(trab), "--data", D1], ["S"])
        assert rc == 0, out
        igual_a_referencia(trab / "rodadas" / D1, D1, ref["s1"], ref["r1"])


def test_w3_esus_em_csv_e_reconhecido(cen, ref):
    csv1 = TG._xlsx_para_csv(cen["esus1"], cen["tmp"] / "esus_w3.csv")
    trab = cen["tmp"] / "trab_csv"
    rc, out = rodar([str(cen["bi"]), str(csv1), str(cen["gal"]), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 0, out
    igual_a_referencia(trab / "rodadas" / D1, D1, ref["s1"], ref["r1"])


@pytest.mark.parametrize("quais, trecho", [
    (["esus1", "gal"], "faltou a planilha do BI"),
    (["esus1", "esus2", "gal", "bi"], "2 arquivos são exportação do e-SUS"),
    (["esus1", "gal", "bi", "estranho"], "1 arquivo(s) não reconhecido(s)"),
    (["gal", "bi"], "faltou a exportação do e-SUS"),
])
def test_w3_conjunto_errado_para_sem_saida(cen, quais, trecho):
    estranho = cen["tmp"] / "estranho.xlsx"
    if not estranho.exists():
        wb = openpyxl.Workbook()
        wb.active.append(["coluna a", "coluna b"])
        wb.active.append([1, 2])
        wb.save(estranho)
    arqs = [str(estranho if q == "estranho" else cen[q]) for q in quais]
    trab = cen["tmp"] / ("trab_errado_" + "_".join(quais))
    rc, out = rodar([*arqs, "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 1 and trecho in out and "RESULTADO: NÃO GEROU" in out
    assert not trab.exists() or not any(trab.rglob("*.*"))


def test_w4_segunda_rodada_acha_a_memoria(cen, dia1, ref):
    rc, out = rodar([str(cen["esus2"]), str(cen["gal"]), str(dia1["pasta"] / f"BI_mpox_completa_{D1}.xlsx"),
                     "--pasta", str(dia1["trab"]), "--data", D2])
    assert rc == 0 and f"achada na pasta de trabalho (rodada {D1})" in out, out
    igual_a_referencia(dia1["trab"] / "rodadas" / D2, D2, ref["s2"], ref["r2"])
    assert RB.GERADOR not in dia1["trab"].parents and RB.HERE not in dia1["trab"].parents      # memory outside the program folder


def test_w4_memoria_arrastada_em_pasta_vazia(cen, dia1, ref):
    trab = cen["tmp"] / "trab_outra_maquina"
    mem = cen["tmp"] / "espelho_levado.json"
    shutil.copy(dia1["pasta"] / f"espelho_{D1}.json", mem)
    rc, out = rodar([str(mem), str(cen["esus2"]), str(cen["gal"]), str(dia1["pasta"] / f"BI_mpox_completa_{D1}.xlsx"),
                     "--pasta", str(trab), "--data", D2])
    assert rc == 0 and "arquivo de memória arrastado" in out, out
    igual_a_referencia(trab / "rodadas" / D2, D2, ref["s2"], ref["r2"])


def test_w4_sem_memoria_e_nao_e_a_primeira_vez_para(cen):
    trab = cen["tmp"] / "trab_sem_memoria"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", D1], ["N"])
    assert rc == 1 and "sem a memória da rodada anterior" in out
    assert RB.rodadas_prontas(trab / "rodadas") == [] and not any((trab / "rodadas").glob("*/BI_*"))


def test_w4_mesma_data_colada_vira_letra_nao_colada_refaz(cen, ref):
    trab = cen["tmp"] / "trab_mesmo_dia"
    base = [str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", D1]
    assert rodar(base, ["S"])[0] == 0
    primeiro = (trab / "rodadas" / D1 / f"registro_{D1}.txt").stat().st_mtime_ns
    rc, out = rodar(base, ["N", "S"])                           # not pasted: the run of the day is redone, as a first run again
    assert rc == 0 and "será refeita" in out and RB.rodadas_prontas(trab / "rodadas") == [D1]
    assert (trab / "rodadas" / D1 / f"registro_{D1}.txt").stat().st_mtime_ns > primeiro
    igual_a_referencia(trab / "rodadas" / D1, D1, ref["s1"], ref["r1"])
    rc, out = rodar([str(cen["esus2"]), str(cen["gal"]), str(trab / "rodadas" / D1 / f"BI_mpox_completa_{D1}.xlsx"),
                     "--pasta", str(trab), "--data", D1], ["S"])  # pasted: a new run with a letter, memory = the run of today
    assert rc == 0 and RB.rodadas_prontas(trab / "rodadas") == [D1, D1 + "b"], out
    igual_a_referencia(trab / "rodadas" / (D1 + "b"), D1 + "b", ref["s2"], ref["r2"], D2)


def test_w5_autoconferencia_reprova_saida_adulterada(cen, ref):
    import bi_layout as L
    tmp = cen["tmp"] / "adulterada"
    tmp.mkdir()
    comp, itg = ref["s1"] / f"BI_mpox_completa_{D1}.xlsx", ref["s1"] / f"BI_mpox_integra_{D1}.xlsx"
    assert all(ok for _, ok, _ in RB.autoconferir(cen["bi"], comp, itg, ref["r1"], 2026, GB, L))
    ix = cen["ix"]
    ent = openpyxl.load_workbook(cen["bi"])["DADOS BI"]
    fora = next(r for r in range(2, cen["ultima"]) if ent.cell(r, ix[L.COL_DT_NOT]).value.year != 2026)
    dentro = cen["L"][94]

    def adulterar(nome, f, origem=comp):
        wb = openpyxl.load_workbook(origem)
        f(wb["DADOS BI"])
        wb.save(tmp / nome)
        return tmp / nome

    def reprovadas(completa=comp, integra=itg):
        return {t[:2] for t, ok, _ in RB.autoconferir(cen["bi"], completa, integra, ref["r1"], 2026, GB, L) if not ok}

    assert reprovadas(adulterar("a2.xlsx", lambda ws: ws.cell(fora, ix[L.COL_SEXO], "Outro"))) == {"A2", "A5"}
    assert reprovadas(adulterar("a3.xlsx", lambda ws: ws.cell(fora, 1, 999))) == {"A2", "A3", "A5"} - {"A5"}
    assert reprovadas(adulterar("a4.xlsx", lambda ws: ws.cell(dentro, ix[L.COL_HIV], "Outro"))) == {"A4"}
    assert reprovadas(adulterar("a1.xlsx", lambda ws: ws.delete_rows(cen["ultima"] + 11))) == {"A1", "A5"}
    assert reprovadas(integra=adulterar("a5.xlsx", lambda ws: ws.cell(dentro, 3, 199), itg)) == {"A5"}


def test_w5_rodada_reprovada_nao_deixa_saida_utilizavel(cen, monkeypatch):
    trab = cen["tmp"] / "trab_reprovada"
    monkeypatch.setattr(RB, "autoconferir", lambda *a, **k: [("A1 plantada", False, "teste")])
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 1 and "uma conferência reprovou" in out and "RESULTADO: NÃO GEROU" in out
    assert RB.rodadas_prontas(trab / "rodadas") == [] and not (trab / "rodadas" / D1).exists()
    assert (trab / "rodadas" / f"NAO_USAR_{D1}").is_dir() and (trab / "rodadas" / f"registro_{D1}_NAO_GEROU.txt").is_file()
    monkeypatch.undo()
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 0 and not list((trab / "rodadas").glob("NAO_USAR*")) and not list((trab / "rodadas").glob("*NAO_GEROU*"))


def test_w6_registro_e_tela_sem_valor_de_registro(cen, dia1):
    reg = (dia1["pasta"] / f"registro_{D1}.txt").read_text(encoding="utf-8")
    proibidos = {str(g["num"]) for g in cen["reg"].values()} | {str(p) for p in cen["v"]["plantados"]}
    proibidos |= {TG.cpf_valido(1000 + i) for i in cen["reg"]} | {TG.REQ_SEM_FICHA, "262399999999", "INVENTADA", "2600000", "11/11/2026"}
    proibidos |= {cen["esus1"].name, cen["gal"].name, cen["bi"].name}
    for p in proibidos:
        assert p.upper() not in reg.upper(), p
    tela = dia1["out"]
    for p in proibidos - {cen["esus1"].name, cen["gal"].name, cen["bi"].name}:      # the screen shows the file names, nothing else
        assert p.upper() not in tela.upper(), p
    assert "RESULTADO: OK" in reg and "OK       A1" in reg and f"versão {RB.VERSAO}" in reg


# ---------------------------------------------------------------- 2026-11-15, v0.1.1: the real sheet came with cell A1 empty
def _bi_com_cabecalho(cen, nome, f):
    wb = openpyxl.load_workbook(cen["bi"])
    f(wb["DADOS BI"])
    wb.save(cen["tmp"] / nome)
    return cen["tmp"] / nome


def test_cabecalho_com_celula_vazia_diz_a_coluna_e_o_nome(cen):
    bi = _bi_com_cabecalho(cen, "bi_a1_vazia.xlsx", lambda ws: setattr(ws.cell(1, 1), "value", None))   # ws.cell(r, c, None) does not clear
    trab = cen["tmp"] / "trab_a1"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 1 and 'coluna A: devia ser "Notificação" e está vazia' in out and "mudou em 1 coluna(s)" in out, out
    assert not trab.exists() or not any(trab.rglob("*.*"))


def test_cabecalho_renomeado_diz_o_nome_encontrado(cen):
    bi = _bi_com_cabecalho(cen, "bi_renomeada.xlsx", lambda ws: ws.cell(1, 7, "Sexo biológico"))
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(cen["tmp"] / "trab_ren"), "--data", D1], ["S"])
    assert rc == 1 and 'coluna G: devia ser "Sexo" e está "Sexo biológico"' in out, out


def test_cabecalho_com_coluna_inserida_nao_mostra_conteudo(cen):
    bi = _bi_com_cabecalho(cen, "bi_inserida.xlsx", lambda ws: ws.insert_cols(3))
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(cen["tmp"] / "trab_ins"), "--data", D1], ["S"])
    assert rc == 1 and "não é o cabeçalho de sempre" in out and "devia ser" not in out, out


def test_cabecalho_com_linha_de_dado_no_lugar_nao_mostra_valor(cen):
    bi = _bi_com_cabecalho(cen, "bi_sem_cab.xlsx", lambda ws: ws.delete_rows(1))
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(cen["tmp"] / "trab_semcab"), "--data", D1], ["S"])
    assert rc == 1 and "não é o cabeçalho de sempre" in out
    for g in cen["reg"].values():
        assert str(g["num"]) not in out


# ---------------------------------------------------------------- 2026-12-03, v0.1.2: sheet rows without a notification date (V7)
def test_v7_linhas_sem_data_de_notificacao(cen):
    import bi_layout as L
    bi, alvos = TG._sem_data(cen, "launcher_sem_data", ["aberta", "fechada", "fora", "outro_ano"])
    sref = cen["tmp"] / "ref_sem_data"
    rref = TG._rodar(["--rodada", D1, "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(bi), "--saida", str(sref)])
    trab = cen["tmp"] / "trab_sem_data"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 0 and "RESULTADO: OK" in out and all(f"OK       A{i}" in out for i in range(1, 6))
    igual_a_referencia(trab / "rodadas" / D1, D1, sref, rref)
    assert "2 sem Data de notificação completadas" in out and "2 linha(s) sem Data de notificação que o programa não conseguiu completar" in out
    assert "bege" in out
    # the self-check still catches a date written by hand in a row that was out of the year, and a completed date removed
    comp, itg = sref / f"BI_mpox_completa_{D1}.xlsx", sref / f"BI_mpox_integra_{D1}.xlsx"
    ix = cen["ix"]

    def reprovadas(f):
        wb = openpyxl.load_workbook(comp)
        f(wb["DADOS BI"])
        wb.save(cen["tmp"] / "sem_data_adulterada.xlsx")
        return {t[:2] for t, ok, _ in RB.autoconferir(bi, cen["tmp"] / "sem_data_adulterada.xlsx", itg, rref, 2026, GB, L) if not ok}

    assert all(ok for _, ok, _ in RB.autoconferir(bi, comp, itg, rref, 2026, GB, L))
    assert {"A1"} <= reprovadas(lambda ws: ws.cell(alvos["outro_ano"], ix[L.COL_DT_NOT], dt.datetime(2026, 11, 1)))
    assert {"A1"} <= reprovadas(lambda ws: ws.cell(alvos["fechada"], ix[L.COL_DT_NOT]).__setattr__("value", None))


# ---------------------------------------------------------------- 2026-12-03, v0.1.3: sheet rows without a symptom date (S7)
def test_s7_linhas_sem_data_de_sintomas(cen):
    import bi_layout as L
    bi, esus, alvos = TG._sem_sintomas(cen, "launcher_sem_sintomas")
    sref = cen["tmp"] / "ref_sem_sintomas"
    rref = TG._rodar(["--rodada", D1, "--esus", str(esus), "--gal", str(cen["gal"]), "--bi", str(bi), "--saida", str(sref)])
    trab = cen["tmp"] / "trab_sem_sintomas"
    rc, out = rodar([str(esus), str(cen["gal"]), str(bi), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 0 and "RESULTADO: OK" in out and all(f"OK       A{i}" in out for i in range(1, 6))
    igual_a_referencia(trab / "rodadas" / D1, D1, sref, rref)
    assert "1 Data Sintomas em branco preenchida(s) pela data do e-SUS (bege)" in out
    assert "4 linha(s) de 2026 sem Data Sintomas, das quais 1 confirmada(s)" in out and "marrom" in out
    registro = (trab / "rodadas" / D1 / f"registro_{D1}.txt").read_text(encoding="utf-8")
    assert '"em_branco": 4' in registro and alvos["nova_num"] not in registro and alvos["nova_num"] not in out
    # the self-check still catches a symptom date written in a row of another year, and a filled one removed
    comp, itg = sref / f"BI_mpox_completa_{D1}.xlsx", sref / f"BI_mpox_integra_{D1}.xlsx"
    ix = cen["ix"]

    def reprovadas(f):
        wb = openpyxl.load_workbook(comp)
        f(wb["DADOS BI"])
        wb.save(cen["tmp"] / "sem_sintomas_adulterada.xlsx")
        return {t[:2] for t, ok, _ in RB.autoconferir(bi, cen["tmp"] / "sem_sintomas_adulterada.xlsx", itg, rref, 2026, GB, L) if not ok}

    assert all(ok for _, ok, _ in RB.autoconferir(bi, comp, itg, rref, 2026, GB, L))
    assert {"A2"} <= reprovadas(lambda ws: ws.cell(alvos["e"], ix[L.COL_DT_SIN], dt.datetime(2026, 11, 1)))
    assert {"A4"} <= reprovadas(lambda ws: ws.cell(alvos["a"], ix[L.COL_DT_SIN]).__setattr__("value", None))


# ---------------------------------------------------------------- 2026-12-03, v0.1.4: format of the dates written (F7)
def test_f7_formato_das_datas_das_linhas_novas(cen):
    import bi_layout as L
    bi = TG._formatos(cen, "launcher_formato", "t")
    sref = cen["tmp"] / "ref_formato"
    rref = TG._rodar(["--rodada", D1, "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(bi), "--saida", str(sref)])
    trab = cen["tmp"] / "trab_formato"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(bi), "--pasta", str(trab), "--data", D1], ["S"])
    assert rc == 0 and "RESULTADO: OK" in out and all(f"OK       A{i}" in out for i in range(1, 7))
    igual_a_referencia(trab / "rodadas" / D1, D1, sref, rref)          # value, colour and number format of every cell
    comp, itg = sref / f"BI_mpox_completa_{D1}.xlsx", sref / f"BI_mpox_integra_{D1}.xlsx"
    assert all(ok for _, ok, _ in RB.autoconferir(bi, comp, itg, rref, 2026, GB, L))
    wb = openpyxl.load_workbook(comp)                                   # the self-check catches a new row with another date format
    wb["DADOS BI"].cell(cen["ultima"] + 3, cen["ix"][L.COL_DT_NOT]).number_format = "yyyy-mm-dd h:mm:ss"
    wb.save(cen["tmp"] / "formato_adulterada.xlsx")
    assert {t[:2] for t, ok, _ in RB.autoconferir(bi, cen["tmp"] / "formato_adulterada.xlsx", itg, rref, 2026, GB, L) if not ok} == {"A6"}


# ---------------------------------------------------------------- 2026-12-08, v0.1.5: rows from 2026 to the year of the run (Y7)
def test_y7_rodada_de_2027(cen):
    """Criterion written before the code (2026-12-08, "Programa do BI, versão 0.1.5", Y7)."""
    import bi_layout as L
    tmp, ix = cen["tmp"], cen["ix"]
    c27 = TG.montar_2027(cen, "w27")
    R27, R27B = TG.R27, TG.R27B
    sref = tmp / "ref27"
    rref = TG._rodar_com(GB, ["--rodada", R27, "--esus", c27["esus_a"], "--gal", cen["gal"], "--bi", c27["bi"], "--anterior", c27["memoria"], "--saida", sref])
    trab = tmp / "trab_2027"
    rc, out = rodar([str(c27["esus_a"]), str(cen["gal"]), str(c27["bi"]), str(c27["memoria"]), "--pasta", str(trab), "--data", R27])
    assert rc == 0 and "RESULTADO: OK" in out and "arquivo de memória arrastado" in out and all(f"OK       A{i}" in out for i in range(1, 7))
    igual_a_referencia(trab / "rodadas" / R27, R27, sref, rref)
    assert "Linhas de 2026 a 2027 na planilha" in out and "em linha fora de 2026 a 2027" in out and rref["linhas_do_ano"]["novas"] == 3

    # second run of 2027: the memory is found in the working folder; the self-check sees the rows of 2027 as rows of the period
    bi_b = TG.segunda_de_2027(cen, c27, "w27", sref)
    sref2 = tmp / "ref27b"
    r2 = TG._rodar_com(GB, ["--rodada", R27B, "--esus", c27["esus_b"], "--gal", c27["gal_b"], "--bi", bi_b, "--anterior", sref / f"espelho_{R27}.json", "--saida", sref2])
    rc, out = rodar([str(c27["esus_b"]), str(c27["gal_b"]), str(bi_b), "--pasta", str(trab), "--data", R27B])
    assert rc == 0 and f"achada na pasta de trabalho (rodada {R27})" in out and all(f"OK       A{i}" in out for i in range(1, 7))
    igual_a_referencia(trab / "rodadas" / R27B, R27B, sref2, r2)
    comp, itg = sref2 / f"BI_mpox_completa_{R27B}.xlsx", sref2 / f"BI_mpox_integra_{R27B}.xlsx"
    ent = openpyxl.load_workbook(bi_b)["DADOS BI"]
    fora = next(r for r in range(2, c27["ult"]) if isinstance(ent.cell(r, ix[L.COL_DT_NOT]).value, dt.datetime) and ent.cell(r, ix[L.COL_DT_NOT]).value.year == 2025)
    de_2027 = next(r for r in range(2, ent.max_row + 1) if str(ent.cell(r, 1).value) == TG.N27["n1"])
    adu = tmp / "adulterada_2027"
    adu.mkdir()

    def reprovadas(nome=None, f=None, fim=2027):
        alvo = comp
        if f is not None:
            wb = openpyxl.load_workbook(comp)
            f(wb["DADOS BI"])
            alvo = adu / nome
            wb.save(alvo)
        return {t[:2] for t, ok, _ in RB.autoconferir(bi_b, alvo, itg, r2, 2026, GB, L, fim) if not ok}

    assert reprovadas() == set()
    assert reprovadas("a2.xlsx", lambda ws: ws.cell(fora, ix[L.COL_SEXO], "Outro")) == {"A2", "A5"}
    assert reprovadas("a4.xlsx", lambda ws: ws.cell(de_2027, ix[L.COL_HIV], "Outro")) == {"A4"}
    assert "A2" in reprovadas(fim=None)            # read as one year only, the cells updated in rows of 2027 would be "outside the year"


def test_y7_data_antes_de_2026_para_sem_saida(cen):
    trab = cen["tmp"] / "trab_2025"
    rc, out = rodar([str(cen["esus1"]), str(cen["gal"]), str(cen["bi"]), "--pasta", str(trab), "--data", "2025-12-31"], ["S"])
    assert rc == 1 and "antes de 2026" in out and "RESULTADO: NÃO GEROU" in out
    assert RB.rodadas_prontas(trab / "rodadas") == [] and not (trab / "rodadas" / "2025-12-31").exists()
