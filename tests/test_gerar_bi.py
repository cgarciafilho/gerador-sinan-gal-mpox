"""gerar_bi.py on an INVENTED scenario with known truth (criterion K1-K8). Nothing real is read:
the generator is called in-process on files of a temporary folder.

    python -m pytest tests/test_gerar_bi.py -q
"""
from __future__ import annotations

import datetime as dt
import json
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

HERE = Path(__file__).resolve().parents[1] / "app" / "nucleo" / "gerador"
sys.path[:0] = [str(HERE), str(Path(__file__).resolve().parent)]
import bi_layout as L  # noqa: E402
import gerar_bi as GB  # noqa: E402
from make_fixtures import cpf_valido  # noqa: E402
from make_fixtures_bi import make_par  # noqa: E402

ANO = 2026
CONF, DESC, INV = "Confirmado (Laboratorialmente)", "Descartado", "EM-INVESTIGACAO"
REQ_SEM_FICHA = "260099900777"
GAL_COLS = ["Requisição", "Paciente", "CPF do Paciente", "CNS do Paciente", "Data de Nascimento", "Sexo", "Estado de Residência",
            "MPOX", "Data da Liberação"]


def cor(c) -> str:
    return (c.fill.start_color.rgb or "")[-6:] if c.fill is not None and c.fill.fill_type == "solid" else ""


def letras(i: int) -> str:
    return "".join("ABCDEFGHIJ"[int(d)] for d in f"{i:04d}")


@pytest.fixture(scope="module")
def cen(tmp_path_factory):
    return montar_cenario(tmp_path_factory.mktemp("gerar_bi"))


def montar_cenario(tmp: Path) -> dict:
    """The synthetic pair with one person per record, plus the planted situations (all in 2026: records with i % 5 == 4).
    A plain function since 2026-11-15, so that other tools can write the same scenario to a folder."""
    v = make_par(tmp, n=120)
    reg = {g["i"]: g for g in v["registros"]}
    cpf = {i: cpf_valido(1000 + i) for i in reg}
    cpf[69], cpf[64] = cpf[9], cpf[4]                 # 69: second record of 9 (both out of the BI); 64: second record of 4 (both in)
    abertas = {24, 34, 44, 74}                        # open in the e-SUS
    for i in abertas:
        reg[i]["classe"] = ""

    def editar_esus(path: Path, saida: Path, mun: dict[int, str] | None = None):
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        ix = {c.value: j for j, c in enumerate(ws[1], 1)}
        for r in range(2, ws.max_row + 1):
            i = r - 2
            ws.cell(r, ix["CPF"]).value = cpf[i]
            ws.cell(r, ix["ID_CNS_SUS"]).value = None
            ws.cell(r, ix["NM_PACIENT"]).value = f"PESSOA INVENTADA {letras(i) if i not in (69, 64) else letras({69: 9, 64: 4}[i])}"
            if i in (69, 64):
                ws.cell(r, ix["DT_NASC"]).value = ws.cell({69: 9, 64: 4}[i] + 2, ix["DT_NASC"]).value
                ws.cell(r, ix["CS_SEXO"]).value = ws.cell({69: 9, 64: 4}[i] + 2, ix["CS_SEXO"]).value
            if i in abertas:
                ws.cell(r, ix["CLASSI_FIN"]).value = None
            if mun and i in mun:
                ws.cell(r, ix["ID_MN_RESI"]).value = int(mun[i])
        wb.save(saida)

    esus1 = tmp / "esus_dia1.xlsx"
    editar_esus(v["esus"], esus1)
    muns = L.municipios_ce()
    outro = next(c for c, _ in muns if c != reg[104]["mun6"] and c != "230440")
    esus2 = tmp / "esus_dia2.xlsx"
    editar_esus(v["esus"], esus2, {104: outro})        # day 2: the residence of an old record changes in the e-SUS

    wb = openpyxl.load_workbook(v["bi"])
    ws = wb["DADOS BI"]
    ix = {c: j for j, c in enumerate(L.COLUNAS_BI, 1)}
    linha = {}
    for r in range(2, ws.max_row + 1):
        n = ws.cell(r, 1).value
        if n is not None and str(n) not in linha:
            linha[str(n)] = r
    L_ = {i: linha[g["num"]] for i, g in reg.items() if g["num"] in linha}
    for i, rot in {24: INV, 34: INV, 44: INV, 74: CONF}.items():
        ws.cell(L_[i], ix[L.COL_CLASSE]).value = rot
    ws.cell(L_[14], ix[L.COL_SEXO]).value = "Feminino" if ws.cell(L_[14], ix[L.COL_SEXO]).value != "Feminino" else "Masculino"
    ws.cell(L_[114], ix[L.COL_IDADE]).value = reg[114]["idade"] + 1
    ultima = max(r for r in range(2, ws.max_row + 1) if any(ws.cell(r, j).value is not None for j in range(1, 37)))
    for k, origem in enumerate([L_[84], None], 1):     # a repeated number of 2026 and a number that is not in the e-SUS
        for j in range(1, 37):
            ws.cell(ultima + k, j).value = ws.cell(origem or L_[94], j).value
    ws.cell(ultima + 2, 1).value = 262399999999
    bi = tmp / "bi_cenario.xlsx"
    wb.save(bi)

    gal = tmp / "gal.csv"
    pessoas = {24: "Detectável", 34: "Não Detectável", 54: "Detectável", 74: "Não Detectável", 39: "Detectável", 0: "Detectável"}
    lin = [";".join(GAL_COLS)]
    for k, (i, res) in enumerate(pessoas.items()):
        nasc = dt.date(reg[i]["notif"].year - reg[i]["idade"], reg[i]["notif"].month, reg[i]["notif"].day) - dt.timedelta(days=40)
        lin.append(";".join([f"2600000{k:05d}", f"Pessoa Inventada {letras(i)}", cpf[i], "", nasc.strftime("%d/%m/%Y"),
                             {"1": "Masculino", "2": "Feminino", "9": "Ignorado"}[reg[i]["sexo"]], "CE", res, "11/11/2026"]))
    lin.append(";".join([REQ_SEM_FICHA, "Fulana Sem Ficha Inventada", cpf_valido(999), "", "01/02/1990", "Feminino", "CE", "Detectável", "11/11/2026"]))
    lin.append(";".join(["260099900778", "Fulana Sem Ficha Inventada", cpf_valido(999), "", "01/02/1990", "Feminino", "CE", "Detectável", "12/11/2026"]))
    gal.write_text("\n".join(lin) + "\n", encoding="latin-1")
    return dict(tmp=tmp, v=v, reg=reg, esus1=esus1, esus2=esus2, bi=bi, gal=gal, L=L_, ultima=ultima + 2, outro=outro, ix=ix)


@pytest.fixture(scope="module")
def dia1(cen, capfd_module=None):
    saida = cen["tmp"] / "saida1"
    import contextlib
    import io
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        assert GB.main(["--rodada", "2026-11-12", "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]),
                        "--saida", str(saida)]) == 0
    out = buf.getvalue()
    resumo = json.loads(out[out.index("{"):out.rindex("}") + 1])
    a = openpyxl.load_workbook(saida / "BI_mpox_completa_2026-11-12.xlsx")
    b = openpyxl.load_workbook(saida / "BI_mpox_integra_2026-11-12.xlsx")
    return dict(saida=saida, out=out, resumo=resumo, a=a, b=b, txt=(saida / "CONFERIR_2026-11-12.txt").read_text(encoding="utf-8"))


def novas_esperadas(cen) -> list[dict]:
    fora = [g for g in cen["reg"].values() if g["num"] in cen["v"]["fora_do_bi"] and g["i"] != 69]
    assert all(g["notif"].year == ANO for g in fora)
    return sorted(fora, key=lambda g: (g["notif"], g["num"]))


def test_k1_estrutura(cen, dia1):
    a = dia1["a"]
    assert a.sheetnames == ["DADOS BI"]
    ws = a["DADOS BI"]
    assert [c.value for c in ws[1]][:36] == L.COLUNAS_BI
    ent = openpyxl.load_workbook(cen["bi"])["DADOS BI"]
    for r in (2, 10, cen["L"][0], cen["L"][94], cen["ultima"]):
        assert ws.cell(r, 1).value == ent.cell(r, 1).value
    ultima = max(r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value is not None or ws.cell(r, 2).value is not None)
    assert ultima == cen["ultima"] + len(novas_esperadas(cen)) == cen["ultima"] + 11
    assert dia1["resumo"]["linhas_do_ano"]["novas"] == 11 and dia1["resumo"]["primeira_rodada"] is True


def test_k2_linhas_novas(cen, dia1):
    ws, ix = dia1["a"]["DADOS BI"], cen["ix"]
    esperado = {"1": CONF, "2": DESC, "3": "Provável", "5": DESC, "6": "Perda de seguimento", "8": DESC, "": INV}
    for k, g in enumerate(novas_esperadas(cen), 1):
        r = cen["ultima"] + k
        assert str(ws.cell(r, 1).value) == g["num"] and ws.cell(r, ix[L.COL_IDADE]).value == g["idade"]
        assert ws.cell(r, ix[L.COL_DT_NOT]).value.date() == g["notif"] and ws.cell(r, ix[L.COL_DT_SIN]).value.date() == g["sint"]
        classe = CONF if g["i"] == 39 else esperado[g["classe"]]          # 39 is open in the e-SUS and Detectável in the GAL
        assert ws.cell(r, ix[L.COL_CLASSE]).value == classe, g["i"]
        assert ws.cell(r, ix[L.COL_SEXO]).value == {"1": "Masculino", "2": "Feminino", "9": "Ignorado"}[g["sexo"]]
        assert g["mun_nome"].upper() in str(ws.cell(r, ix[L.COL_MUN]).value).upper()
        assert all(ws.cell(r, ix[s]).value is None for s in L.SINTOMAS) and ws.cell(r, ix[L.COL_ORIENTA]).value is None
        assert cor(ws.cell(r, 1)) == GB.SIT["NOVA"][0] and cor(ws.cell(r, ix[L.SINTOMAS[3]])) == GB.SIT["NOVA"][0]
    assert dia1["resumo"]["nao_entraram_por_segunda_ficha"] == 1 and f"notificação {cen['reg'][69]['num']}" in dia1["txt"]
    assert cen["reg"][69]["num"] not in {str(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)}


def test_k3_classificacao_pelo_gal(cen, dia1):
    ws, ix, Ln = dia1["a"]["DADOS BI"], cen["ix"], cen["L"]
    c = ix[L.COL_CLASSE]
    assert ws.cell(Ln[24], c).value == CONF and ws.cell(Ln[34], c).value == DESC and ws.cell(Ln[44], c).value == INV
    assert cor(ws.cell(Ln[24], c)) == cor(ws.cell(Ln[34], c)) == GB.SIT["CLASSIF_ATUALIZADA"][0] and cor(ws.cell(Ln[44], c)) == ""
    # closed in the sheet against the GAL: not changed, painted, with the requisition in the txt
    assert ws.cell(Ln[74], c).value == CONF and ws.cell(Ln[54], c).value == DESC
    assert cor(ws.cell(Ln[74], c)) == cor(ws.cell(Ln[54], c)) == GB.SIT["CONTRADIZ_GAL"][0]
    assert dia1["resumo"]["situacoes"]["CONTRADIZ_GAL"] == 2 and dia1["resumo"]["situacoes"]["CLASSIF_ATUALIZADA"] == 2
    assert dia1["resumo"]["classificacao_atualizada_para"] == {"confirmado_laboratorial": 1, "descartado": 1}
    linha74 = next(t for t in dia1["txt"].splitlines() if t.startswith(f"linha {Ln[74]} |") and "Classificação" in t)
    assert "requisição 260000000003 Não Detectável liberado em 11/11/2026" in linha74


def test_k4_primeira_rodada_nao_corrige_o_passado(cen, dia1):
    ws, ix, Ln = dia1["a"]["DADOS BI"], cen["ix"], cen["L"]
    ent = openpyxl.load_workbook(cen["bi"])["DADOS BI"]
    dif = {(r, j) for r in range(2, cen["ultima"] + 1) for j in range(1, 37) if ws.cell(r, j).value != ent.cell(r, j).value}
    assert dif == {(Ln[24], ix[L.COL_CLASSE]), (Ln[34], ix[L.COL_CLASSE])}
    am = GB.SIT["DIFERE_ESUS"][0]
    assert cor(ws.cell(Ln[14], ix[L.COL_SEXO])) == am and cor(ws.cell(Ln[114], ix[L.COL_IDADE])) == am
    assert cor(ws.cell(Ln[14], ix[L.COL_CLASSE])) == am              # hand-edited class of the fixture (Exclusão x code 8)
    assert cor(ws.cell(Ln[94], ix[L.COL_SEXO])) == "" and cor(ws.cell(Ln[94], ix[L.COL_IDADE])) == ""


def test_k5_segunda_rodada_aceita_mudanca_do_esus(cen, dia1):
    import contextlib
    import io
    saida = cen["tmp"] / "saida2"
    with contextlib.redirect_stdout(io.StringIO()) as buf:
        assert GB.main(["--rodada", "2026-11-13", "--esus", str(cen["esus2"]), "--gal", str(cen["gal"]),
                        "--bi", str(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx"), "--saida", str(saida),
                        "--anterior", str(dia1["saida"] / "espelho_2026-11-12.json")]) == 0
    out = buf.getvalue()
    resumo = json.loads(out[out.index("{"):out.rindex("}") + 1])
    ws, ix, Ln = openpyxl.load_workbook(saida / "BI_mpox_completa_2026-11-13.xlsx")["DADOS BI"], cen["ix"], cen["L"]
    nome = dict(L.municipios_ce())[cen["outro"]]
    assert nome.upper() in str(ws.cell(Ln[104], ix[L.COL_MUN]).value).upper() and cor(ws.cell(Ln[104], ix[L.COL_MUN])) == GB.SIT["ESUS_MUDOU"][0]
    assert resumo["situacoes"]["ESUS_MUDOU"] == 1 and resumo["linhas_do_ano"]["novas"] == 0 and resumo["primeira_rodada"] is False
    # an old difference that did not change in the e-SUS stays as it was, only painted
    assert ws.cell(Ln[114], ix[L.COL_IDADE]).value == cen["reg"][114]["idade"] + 1 and cor(ws.cell(Ln[114], ix[L.COL_IDADE])) == GB.SIT["DIFERE_ESUS"][0]
    assert ws.cell(Ln[24], ix[L.COL_CLASSE]).value == CONF and resumo["situacoes"]["CLASSIF_ATUALIZADA"] == 0


def test_k6_planilha_do_integra(cen, dia1):
    wa, wb = dia1["a"]["DADOS BI"], dia1["b"]["DADOS BI"]
    assert dia1["b"].sheetnames == ["DADOS BI"]
    assert [c.value for c in wb[1]][:6] == GB.COLUNAS_INTEGRA and wb.cell(1, 7).value is None
    for r in range(2, cen["ultima"] + 12):
        assert [wb.cell(r, j).value for j in range(1, 7)] == [wa.cell(r, cen["ix"][c]).value for c in GB.COLUNAS_INTEGRA], r
    j = GB.COLUNAS_INTEGRA.index(L.COL_CLASSE) + 1
    assert cor(wb.cell(cen["L"][24], j)) == GB.SIT["CLASSIF_ATUALIZADA"][0] and cor(wb.cell(cen["ultima"] + 1, 1)) == GB.SIT["NOVA"][0]
    assert cor(wb.cell(cen["ultima"], 1)) == GB.SIT["FORA_ESUS"][0]           # number-level situations paint the whole row here


def test_k7_txt_avisos_e_terminal_sem_valor(cen, dia1):
    txt, out, Ln = dia1["txt"], dia1["out"], cen["L"]
    assert dia1["resumo"]["gal_detectavel_sem_ficha"] == 1
    aviso = next(t for t in txt.splitlines() if REQ_SEM_FICHA in t)
    assert "260099900778" in aviso and "11/11/2026" in aviso
    for i, col in ((24, L.COL_CLASSE), (34, L.COL_CLASSE), (74, L.COL_CLASSE), (14, L.COL_SEXO), (114, L.COL_IDADE)):
        assert any(t.startswith(f"linha {Ln[i]} | notificação {cen['reg'][i]['num']} | coluna {col}") for t in txt.splitlines()), (i, col)
    assert f"linha {cen['ultima']} | notificação 262399999999" in txt and f"linha {Ln[64]} | notificação {cen['reg'][64]['num']}" in txt
    for nome_cor in ("VERDE", "AZUL", "AMARELO", "VERMELHO", "LARANJA", "LILÁS", "CINZA", "ROSA"):
        assert nome_cor in txt
    # the terminal: counts only
    for p in cen["v"]["plantados"] + [REQ_SEM_FICHA, "262399999999", "INVENTADA", CONF, "Feminino", "11/11/2026"]:   # category names of the counts are fine
        assert str(p).upper() not in out.upper(), p
    with zipfile.ZipFile(dia1["saida"] / "bi_mpox_2026-11-12.zip") as z:
        assert sorted(z.namelist()) == ["BI_mpox_completa_2026-11-12.xlsx", "BI_mpox_integra_2026-11-12.xlsx", "CONFERIR_2026-11-12.txt"]
    with pytest.raises(SystemExit):                                           # never overwrites a finished round by accident
        GB.main(["--rodada", "2026-11-12", "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]), "--saida", str(dia1["saida"])])


def test_k8_cores_e_linhas_de_outros_anos(cen, dia1):
    ws, ix, Ln = dia1["a"]["DADOS BI"], cen["ix"], cen["L"]
    assert len({v[0] for v in GB.SIT.values()}) == len(GB.SIT)
    assert cor(ws.cell(Ln[84], 1)) == cor(ws.cell(cen["ultima"] - 1, 1)) == GB.SIT["REPETIDO"][0]
    assert cor(ws.cell(cen["ultima"], 1)) == GB.SIT["FORA_ESUS"][0] and cor(ws.cell(Ln[64], 1)) == GB.SIT["SEGUNDA_FICHA"][0]
    assert cor(ws.cell(Ln[4], ix[L.COL_CLASSE])) == GB.SIT["NAO_LI"][0]       # planted text in a class cell of 2026
    assert dia1["resumo"]["numeros_repetidos"] == 1 and dia1["resumo"]["linhas_com_numero_repetido"] == 2
    ent = openpyxl.load_workbook(cen["bi"])["DADOS BI"]
    do_ano = {Ln[i] for i, g in cen["reg"].items() if i in Ln and g["notif"].year == ANO} | {cen["ultima"] - 1, cen["ultima"]}
    for r in range(2, cen["ultima"] + 1):
        if r not in do_ano:
            assert all(cor(ws.cell(r, j)) == cor(ent.cell(r, j)) for j in range(1, 37)), r


# ---------------------------------------------------------------- K9 (2026-11-13): the e-SUS export of the day came as CSV
def _xlsx_para_csv(xlsx: Path, destino: Path) -> Path:
    """The same records as the CSV export: 150 columns (the 149 + OPORTUNIDADE_ENCERRAMENTO, empty), ';', utf-8 with BOM,
    dates as dd/mm/yyyy, everything else as text."""
    import csv
    ws = openpyxl.load_workbook(xlsx).active
    linhas = []
    for k, row in enumerate(ws.iter_rows(values_only=True)):
        cel = ["" if v is None else v.strftime("%d/%m/%Y") if isinstance(v, (dt.datetime, dt.date)) else str(v) for v in row]
        linhas.append(cel + (["OPORTUNIDADE_ENCERRAMENTO"] if k == 0 else [""]))
    assert len(linhas[0]) == 150
    with open(destino, "w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh, delimiter=";").writerows(linhas)
    return destino


def _rodar(args: list[str]) -> dict:
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()) as buf:
        assert GB.main(args) == 0
    out = buf.getvalue()
    return json.loads(out[out.index("{"):out.rindex("}") + 1])


def _celulas(path: Path) -> list:
    ws = openpyxl.load_workbook(path)["DADOS BI"]
    return [[(c.value, cor(c), c.number_format) for c in row[:36]] for row in ws.iter_rows()]   # format since 2026-12-03 (0.1.4)


def test_k9_esus_em_csv_da_o_mesmo_resultado_e_nao_vira_esus_mudou(cen, dia1):
    """Criterion written before running (2026-11-13, "Rodada 2026-11-13"): with the e-SUS as the 150-column CSV,
    (a) the first-day run gives the same counts and the same sheet, cell by cell and colour by colour, as with the xlsx;
    (b) the second-day run on the CSV, with the mirror written from the XLSX the day before, gives the same counts and
    sheet as the second-day run on the xlsx: one ESUS_MUDOU (the planted change), none created by the change of format."""
    tmp = cen["tmp"]
    csv1 = _xlsx_para_csv(cen["esus1"], tmp / "esus_dia1.csv")
    csv2 = _xlsx_para_csv(cen["esus2"], tmp / "esus_dia2.csv")
    r1 = _rodar(["--rodada", "2026-11-12", "--esus", str(csv1), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]), "--saida", str(tmp / "k9_dia1")])
    assert r1 == dia1["resumo"]
    assert _celulas(tmp / "k9_dia1" / "BI_mpox_completa_2026-11-12.xlsx") == _celulas(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx")
    assert json.loads((tmp / "k9_dia1" / "espelho_2026-11-12.json").read_text(encoding="utf-8")) == \
        json.loads((dia1["saida"] / "espelho_2026-11-12.json").read_text(encoding="utf-8"))
    comum = ["--rodada", "2026-11-13", "--gal", str(cen["gal"]), "--bi", str(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx"),
             "--anterior", str(dia1["saida"] / "espelho_2026-11-12.json")]
    rx = _rodar(comum + ["--esus", str(cen["esus2"]), "--saida", str(tmp / "k9_dia2_xlsx")])
    rc = _rodar(comum + ["--esus", str(csv2), "--saida", str(tmp / "k9_dia2_csv")])
    assert rc == rx and rc["situacoes"]["ESUS_MUDOU"] == 1 and rc["primeira_rodada"] is False
    assert _celulas(tmp / "k9_dia2_csv" / "BI_mpox_completa_2026-11-13.xlsx") == _celulas(tmp / "k9_dia2_xlsx" / "BI_mpox_completa_2026-11-13.xlsx")
    assert (tmp / "k9_dia2_csv" / "CONFERIR_2026-11-13.txt").read_text(encoding="utf-8").splitlines()[1:] == \
        (tmp / "k9_dia2_xlsx" / "CONFERIR_2026-11-13.txt").read_text(encoding="utf-8").splitlines()[1:]


def _csv_173(csv150: Path, destino: Path) -> Path:
    """The same records in the export layout of 2026-12-03 (e-SUS Sinan 2.5.0): the 173 real column names in their order,
    the columns that left dropped, the 27 new ones FILLED with invented values (a date, a code, a name)."""
    import csv
    from make_fixtures import COLUNAS_2026_12_03 as NOVAS
    with open(csv150, encoding="utf-8-sig", newline="") as fh:
        linhas = list(csv.reader(fh, delimiter=";"))
    cab = linhas[0]
    pos: dict[str, list[int]] = {}
    for j, c in enumerate(cab):
        pos.setdefault(c, []).append(j)
    visto: dict[str, int] = {}
    plano = []                                                   # per new column: index in the old file, or the name (new column)
    for c in NOVAS:
        k = visto.get(c, 0)
        visto[c] = k + 1
        plano.append(pos[c][k] if c in pos and k < len(pos[c]) else c)
    assert sum(isinstance(p, str) for p in plano) == 27 and len(plano) == 173

    def inventa(c: str, i: int) -> str:
        return "03/12/2026" if c.startswith("DT_") else f"NOME INVENTADO {i}" if c.startswith(("NM_", "NO_", "NOME_")) else str(1 + i % 3)

    out = [NOVAS] + [[lin[p] if isinstance(p, int) else inventa(p, i) for p in plano] for i, lin in enumerate(linhas[1:])]
    with open(destino, "w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh, delimiter=";").writerows(out)
    return destino


def test_k10_esus_no_leiaute_de_173_colunas_da_o_mesmo_resultado(cen, dia1):
    """Criterion written before running (2026-12-03, "Diagnóstico", H2a): with the e-SUS in the 173-column layout of
    version 2.5.0 (same records), the generator gives the same counts and the same sheet, cell by cell, as with 150 columns,
    on day 1 and on day 2 (mirror written the day before from the old layout: no ESUS_MUDOU created by the layout)."""
    tmp = cen["tmp"]
    n1 = _csv_173(_xlsx_para_csv(cen["esus1"], tmp / "k10_dia1_150.csv"), tmp / "k10_dia1_173.csv")
    n2 = _csv_173(_xlsx_para_csv(cen["esus2"], tmp / "k10_dia2_150.csv"), tmp / "k10_dia2_173.csv")
    r1 = _rodar(["--rodada", "2026-11-12", "--esus", str(n1), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]), "--saida", str(tmp / "k10_dia1")])
    assert r1 == dia1["resumo"]
    assert _celulas(tmp / "k10_dia1" / "BI_mpox_completa_2026-11-12.xlsx") == _celulas(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx")
    comum = ["--rodada", "2026-11-13", "--gal", str(cen["gal"]), "--bi", str(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx"),
             "--anterior", str(dia1["saida"] / "espelho_2026-11-12.json")]
    rx = _rodar(comum + ["--esus", str(cen["esus2"]), "--saida", str(tmp / "k10_dia2_xlsx")])
    rn = _rodar(comum + ["--esus", str(n2), "--saida", str(tmp / "k10_dia2_173")])
    assert rn == rx and rn["situacoes"]["ESUS_MUDOU"] == 1
    assert _celulas(tmp / "k10_dia2_173" / "BI_mpox_completa_2026-11-13.xlsx") == _celulas(tmp / "k10_dia2_xlsx" / "BI_mpox_completa_2026-11-13.xlsx")


# ----------------------------------------------------------------------------------------------- K11: rows without a notification date
def _sem_data(cen, nome: str, quais: list[str]) -> tuple[Path, dict]:
    """The scenario sheet with the notification date erased in the chosen planted rows."""
    wb = openpyxl.load_workbook(cen["bi"])
    ws, ix, Ln = wb["DADOS BI"], cen["ix"], cen["L"]
    outro = next(i for i in sorted(Ln) if cen["reg"][i]["notif"].year != ANO)
    alvos = {"aberta": Ln[24], "fechada": Ln[94], "fora": cen["ultima"], "outro_ano": Ln[outro]}
    for q in quais:
        assert ws.cell(alvos[q], ix[L.COL_DT_NOT]).value is not None
        ws.cell(alvos[q], ix[L.COL_DT_NOT]).value = None
    bi = cen["tmp"] / f"bi_{nome}.xlsx"
    wb.save(bi)
    return bi, alvos


def _valores(path: Path, aba: str = "DADOS BI") -> dict:
    ws = openpyxl.load_workbook(path)[aba]
    return {(r, j): ws.cell(r, j).value for r in range(1, ws.max_row + 1) for j in range(1, 37) if ws.cell(r, j).value is not None}


def test_k11_linha_sem_data_de_notificacao(cen, dia1):
    """Criterion written before the code (2026-12-03, "Programa do BI, versão 0.1.2", V1-V6)."""
    tmp, ix, Ln = cen["tmp"], cen["ix"], cen["L"]
    j_dt, j_cl = ix[L.COL_DT_NOT], ix[L.COL_CLASSE]
    bege = GB.SIT["DATA_PREENCHIDA"][0]
    base = ["--rodada", "2026-11-12", "--esus", str(cen["esus1"]), "--gal", str(cen["gal"])]
    ref = dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx"

    # V1, V3, V5: the two rows that can be completed
    bi_a, alvos = _sem_data(cen, "sem_data_a", ["aberta", "fechada"])
    ra = _rodar(base + ["--bi", str(bi_a), "--saida", str(tmp / "k11_a")])
    sa = tmp / "k11_a" / "BI_mpox_completa_2026-11-12.xlsx"
    assert _valores(sa) == _valores(ref)                                                                    # V1
    ws = openpyxl.load_workbook(sa)["DADOS BI"]
    assert cor(ws.cell(alvos["aberta"], j_dt)) == cor(ws.cell(alvos["fechada"], j_dt)) == bege
    assert ws.cell(alvos["aberta"], j_dt).number_format == ws.cell(cen["ultima"], j_dt).number_format
    assert ws.cell(alvos["aberta"], j_cl).value == CONF and cor(ws.cell(alvos["aberta"], j_cl)) == GB.SIT["CLASSIF_ATUALIZADA"][0]
    r0 = dia1["resumo"]
    assert ra["situacoes"] == r0["situacoes"] | {"DATA_PREENCHIDA": 2} and r0["situacoes"]["DATA_PREENCHIDA"] == 0   # V3
    assert ra["linhas_do_ano"] == {"antes": r0["linhas_do_ano"]["antes"] - 2, "sem_data_completadas": 2, "novas": r0["linhas_do_ano"]["novas"],
                                   "depois": r0["linhas_do_ano"]["depois"]}
    assert ra["entradas"] == r0["entradas"] | {"bi_do_ano": r0["entradas"]["bi_do_ano"] - 2}
    assert ra["linhas_sem_data_nao_completadas"] == r0["linhas_sem_data_nao_completadas"] == 0
    fora = {"situacoes", "linhas_do_ano", "entradas", "linhas_sem_data_nao_completadas"}
    assert {k: v for k, v in ra.items() if k not in fora} == {k: v for k, v in r0.items() if k not in fora}
    wb6 = openpyxl.load_workbook(tmp / "k11_a" / "BI_mpox_integra_2026-11-12.xlsx")["DADOS BI"]              # V5
    for r in range(1, ws.max_row + 1):
        assert [wb6.cell(r, j).value for j in range(1, 7)] == [ws.cell(r, ix[c]).value for c in GB.COLUNAS_INTEGRA], r
    txt = (tmp / "k11_a" / "CONFERIR_2026-11-12.txt").read_text(encoding="utf-8")
    assert "BEGE (a célula) — 2 item(ns)" in txt and "NÃO COMPLETOU — 0" in txt
    assert sum(t.startswith(f"linha {alvos['aberta']} |") and "agora: " in t and L.COL_DT_NOT in t for t in txt.splitlines()) == 1

    # V2: plus a number that is not in the e-SUS and a record of another year: untouched and listed with the reason
    bi_b, alvos = _sem_data(cen, "sem_data_b", ["aberta", "fechada", "fora", "outro_ano"])
    rb = _rodar(base + ["--bi", str(bi_b), "--saida", str(tmp / "k11_b")])
    vb, ent = _valores(tmp / "k11_b" / "BI_mpox_completa_2026-11-12.xlsx"), _valores(bi_b)
    for q in ("fora", "outro_ano"):
        linha = lambda d, r=alvos[q]: {k: v for k, v in d.items() if k[0] == r}  # noqa: E731
        assert linha(vb) == linha(ent) and (alvos[q], j_dt) not in vb
    wsb = openpyxl.load_workbook(tmp / "k11_b" / "BI_mpox_completa_2026-11-12.xlsx")["DADOS BI"]
    assert all(cor(wsb.cell(alvos[q], j)) == "" for q in ("fora", "outro_ano") for j in range(1, 37))
    assert rb["linhas_sem_data_nao_completadas"] == 2 and rb["situacoes"]["DATA_PREENCHIDA"] == 2
    txtb = (tmp / "k11_b" / "CONFERIR_2026-11-12.txt").read_text(encoding="utf-8").split("NÃO COMPLETOU — 2")[1].splitlines()
    assert any(t.startswith(f"linha {alvos['fora']} |") and t.endswith("número fora da exportação do e-SUS") for t in txtb)
    assert any(t.startswith(f"linha {alvos['outro_ano']} |") and t.endswith(f"notificação fora de {ANO}") for t in txtb)

    # V6: day 2 on the output of day 1 (nothing to complete), and day 2 on the sheet still without the dates (completes again)
    d2 = ["--rodada", "2026-11-13", "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--anterior", str(tmp / "k11_a" / "espelho_2026-11-12.json")]
    rc = _rodar(d2 + ["--bi", str(sa), "--saida", str(tmp / "k11_c")])
    assert rc["situacoes"]["DATA_PREENCHIDA"] == 0 and rc["linhas_do_ano"]["sem_data_completadas"] == 0
    rd = _rodar(d2 + ["--bi", str(bi_a), "--saida", str(tmp / "k11_d")])
    assert rd["situacoes"]["DATA_PREENCHIDA"] == 2 and rd["situacoes"]["CLASSIF_ATUALIZADA"] == ra["situacoes"]["CLASSIF_ATUALIZADA"]
    assert _valores(tmp / "k11_d" / "BI_mpox_completa_2026-11-13.xlsx") == _valores(ref)


# ----------------------------------------------------------------------------------------------- K12: rows without a symptom date
def _sem_sintomas(cen, nome: str) -> tuple[Path, Path, dict]:
    """The scenario with DT_SIN_PRI erased in three e-SUS records (one of a new row, one of an old closed row, the open one with
    Detectável in the GAL) and the Data Sintomas cell erased in five sheet rows: (a) old, record has the date; (b) old closed,
    record without it; (c) open with Detectável; (d) number that is not in the e-SUS; (e) a row of another year."""
    reg, Ln, ix = cen["reg"], cen["L"], cen["ix"]
    nova = novas_esperadas(cen)[0]["i"]
    wb = openpyxl.load_workbook(cen["esus1"])
    ws = wb.active
    j = {c.value: k for k, c in enumerate(ws[1], 1)}["DT_SIN_PRI"]
    for i in (nova, 14, 24):
        assert ws.cell(i + 2, j).value is not None
        ws.cell(i + 2, j).value = None
    esus = cen["tmp"] / f"esus_{nome}.xlsx"
    wb.save(esus)
    outro = next(i for i in sorted(Ln) if reg[i]["notif"].year != ANO)
    alvos = {"a": Ln[94], "b": Ln[14], "c": Ln[24], "d": cen["ultima"], "e": Ln[outro], "nova_num": reg[nova]["num"]}
    assert alvos["b"] < alvos["c"]                          # so that "confirmed first" is not just the sheet order
    wb = openpyxl.load_workbook(cen["bi"])
    ws = wb["DADOS BI"]
    for q in "abcde":
        assert ws.cell(alvos[q], ix[L.COL_DT_SIN]).value is not None
        ws.cell(alvos[q], ix[L.COL_DT_SIN]).value = None
    bi = cen["tmp"] / f"bi_{nome}.xlsx"
    wb.save(bi)
    return bi, esus, alvos


def test_k12_linha_sem_data_de_sintomas(cen, dia1):
    """Criterion written before the code (2026-12-03, "Programa do BI, versão 0.1.3", S1-S6)."""
    tmp, ix = cen["tmp"], cen["ix"]
    j_sin, j_cl = ix[L.COL_DT_SIN], ix[L.COL_CLASSE]
    bege, marrom = GB.SIT["DATA_PREENCHIDA"][0], GB.SIT["SEM_SINTOMAS"][0]
    bi, esus, alvos = _sem_sintomas(cen, "sem_sintomas")
    r1 = _rodar(["--rodada", "2026-11-12", "--esus", str(esus), "--gal", str(cen["gal"]), "--bi", str(bi), "--saida", str(tmp / "k12_a")])
    sa = tmp / "k12_a" / "BI_mpox_completa_2026-11-12.xlsx"
    ws = openpyxl.load_workbook(sa)["DADOS BI"]
    r_nova = next(r for r in range(2, ws.max_row + 1) if str(ws.cell(r, 1).value) == alvos["nova_num"])
    assert r_nova > cen["ultima"]
    vazias = {(alvos[q], j_sin) for q in "bcde"} | {(r_nova, j_sin)}

    # S1: same values as the intact scenario, minus the five empty cells; (a) filled from the e-SUS, with the date format
    ref = _valores(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx")
    assert vazias <= set(ref) and _valores(sa) == {k: v for k, v in ref.items() if k not in vazias}
    a = ws.cell(alvos["a"], j_sin)
    assert a.value.date() == cen["reg"][94]["sint"] and cor(a) == bege and a.number_format == ws.cell(cen["ultima"], j_sin).number_format

    # S2: brown in the four rows of the year, nothing in the row of another year; (c) confirmed by the GAL and brown
    assert all(cor(ws.cell(r, j)) == marrom for r, j in vazias - {(alvos["e"], j_sin)})
    assert all(cor(ws.cell(alvos["e"], j)) == "" for j in range(1, 37))
    assert ws.cell(alvos["c"], j_cl).value == CONF and cor(ws.cell(alvos["c"], j_cl)) == GB.SIT["CLASSIF_ATUALIZADA"][0]
    r0 = dia1["resumo"]
    assert r1["situacoes"] == r0["situacoes"] | {"SEM_SINTOMAS": 4, "DATA_PREENCHIDA": 1}
    assert r0["situacoes"]["SEM_SINTOMAS"] == 0 and r0["situacoes"]["DATA_PREENCHIDA"] == 0

    # S3: the txt
    txt = (tmp / "k12_a" / "CONFERIR_2026-11-12.txt").read_text(encoding="utf-8")
    assert "MARROM (a célula) — 4 item(ns)" in txt and "LINHAS DE 2026 SEM DATA SINTOMAS: 4, das quais 1 confirmada(s)." in txt
    lista = txt.split("\nMARROM — 4 item(ns)\n")[1].split("\n\n")[0].splitlines()[1:]
    assert len(lista) == 4 and lista[0].startswith(f"linha {alvos['c']} |") and "| CONFIRMADO |" in lista[0]
    assert sum("CONFIRMADO" in t for t in lista) == 1 and all(L.COL_DT_SIN in t for t in lista)
    assert [int(t.split()[1]) for t in lista[1:]] == sorted([alvos["b"], alvos["d"], r_nova])
    assert sum(t.endswith("a ficha do e-SUS também está sem a data de início dos sintomas") for t in lista) == 3
    assert sum(t.endswith("número fora da exportação do e-SUS") for t in lista) == 1
    assert sum(t.startswith(f"linha {alvos['a']} |") and L.COL_DT_SIN in t and "planilha: (em branco)" in t and "agora: " in t
               for t in txt.splitlines()) == 1
    assert not any(t.startswith(f"linha {alvos['e']} |") for t in txt.splitlines())

    # S4: the summary; all zero in the intact scenario
    assert r1["data_sintomas"] == {"preenchidas_pelo_esus": 1, "em_branco": 4, "em_branco_confirmadas": 1}
    assert r0["data_sintomas"] == {"preenchidas_pelo_esus": 0, "em_branco": 0, "em_branco_confirmadas": 0}

    # S5: the 6-column sheet, values and colours of the symptom-date cells
    w6 = openpyxl.load_workbook(tmp / "k12_a" / "BI_mpox_integra_2026-11-12.xlsx")["DADOS BI"]
    k_sin = GB.COLUNAS_INTEGRA.index(L.COL_DT_SIN) + 1
    for r in range(1, ws.max_row + 1):
        assert [w6.cell(r, k).value for k in range(1, 7)] == [ws.cell(r, ix[c]).value for c in GB.COLUNAS_INTEGRA], r
    assert all(cor(w6.cell(r, k_sin)) == cor(ws.cell(r, j_sin)) for r in [alvos[q] for q in "abcde"] + [r_nova])

    # S6: day 2 on the output of day 1: nothing filled again, the same four warnings
    r2 = _rodar(["--rodada", "2026-11-13", "--esus", str(esus), "--gal", str(cen["gal"]), "--bi", str(sa), "--saida", str(tmp / "k12_b"),
                 "--anterior", str(tmp / "k12_a" / "espelho_2026-11-12.json")])
    assert r2["data_sintomas"] == {"preenchidas_pelo_esus": 0, "em_branco": 4, "em_branco_confirmadas": 1}
    assert r2["situacoes"]["DATA_PREENCHIDA"] == 0 and r2["situacoes"]["SEM_SINTOMAS"] == 4 and r2["linhas_do_ano"]["novas"] == 0
    assert _valores(tmp / "k12_b" / "BI_mpox_completa_2026-11-13.xlsx") == _valores(sa)


# ----------------------------------------------------------------------------------------------- K13: format of the dates written
FMT = "dd/mm/yyyy"


def _formatos(cen, nome: str, variante: str, apagar: bool = False, tudo_texto: bool = False) -> Path:
    """The scenario sheet with both date columns formatted dd/mm/yyyy in every row, and the notification-date cell of the LAST
    row spoiled: 't' date typed as text (General); 'v' empty (General); 'h' with the format m/d/yyyy h:mm:ss."""
    wb = openpyxl.load_workbook(cen["bi"])
    ws, ix = wb["DADOS BI"], cen["ix"]
    for r in range(2, ws.max_row + 1):
        for col in L.DATAS:
            c = ws.cell(r, ix[col])
            if isinstance(c.value, dt.datetime):
                c.number_format = FMT
                if tudo_texto and col == L.COL_DT_NOT:
                    c.value, c.number_format = c.value.strftime("%d/%m/%Y"), "General"
    c = ws.cell(cen["ultima"], ix[L.COL_DT_NOT])
    if variante == "t" and not tudo_texto:
        c.value, c.number_format = c.value.strftime("%d/%m/%Y"), "General"
    elif variante == "v":
        c.value, c.number_format = None, "General"
    elif variante == "h":
        c.number_format = "m/d/yyyy h:mm:ss"
    if apagar:
        ws.cell(cen["L"][94], ix[L.COL_DT_NOT]).value = None
        ws.cell(cen["L"][104], ix[L.COL_DT_SIN]).value = None
    bi = cen["tmp"] / f"bi_{nome}.xlsx"
    wb.save(bi)
    return bi


def test_k13_formato_das_datas_escritas(cen, dia1):
    """Criterion written before the code (2026-12-03, "Programa do BI, versão 0.1.4", F1-F5)."""
    tmp, ix, u = cen["tmp"], cen["ix"], cen["ultima"]
    j_not, j_sin = ix[L.COL_DT_NOT], ix[L.COL_DT_SIN]
    base = ["--rodada", "2026-11-12", "--esus", str(cen["esus1"]), "--gal", str(cen["gal"])]
    ref = openpyxl.load_workbook(dia1["saida"] / "BI_mpox_completa_2026-11-12.xlsx")["DADOS BI"]
    assert ref.cell(u + 1, j_not).number_format != FMT            # the plain scenario has another format: FMT comes from the sheet
    for v in "tvh":
        bi = _formatos(cen, f"fmt_{v}", v)
        r = _rodar(base + ["--bi", str(bi), "--saida", str(tmp / f"k13_{v}")])
        ws = openpyxl.load_workbook(tmp / f"k13_{v}" / "BI_mpox_completa_2026-11-12.xlsx")["DADOS BI"]
        ent = openpyxl.load_workbook(bi)["DADOS BI"]
        assert ws.max_row == ref.max_row == u + 11
        for n in range(u + 1, ws.max_row + 1):                    # F1
            for j in (j_not, j_sin):
                assert ws.cell(n, j).number_format == FMT and ws.cell(n, j).value == ref.cell(n, j).value is not None, (v, n, j)
        a, b = ws.cell(u, j_not), ent.cell(u, j_not)              # F2
        assert (a.value, a.number_format) == (b.value, b.number_format), v
        esperado = {"formato_escrito": FMT, "celulas_de_data_com_outro_formato": int(v == "h"), "celulas_com_texto_no_lugar_da_data": int(v == "t")}
        assert r["datas_formato"][L.COL_DT_NOT] == esperado, v     # F5
        # the base scenario has ONE planted text in the symptom-date column ("data plantada invalida", make_fixtures_bi.py)
        assert r["datas_formato"][L.COL_DT_SIN] == {"formato_escrito": FMT, "celulas_de_data_com_outro_formato": 0, "celulas_com_texto_no_lugar_da_data": 1}
        w6 = openpyxl.load_workbook(tmp / f"k13_{v}" / "BI_mpox_integra_2026-11-12.xlsx")["DADOS BI"]
        assert all(w6.cell(n, k).number_format == FMT for n in range(u + 1, ws.max_row + 1)
                   for k in (GB.COLUNAS_INTEGRA.index(L.COL_DT_NOT) + 1, GB.COLUNAS_INTEGRA.index(L.COL_DT_SIN) + 1))

    # F3: with the last row spoiled, a completed notification date and a filled symptom date also get the column format
    bi = _formatos(cen, "fmt_t_apagar", "t", apagar=True)
    r = _rodar(base + ["--bi", str(bi), "--saida", str(tmp / "k13_apagar")])
    ws = openpyxl.load_workbook(tmp / "k13_apagar" / "BI_mpox_completa_2026-11-12.xlsx")["DADOS BI"]
    bege = GB.SIT["DATA_PREENCHIDA"][0]
    for c, esperada in ((ws.cell(cen["L"][94], j_not), cen["reg"][94]["notif"]), (ws.cell(cen["L"][104], j_sin), cen["reg"][104]["sint"])):
        assert c.value.date() == esperada and c.number_format == FMT and cor(c) == bege
    assert r["situacoes"]["DATA_PREENCHIDA"] == 2

    # F4: a column with no date-formatted cell at all (every date typed as text): the default format
    bi = _formatos(cen, "fmt_texto", "t", tudo_texto=True)
    r = _rodar(base + ["--bi", str(bi), "--saida", str(tmp / "k13_texto")])
    ws = openpyxl.load_workbook(tmp / "k13_texto" / "BI_mpox_completa_2026-11-12.xlsx")["DADOS BI"]
    assert GB.FORMATO_DATA_PADRAO == FMT and r["linhas_do_ano"]["novas"] == 11
    assert all(ws.cell(n, j_not).number_format == FMT and isinstance(ws.cell(n, j_not).value, dt.datetime) for n in range(u + 1, ws.max_row + 1))
    assert r["datas_formato"][L.COL_DT_NOT] == {"formato_escrito": FMT, "celulas_de_data_com_outro_formato": 0, "celulas_com_texto_no_lugar_da_data": u - 1}


# ---------------------------------------------------------------- K14 (2026-12-08, 0.1.5): rows from 2026 to the year of the run
N27 = {"n1": "262300009001", "n2": "262300009002", "n3": "262300009003", "n4": "262300009004", "n5": "262300009005"}
R26, R27, R27B = "2026-12-30", "2027-01-05", "2027-01-06"
NUM_2028 = 262399999998


def _rodar_com(mod, args: list[str]) -> dict:
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()) as buf:
        assert mod.main([str(x) for x in args]) == 0
    out = buf.getvalue()
    return json.loads(out[out.index("{"):out.rindex("}") + 1])


def _ultima(ws) -> int:
    return max(r for r in range(2, ws.max_row + 1) if any(ws.cell(r, j).value is not None for j in range(1, 37)))


def _esus_2027(cen, nome: str, mun_n1: str) -> Path:
    """The e-SUS export of the scenario plus five invented records: n1 (2027, confirmed), n2 (2027, open), n3 (notified in 2028),
    n4 (the person of record 59, of December 2026, notified again 45 days later) and n5 (the person of record 14, 301 days later)."""
    wb = openpyxl.load_workbook(cen["esus1"])
    ws = wb.active
    ix = {c.value: j for j, c in enumerate(ws[1], 1)}
    ncol = ws.max_column

    def nova(chave: str, modelo: int, notif: dt.date, cpf=None, classe=None, mun=None):
        r = ws.max_row + 1
        for j in range(1, ncol + 1):
            ws.cell(r, j).value = ws.cell(modelo + 2, j).value
        ws.cell(r, ix["NU_NOTIFIC"]).value = int(N27[chave])
        ws.cell(r, ix["DT_NOTIFIC"]).value = dt.datetime.combine(notif, dt.time())
        ws.cell(r, ix["DT_SIN_PRI"]).value = dt.datetime.combine(notif - dt.timedelta(days=2), dt.time())
        ws.cell(r, ix["CLASSI_FIN"]).value = classe
        if cpf is not None:                                    # another person: own CPF and name
            ws.cell(r, ix["CPF"]).value = cpf
            ws.cell(r, ix["NM_PACIENT"]).value = f"PESSOA INVENTADA DE {chave.upper().replace('N', 'JANEIRO ')}"
        if mun is not None:
            ws.cell(r, ix["ID_MN_RESI"]).value = int(mun)

    nova("n1", 29, dt.date(2027, 1, 3), cpf_valido(2001), 1, mun_n1)
    nova("n2", 29, dt.date(2027, 1, 4), cpf_valido(2002), None)
    nova("n3", 29, dt.date(2028, 2, 1), cpf_valido(2003), 1)
    nova("n4", 59, dt.date(2027, 1, 20), None, 1)
    nova("n5", 14, dt.date(2027, 1, 10), None, 1)
    saida = cen["tmp"] / f"esus_2027_{nome}.xlsx"
    wb.save(saida)
    return saida


def montar_2027(cen, nome: str, gerador=None) -> dict:
    """The scenario of January 2027 (criterion Y2-Y7, 2026-12-08): a run of 2026 (by `gerador`, default the current one)
    whose sheet was pasted and whose memory was kept; the sheet of January = that sheet plus one row typed with a date of 2028;
    two e-SUS exports with records of 2027 and 2028 (in the second, the residence of n1 changed) and a second GAL export in
    which the person of n2 is Detectável. A plain function, so that other tools can write the same files."""
    tmp, ix = cen["tmp"], cen["ix"]
    s26 = tmp / f"{nome}_2026"
    _rodar_com(gerador or GB, ["--rodada", R26, "--esus", cen["esus1"], "--gal", cen["gal"], "--bi", cen["bi"], "--saida", s26])
    wb = openpyxl.load_workbook(s26 / f"BI_mpox_completa_{R26}.xlsx")
    ws = wb["DADOS BI"]
    ult = _ultima(ws)
    for j in range(1, 37):
        ws.cell(ult + 1, j).value = ws.cell(cen["L"][94], j).value
    ws.cell(ult + 1, 1).value = NUM_2028
    ws.cell(ult + 1, ix[L.COL_DT_NOT]).value = dt.datetime(2028, 3, 1)
    bi = tmp / f"{nome}_bi_2027.xlsx"
    wb.save(bi)
    muns = [c for c, _ in L.municipios_ce() if c != "230440"]
    gal_b = tmp / f"{nome}_gal_2027b.csv"
    linha = ";".join(["260000099002", "Pessoa Inventada De Janeiro 2", cpf_valido(2002), "", "01/02/1990", "Masculino", "CE", "Detectável", "06/01/2027"])
    gal_b.write_text(cen["gal"].read_text(encoding="latin-1") + linha + "\n", encoding="latin-1")
    return dict(s26=s26, memoria=s26 / f"espelho_{R26}.json", bi=bi, ult=ult + 1, esus_a=_esus_2027(cen, f"{nome}_a", muns[10]),
                esus_b=_esus_2027(cen, f"{nome}_b", muns[11]), gal_b=gal_b)


def segunda_de_2027(cen, c27: dict, nome: str, saida1: Path) -> Path:
    """The sheet of the second run of 2027: the output of the first, with the notification date of the row of n5 erased."""
    wb = openpyxl.load_workbook(saida1 / f"BI_mpox_completa_{R27}.xlsx")
    ws = wb["DADOS BI"]
    r5 = next(r for r in range(2, ws.max_row + 1) if str(ws.cell(r, 1).value) == N27["n5"])
    ws.cell(r5, cen["ix"][L.COL_DT_NOT]).value = None
    bi = cen["tmp"] / f"{nome}_bi_2027b.xlsx"
    wb.save(bi)
    return bi


def _txt(p: Path) -> list[str]:
    return p.read_text(encoding="utf-8").splitlines()[1:]          # without the line that carries the time


def checar_2027(cen, nome: str, gerador_2026=None) -> None:
    """Y2-Y6 on the scenario of January 2027; `gerador_2026` is the generator that makes the run of 2026 and its memory."""
    tmp, ix = cen["tmp"], cen["ix"]
    c27 = montar_2027(cen, nome, gerador_2026)
    base = ["--esus", c27["esus_a"], "--gal", cen["gal"], "--bi", c27["bi"], "--anterior", c27["memoria"]]
    r27 = _rodar_com(GB, ["--rodada", R27, *base, "--saida", tmp / f"{nome}_2027"])                     # Y2: the memory of 0.1.4 is accepted
    r26 = _rodar_com(GB, ["--rodada", "2026-12-31", *base, "--saida", tmp / f"{nome}_controle"])        # same inputs, run dated 2026
    assert (r27["ano"], r27["ano_fim"], r26["ano"], r26["ano_fim"]) == (2026, 2027, 2026, 2026)
    ult = c27["ult"]
    ent = _celulas(c27["bi"])
    s27, s26 = _celulas(tmp / f"{nome}_2027" / f"BI_mpox_completa_{R27}.xlsx"), _celulas(tmp / f"{nome}_controle" / "BI_mpox_completa_2026-12-31.xlsx")
    assert s27[:ult] == s26[:ult]                                  # Y2: the rows of the sheet get the treatment of a run of 2026
    ws = openpyxl.load_workbook(tmp / f"{nome}_2027" / f"BI_mpox_completa_{R27}.xlsx")["DADOS BI"]
    assert r26["linhas_do_ano"]["novas"] == 0 and r27["linhas_do_ano"]["novas"] == 3
    assert [str(ws.cell(ult + k, 1).value) for k in (1, 2, 3)] == [N27["n1"], N27["n2"], N27["n5"]] and _ultima(ws) == ult + 3
    assert [ws.cell(ult + k, ix[L.COL_DT_NOT]).value.date() for k in (1, 2, 3)] == [dt.date(2027, 1, 3), dt.date(2027, 1, 4), dt.date(2027, 1, 10)]
    assert [ws.cell(ult + k, ix[L.COL_CLASSE]).value for k in (1, 2, 3)] == [CONF, INV, CONF]
    assert all(cor(ws.cell(ult + k, 1)) == GB.SIT["NOVA"][0] for k in (1, 2, 3))
    n_fora = 0
    for r in range(2, ult + 1):                                    # Y2: nothing changes in a row of another year
        d = ent[r - 1][ix[L.COL_DT_NOT] - 1][0]
        if not isinstance(d, dt.datetime) or d.year != 2026:
            assert s27[r - 1] == ent[r - 1], r
            n_fora += 1
    assert n_fora > 90
    numeros = {str(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)}
    assert N27["n3"] not in numeros and N27["n4"] not in numeros   # Y3 (notified in 2028) and Y5 (second record within 90 days)
    assert [c[0] for c in s27[ult - 1]] == [c[0] for c in ent[ult - 1]] and s27[ult - 1][0][1] == "" and ent[ult - 1][0][0] == NUM_2028   # Y3
    assert s27[ult - 1][ix[L.COL_DT_NOT] - 1][0] == dt.datetime(2028, 3, 1)
    txt27 = (tmp / f"{nome}_2027" / f"CONFERIR_{R27}.txt").read_text(encoding="utf-8")
    txt26 = (tmp / f"{nome}_controle" / "CONFERIR_2026-12-31.txt").read_text(encoding="utf-8")
    assert r27["nao_entraram_por_segunda_ficha"] == r26["nao_entraram_por_segunda_ficha"] + 1      # Y5
    assert f"notificação {N27['n4']} de 20/01/2027" in txt27.split("QUE NÃO ENTRARAM")[1]
    for trecho in ("Data de notificação de 2026 a 2027.", "ficha de 2026 a 2027 no e-SUS", "LINHAS DE 2026 A 2027 SEM DATA SINTOMAS",   # Y6
                   "NOTIFICAÇÕES DO e-SUS DE 2026 A 2027 QUE NÃO ENTRARAM"):
        assert trecho in txt27 and trecho not in txt26, trecho
    for trecho in ("Data de notificação em 2026.", "ficha de 2026 no e-SUS", "LINHAS DE 2026 SEM DATA SINTOMAS", "NOTIFICAÇÕES DO e-SUS DE 2026 QUE NÃO ENTRARAM"):
        assert trecho in txt26 and trecho not in txt27, trecho
    mem = json.loads((tmp / f"{nome}_2027" / f"espelho_{R27}.json").read_text(encoding="utf-8"))
    assert mem["ano"] == 2026 and {N27["n1"], N27["n2"], N27["n5"], cen["reg"][94]["num"]} <= set(mem["registros"]) and N27["n3"] not in mem["registros"]

    # Y4: second run of 2027, with the sheet and the memory of the first
    bi_b = segunda_de_2027(cen, c27, nome, tmp / f"{nome}_2027")
    r2 = _rodar_com(GB, ["--rodada", R27B, "--esus", c27["esus_b"], "--gal", c27["gal_b"], "--bi", bi_b, "--anterior", tmp / f"{nome}_2027" / f"espelho_{R27}.json",
                         "--saida", tmp / f"{nome}_2027b"])
    w2 = openpyxl.load_workbook(tmp / f"{nome}_2027b" / f"BI_mpox_completa_{R27B}.xlsx")["DADOS BI"]
    assert [str(w2.cell(ult + k, 1).value) for k in (1, 2, 3)] == [N27["n1"], N27["n2"], N27["n5"]] and r2["linhas_do_ano"]["novas"] == 0
    assert cor(w2.cell(ult + 1, ix[L.COL_MUN])) == GB.SIT["ESUS_MUDOU"][0] and w2.cell(ult + 1, ix[L.COL_MUN]).value != ws.cell(ult + 1, ix[L.COL_MUN]).value
    assert w2.cell(ult + 2, ix[L.COL_CLASSE]).value == CONF and cor(w2.cell(ult + 2, ix[L.COL_CLASSE])) == GB.SIT["CLASSIF_ATUALIZADA"][0]
    assert w2.cell(ult + 3, ix[L.COL_DT_NOT]).value.date() == dt.date(2027, 1, 10) and cor(w2.cell(ult + 3, ix[L.COL_DT_NOT])) == GB.SIT["DATA_PREENCHIDA"][0]
    assert (r2["situacoes"]["ESUS_MUDOU"], r2["situacoes"]["CLASSIF_ATUALIZADA"], r2["situacoes"]["DATA_PREENCHIDA"]) == (1, 1, 1)
    assert r2["linhas_do_ano"]["sem_data_completadas"] == 1
    mem2 = json.loads((tmp / f"{nome}_2027b" / f"espelho_{R27B}.json").read_text(encoding="utf-8"))
    anos = {v["dt_not"][:4] for v in mem2["registros"].values() if v["dt_not"]}
    assert mem2["ano"] == 2026 and anos == {"2026", "2027"}


def test_k14_rodadas_de_2027(cen):
    """Criterion written before the code (2026-12-08, "Programa do BI, versão 0.1.5", Y2-Y6)."""
    checar_2027(cen, "k14")


def test_k14_rodada_sem_data_no_nome_ou_antes_do_primeiro_ano_para(cen):
    for rodada, trecho in (("teste", "não começa por uma data"), ("2025-12-31", "antes de 2026")):
        with pytest.raises(SystemExit) as e:
            GB.main(["--rodada", rodada, "--esus", str(cen["esus1"]), "--gal", str(cen["gal"]), "--bi", str(cen["bi"]), "--saida", str(cen["tmp"] / "k14_para")])
        assert trecho in str(e.value) and not (cen["tmp"] / "k14_para").exists()
