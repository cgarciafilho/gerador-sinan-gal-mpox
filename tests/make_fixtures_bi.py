"""SYNTHETIC pair for the BI routine: an e-SUS Sinan mpox export (xlsx, 149 columns, as the real B04 of 2026-11-11/12)
and a BI sheet ("DADOS BI", 36 columns) derived from it by KNOWN rules, plus a legacy block without notification number,
trailing empty rows and a second sheet. Every value is invented. Used by the tests.

The rules below are the truth of the FIXTURE only (so that the generator can be checked against something known);
they say nothing about how the real sheet is filled.
"""
from __future__ import annotations

import csv
import datetime as dt
import random
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bi_layout as L  # noqa: E402
from make_fixtures import COLUNAS_REAIS, make  # noqa: E402

FALTA = "OPORTUNIDADE_ENCERRAMENTO"
CLASSE_REGRA = {"1": "Confirmado (Laboratorialmente)", "2": "Descartado", "3": "Provável", "5": "Exclusão",
                "6": "Perda de seguimento", "8": "Descartado", "": "EM-INVESTIGACAO"}
SEXO_REGRA = {"1": "Masculino", "2": "Feminino", "9": "Ignorado"}
ORIENTA_REGRA = {"1": "Heterossexual", "2": "Homossexual", "3": "Bissexual", "7": "Outra", "9": "Ignorado"}
HIV_REGRA = {"1": "Sim", "2": "Não", "9": "Ignorado", "3": "Ignorado"}
# symptom code of the e-SUS field SINTOMA -> BI column (invented pairing; 8-digit codes shaped like the real field)
SINT_REGRA = {"10040882": L.SINTOMAS[2], "10016558": L.SINTOMAS[0], "10061364": L.SINTOMAS[18], "10063630": L.SINTOMAS[21]}
# planted values that must never leave: typed by mistake into cells of the BI sheet
PLANTADOS_BI = ["ZULMIRA QUEIROZ PLANTADA", "JOSEFINA PLANTADA BEZERRA", "(85) 90000-0004", "TRINTA E DOIS ANOS PLANTADO",
                "RUA DAS PLANTADAS 99", "OBSERVACAO PLANTADA DA EQUIPE"]
MUN_FORA = "Mossoró"          # municipality of another state: not in the released list


def _cel(col: str, v: str):
    """e-SUS cell as Excel stores it: dates as dates, pure-digit codes as numbers (the real file has NU_NOTIFIC numeric)."""
    if v == "":
        return None
    try:
        d, m, a = v.split("/")
        return dt.datetime(int(a), int(m), int(d))
    except ValueError:
        pass
    if col not in ("CPF", "ID_CNS_SUS", "NU_TELEFON", "TEL_CONT", "NU_CEP", "SINTOMA") and v.isdigit() and not v.startswith("0"):
        return int(v)
    return v


def make_par(pasta: Path, n: int = 80, legado: int = 30, seed: int = 12) -> dict:
    """Writes pasta/esus/mpox_esus_sinan_teste.xlsx and pasta/bi/mpox_bi_teste.xlsx. Returns the truth."""
    rnd = random.Random(seed)
    muns = L.municipios_ce()
    c7 = L.codigo7()
    base = pasta / "gerada" / "base.csv"
    verdade = make(base, n=n)
    with open(base, encoding="utf-8-sig", newline="") as fh:
        linhas = list(csv.reader(fh, delimiter=";"))
    cab, rows = linhas[0][:150], [r[:150] for r in linhas[1:]]
    assert cab == COLUNAS_REAIS
    ix = {c: cab.index(c) for c in ("NU_NOTIFIC", "DT_NOTIFIC", "DT_SIN_PRI", "DT_NASC", "NU_IDADE_N", "CS_SEXO", "CLASSI_FIN",
                                    "CO_UF_RES", "ID_MN_RESI", "ORIENTA_SEXUAL", "HIV", "SINTOMA", "STATUS")}
    numeros, registros = [], []
    for i, r in enumerate(rows):
        num = f"2623{i:08d}"                                    # 12 digits, as the real numbers
        ano = [2022, 2023, 2024, 2025, 2026][i % 5]
        notif = dt.date(ano, 1 + i % 12, 1 + i % 27)
        sint = notif - dt.timedelta(days=i % 9)
        idade = 18 + (i * 7) % 60
        nasc = dt.date(notif.year - idade, notif.month, notif.day) - dt.timedelta(days=40)
        classe = ["1", "2", "2", "3", "5", "6", "8", ""][i % 8]
        mun6, mun_nome = muns[(i * 13) % len(muns)]
        fora = i % 20 == 7                                      # resident of another state
        cods = [c for k, c in enumerate(SINT_REGRA) if (i >> k) & 1]
        r[ix["NU_NOTIFIC"]] = num
        r[ix["DT_NOTIFIC"]] = notif.strftime("%d/%m/%Y")
        r[ix["DT_SIN_PRI"]] = sint.strftime("%d/%m/%Y")
        r[ix["DT_NASC"]] = nasc.strftime("%d/%m/%Y")
        r[ix["NU_IDADE_N"]] = str(idade)
        r[ix["CS_SEXO"]] = ["1", "2", "1", "9"][i % 4]
        r[ix["CLASSI_FIN"]] = classe
        r[ix["CO_UF_RES"]] = "24" if fora else "23"
        r[ix["ID_MN_RESI"]] = "240800" if fora else mun6
        r[ix["ORIENTA_SEXUAL"]] = ["1", "2", "3", "7", "9"][i % 5]
        r[ix["HIV"]] = ["1", "2", "9", "3"][i % 4]
        r[ix["SINTOMA"]] = ", ".join(cods)
        r[ix["STATUS"]] = "EM-INVESTIGACAO" if classe == "" else "ENCERRADA"
        numeros.append(num)
        registros.append(dict(i=i, num=num, notif=notif, sint=sint, idade=idade, classe=classe, mun6=mun6, mun_nome=mun_nome,
                              fora=fora, sexo=r[ix["CS_SEXO"]], orienta=r[ix["ORIENTA_SEXUAL"]], hiv=r[ix["HIV"]], cods=cods))

    j = cab.index(FALTA)
    cab149 = cab[:j] + cab[j + 1:]
    esus = pasta / "esus" / "mpox_esus_sinan_teste.xlsx"
    esus.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "B04 - MPOX_teste"
    ws.append(cab149)
    for r in rows:
        ws.append([_cel(c, v) for c, v in zip(cab149, r[:j] + r[j + 1:])])
    wb.save(esus)
    # the same records as the CSV export of 2026-11-13 (150 columns, ';', utf-8 with BOM, dates dd/mm/yyyy)
    esus_csv = esus.with_suffix(".csv")
    with open(esus_csv, "w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh, delimiter=";").writerows([cab] + rows)

    # ---- BI sheet: legacy block first (no number), then the e-SUS records, some left out, some edited by hand
    fora_do_bi = {g["num"] for g in registros if g["i"] % 10 == 9}        # 10% of the e-SUS records are not in the BI
    editados = {g["num"] for g in registros if g["i"] % 11 == 3}          # class typed differently from the rule (spread over the codes)
    bi_rows, verdade_bi = [], []
    for k in range(legado):
        d = dt.datetime(2022, 7 + k % 5, 1 + k % 27)
        row = {c: None for c in L.COLUNAS_BI}
        row.update({L.COL_MUN: f"{muns[k][0]} {muns[k][1]}", L.COL_CLASSE: ["Descartado", "Confirmado (Laboratorialmente)",
                    "Perda de seguimento"][k % 3], L.COL_IDADE: 20 + k, L.COL_DT_SIN: d - dt.timedelta(days=3), L.COL_UF: "Ceará",
                    L.COL_SEXO: ["Masculino", "Feminino"][k % 2], L.COL_ORIENTA: "Ignorado", L.COL_HIV: "Não",
                    L.COL_DT_NOT: d, L.ISTS[1]: ["Não", "NÃO", "Ignorado"][k % 3]})
        for s in L.SINTOMAS:
            row[s] = "Checked" if (k + len(s)) % 3 == 0 else "Unchecked"
        bi_rows.append(row)
        verdade_bi.append(dict(num=None))
    for g in registros:
        if g["num"] in fora_do_bi:
            continue
        classe = CLASSE_REGRA[g["classe"]]
        if g["num"] in editados:
            classe = "Descartado" if classe != "Descartado" else "Exclusão"
        fmt = g["i"] % 4                                             # spelling variants of the municipality cell
        mun = [f"{g['mun6']} {g['mun_nome']}", g["mun_nome"].upper(), f"{g['mun_nome']} - CE", f"{c7[g['mun6']]} {g['mun_nome']}"][fmt]
        row = {c: None for c in L.COLUNAS_BI}
        row.update({L.COL_NOTIF: int(g["num"]), L.COL_MUN: MUN_FORA if g["fora"] else mun, L.COL_CLASSE: classe,
                    L.COL_IDADE: g["idade"], L.COL_DT_SIN: dt.datetime.combine(g["sint"], dt.time()),
                    L.COL_UF: "Rio Grande do Norte" if g["fora"] else "Ceará", L.COL_SEXO: SEXO_REGRA[g["sexo"]],
                    L.COL_ORIENTA: ORIENTA_REGRA[g["orienta"]], L.COL_HIV: HIV_REGRA[g["hiv"]],
                    L.COL_DT_NOT: dt.datetime.combine(g["notif"], dt.time())})
        for s in L.SINTOMAS:
            row[s] = "Checked" if any(SINT_REGRA[c] == s for c in g["cods"]) else "Unchecked"
        bi_rows.append(row)
        verdade_bi.append(dict(num=g["num"], editado=g["num"] in editados))
    # a repeated notification (same number twice), as found in the real sheet
    rep = dict(bi_rows[legado + 1])
    bi_rows.append(rep)
    verdade_bi.append(dict(num=str(rep[L.COL_NOTIF]), repetida=True))
    # planted mistakes: person-like text typed into category cells, a phone, text in Idade, free text in IST
    alvo = legado + 4
    bi_rows[alvo][L.COL_CLASSE] = PLANTADOS_BI[0]
    bi_rows[alvo + 1][L.COL_MUN] = PLANTADOS_BI[4]
    bi_rows[alvo + 2][L.COL_IDADE] = PLANTADOS_BI[3]
    bi_rows[alvo + 3][L.ISTS[0]] = PLANTADOS_BI[2]
    bi_rows[alvo + 4][L.ISTS[2]] = PLANTADOS_BI[5]
    bi_rows[alvo + 5][L.COL_SEXO] = PLANTADOS_BI[1]
    bi_rows[alvo + 6][L.COL_DT_SIN] = "data plantada invalida"
    bi_rows[alvo + 7][L.ISTS[0]] = "Sífilis"

    bi = pasta / "bi" / "mpox_bi_teste.xlsx"
    bi.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DADOS BI"
    ws.append(L.COLUNAS_BI)
    for row in bi_rows:
        ws.append([row[c] for c in L.COLUNAS_BI])
    for _ in range(40):                                              # formatted empty rows below the data, as in the real file
        ws.append([None] * len(L.COLUNAS_BI))
    ws2 = wb.create_sheet("ANTIGA")                                  # older version of the sheet: must not be read
    ws2.append(L.COLUNAS_BI)
    for row in bi_rows[:10]:
        ws2.append([PLANTADOS_BI[1] if c == L.COL_CLASSE else row[c] for c in L.COLUNAS_BI])
    wb.save(bi)

    plantados = list(verdade["plantados"]) + PLANTADOS_BI + numeros + [MUN_FORA.upper()]
    return dict(esus=esus, esus_csv=esus_csv, bi=bi, n_esus=n, n_bi=len(bi_rows), legado=legado, numeros=numeros, fora_do_bi=fora_do_bi,
                editados=editados, registros=registros, verdade_bi=verdade_bi, plantados=plantados, alvo=alvo,
                idades_bi=[r[L.COL_IDADE] for r in bi_rows])


if __name__ == "__main__":
    v = make_par(Path(sys.argv[1]))
    print("esus:", v["esus"], "| bi:", v["bi"], "| linhas BI:", v["n_bi"])
