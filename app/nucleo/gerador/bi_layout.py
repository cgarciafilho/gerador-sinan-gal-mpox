"""Layout of the BI sheet of the IntegraSUS mpox panel ("DADOS BI", 36 columns) and the closed lists of labels the
generator accepts. Imported by the generator, the test fixtures and the tests.

Nothing here was read from a cell of a person: column names and labels with 10+ rows come from a structure count of the
sheet made on 2026-11-12, municipality and state names from IBGE, and the rest are guesses of labels not seen
(GUESS below): a guess that does not exist in the file has no effect.
"""
from __future__ import annotations

import json
import re
import unicodedata
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
COLUNAS_FILE = HERE / "colunas_bi_2026-11-12.txt"
COLUNAS_BI = [ln for ln in COLUNAS_FILE.read_text(encoding="utf-8").splitlines() if ln.strip() and not ln.startswith("#")]
assert len(COLUNAS_BI) == 36

COL_NOTIF = COLUNAS_BI[0]
COL_MUN, COL_CLASSE, COL_IDADE, COL_DT_SIN, COL_UF, COL_SEXO = COLUNAS_BI[1:7]
SINTOMAS = COLUNAS_BI[7:30]
COL_ORIENTA, COL_HIV, COL_DT_NOT = COLUNAS_BI[30:33]
ISTS = COLUNAS_BI[33:36]
DATAS = [COL_DT_SIN, COL_DT_NOT]
CATEGORICAS = [c for c in COLUNAS_BI if c not in (COL_NOTIF, *DATAS)]        # 33 columns, all through the released list
assert len(SINTOMAS) == 23 and len(CATEGORICAS) == 33


def slug(col: str) -> str:
    """Name of the category list of a column."""
    s = unicodedata.normalize("NFKD", col).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"[^a-z0-9]+", "_", s).strip("_") + "_cat"


CAT = {c: slug(c) for c in CATEGORICAS}

# label -> category. Labels marked SEEN had 10+ rows in the count; PUBLIC come from the panel's public CSV; GUESS not seen.
CLASSES = {
    "Descartado": "descartado",                                      # SEEN
    "Confirmado (Laboratorialmente)": "confirmado_laboratorial",     # SEEN
    "Perda de seguimento": "perda_seguimento",                       # SEEN
    "EM-INVESTIGACAO": "em_investigacao",                            # SEEN
    "Exclusão": "exclusao",                                          # SEEN
    "Provável": "provavel",                                          # GUESS (the public CSV has "Prováveis")
    "Caso provável": "provavel",                                     # GUESS
    "Suspeito": "suspeito",                                          # GUESS
    "Confirmado": "confirmado",                                      # GUESS
    "Confirmado (Clínico-epidemiológico)": "confirmado_clinico_epidemiologico",   # GUESS
    "Confirmado (Clínico epidemiológico)": "confirmado_clinico_epidemiologico",   # GUESS
    "Confirmado (Clinicamente)": "confirmado_clinico",               # GUESS
    "Em investigação": "em_investigacao",                            # GUESS
    "Não classificável": "nao_classificavel",                        # GUESS
    "Inconclusivo": "inconclusivo",                                  # GUESS
    "Ignorado": "ignorado",                                          # GUESS
}
SEXOS = {"Masculino": "masculino", "Feminino": "feminino",           # SEEN
         "Ignorado": "ignorado",                                     # PUBLIC
         "Indefinido": "ignorado", "Não informado": "ignorado", "M": "masculino", "F": "feminino", "I": "ignorado"}  # GUESS
MARCA = {"Checked": "checked", "Unchecked": "unchecked"}             # SEEN, the 23 symptom columns
ORIENTACOES = {"Heterossexual": "heterossexual", "Ignorado": "ignorado", "Homossexual": "homossexual",
               "Bissexual": "bissexual", "Outra": "outra", "Não se aplica": "nao_se_aplica"}     # SEEN (all six)
HIVS = {"Não": "nao", "Ignorado": "ignorado", "Sim": "sim"}          # SEEN (all three)
SIM_NAO = {"Não": "nao", "Ignorado": "ignorado", "Sim": "sim"}       # SEEN in "IST 2" (case variants collapse on matching)
DOENCAS_IST = {                                                      # "Sífilis" SEEN; the rest GUESS, names of the public form
    "Sífilis": "sifilis", "Clamídia": "clamidia", "Gonorreia": "gonorreia", "Herpes genital": "herpes_genital",
    "Herpes": "herpes", "Cancro mole": "cancro_mole", "Donovanose": "donovanose", "Linfogranuloma": "linfogranuloma",
    "Linfogranuloma venéreo": "linfogranuloma", "Mycoplasma genitalium": "mycoplasma_genitalium", "HPV": "hpv",
    "HTLV": "htlv", "Tricomoníase": "tricomoniase", "Verruga genital": "verruga_genital", "DIP": "dip",
    "Outras": "outras", "Outra": "outras", "Outros": "outras", "Hepatite B": "hepatite_b", "Hepatite C": "hepatite_c",
}
IDADES = {str(i): str(i) for i in range(0, 131)}                     # whole years only


def municipios_ce() -> list[tuple[str, str]]:
    """[(ibge6, name)] of the 184 municipalities of Ceará (IBGE localidades API, file kept in _externo/ibge)."""
    d = json.loads((ROOT / "_externo/ibge/municipios_ce.json").read_text(encoding="utf-8"))
    return sorted((str(m["id"])[:6], m["nome"]) for m in d)


def codigo7() -> dict[str, str]:
    """{ibge6: ibge7} (the 7th digit is a check digit, it cannot be derived by appending a zero)."""
    d = json.loads((ROOT / "_externo/ibge/municipios_ce.json").read_text(encoding="utf-8"))
    return {str(m["id"])[:6]: str(m["id"]) for m in d}


def estados() -> list[tuple[str, str, str]]:
    """[(code2, sigla, name)] of the 27 states (IBGE localidades API, downloaded 2026-11-12)."""
    d = json.loads((ROOT / "_externo/ibge/estados.json").read_text(encoding="utf-8"))
    return sorted((str(e["id"]), e["sigla"], e["nome"]) for e in d)


def variantes_municipio(c6: str, c7: str, nome: str) -> list[str]:
    """Spellings accepted for one municipality cell. The real format was not seen when the list was written (only lengths)."""
    return [nome, f"{c6} {nome}", f"{c7} {nome}", f"{c6} - {nome}", f"{c6}-{nome}", f"{c6}{nome}", f"{nome} - CE",
            f"{nome}-CE", f"{nome}/CE", f"{nome} (CE)", f"{nome} CE", c6, c7]
