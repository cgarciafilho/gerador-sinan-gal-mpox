"""Rules of the BI sheet used by the generator (gerar_bi.py). One implementation per rule.
Classification table fixed on 2026-11-12; window, tie and GAL rule decided by the surveillance team on 2026-11-13.

The frames passed here carry: CLASSI_FIN, DT_NOTIFIC_d (timestamp), sinan_notif_id (any hashable id of the notification),
pessoa_id and the three person keys of LIG (normalised CPF, CNS and name|birth|sex).
"""
from __future__ import annotations

import pandas as pd

VAZIO = "(vazio)"
# BI label of each CLASSI_FIN code (the majority label in the sheet when the rule was fixed)
TABELA = {"1": "confirmado_laboratorial", "2": "descartado", "3": "provavel", "4": "em_investigacao", "5": "descartado",
          "6": "perda_seguimento", "8": "descartado", VAZIO: "em_investigacao"}
ABERTA = {VAZIO, "8"}                                             # the "no classification" set
LIG = ["pessoa_id_cpf", "pessoa_id_cns", "pessoa_id_nns"]          # person linkage: any of the three keys
SEXO = {"1": "masculino", "2": "feminino", "9": "ignorado"}
HIV = {"1": "sim", "2": "nao", "9": "ignorado"}                    # 3 and blank stay blank
DET, NDET = "Detectável", "Não Detectável"
JANELA = 90                                                       # days: same person within the window = same episode


def txt(s: pd.Series) -> pd.Series:
    return s.astype("object").where(s.notna(), VAZIO).astype(str)


def em(df: pd.DataFrame, ref: pd.DataFrame) -> pd.Series:
    m = pd.Series(False, index=df.index)
    for c in LIG:
        m |= df[c].isin(set(ref[c].dropna()))
    return m


def regra_tabela(es: pd.DataFrame) -> pd.Series:
    return txt(es["CLASSI_FIN"]).map(TABELA)


def regra_gal(es: pd.DataFrame, gal: pd.DataFrame) -> tuple[pd.Series, pd.Series, pd.Series]:
    """Classification by the e-SUS code, completed by the GAL for open records.
    Returns (label, person has Detectável, person has Não Detectável)."""
    det, nd = em(es, gal[gal["MPOX"] == DET]), em(es, gal[gal["MPOX"] == NDET])
    r = regra_tabela(es)
    aberta = txt(es["CLASSI_FIN"]).isin(ABERTA)
    r = r.mask(aberta & nd & ~det, "descartado").mask(aberta & det, "confirmado_laboratorial")
    return r, det, nd


def uma_por_episodio(es: pd.DataFrame, chaves_bi: set, janela: int = JANELA) -> pd.Series:
    """True for the records that stay: per person, the oldest of each run of notifications at most `janela` days after the
    record kept before; on the same date, the one already in the BI comes first."""
    fica = pd.Series(True, index=es.index)
    d = es.assign(_fora=~es["sinan_notif_id"].isin(chaves_bi))
    n = d["pessoa_id"].map(d["pessoa_id"].value_counts())
    for _, g in d[(n > 1) & d["pessoa_id"].notna()].groupby("pessoa_id"):
        ultimo = None
        for i, r in g.sort_values(["DT_NOTIFIC_d", "_fora"]).iterrows():
            if ultimo is not None and (r["DT_NOTIFIC_d"] - ultimo).days <= janela:
                fica[i] = False
            else:
                ultimo = r["DT_NOTIFIC_d"]
    return fica
