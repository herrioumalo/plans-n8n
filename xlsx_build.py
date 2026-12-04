"""Génère le classeur Excel (mêmes feuilles et même présentation que modele.xlsx).

Le fichier modele.xlsx (relevé de quantités PA26-096) sert uniquement de gabarit de présentation :
polices, bordures, largeurs, fusions, formats. Les valeurs sont remplacées, les couleurs de cellules supprimées
et toutes les polices mises en noir.
"""
import io
import os
from copy import copy

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string as CI
from openpyxl.utils import get_column_letter as L

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "modele.xlsx")
BLACK = "FF000000"
ROLE_LABEL = {"correction": "Couche de correction", "base": "Couche de base", "surface": "Couche de surface",
              "autre": "Couche"}
ROLE_ORDER = {"correction": 0, "base": 1, "surface": 2, "autre": 3}

# types de service (clés de `counts`) -> colonne du modèle, feuille AJUSTEMENT
AJ_MAP = {
    "P_AJ": "I", "R_AJ": "J", "CV_AJ": "J", "BV_AJ": "K", "BG_BCG": "P",
    "P_CGR": "U", "R_CTR": "V", "CV_CTR": "V", "BV_BCR": "W",
}


# ----------------------------------------------------------------- outils de style
class Stamper:
    """Copie la présentation (sans couleurs) d'une feuille du gabarit vers une nouvelle feuille."""

    def __init__(self, src, dst):
        self.src, self.dst = src, dst

    def style(self, dcol, drow, scol, srow):
        s = self.src[f"{scol}{srow}"]
        d = self.dst.cell(row=drow, column=dcol)
        f = s.font
        d.font = Font(name=f.name or "Calibri", sz=f.sz or 11, b=f.b, i=f.i, u=f.u, color=BLACK)
        d.border = copy(s.border)
        d.alignment = copy(s.alignment)
        d.number_format = s.number_format
        return d

    def col_dims(self, dcol, scol):
        sd = self.src.column_dimensions.get(scol)
        dd = self.dst.column_dimensions[L(dcol)]
        if sd is not None:
            if sd.width:
                dd.width = sd.width
            dd.hidden = bool(sd.hidden)

    def row_h(self, drow, srow):
        h = self.src.row_dimensions[srow].height
        if h:
            self.dst.row_dimensions[drow].height = h


def _thin_all():
    t = Side(style="thin")
    return Border(left=t, right=t, top=t, bottom=t)


def _sheet_view(src, dst):
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    if src.sheet_view.zoomScale:
        dst.sheet_view.zoomScale = src.sheet_view.zoomScale
    dst.page_setup.orientation = src.page_setup.orientation or "landscape"
    dst.page_setup.fitToWidth = 1
    dst.page_setup.fitToHeight = 0
    dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)


def _build_colmap(spec):
    """spec = liste de (lettre_source, répétitions) -> liste de lettres source par colonne destination."""
    out = []
    for item in spec:
        if isinstance(item, tuple):
            letters, n = item
            for _ in range(n):
                out.extend(letters)
        else:
            out.append(item)
    return out


def _range_letters(a, b):
    return [L(i) for i in range(CI(a), CI(b) + 1)]


def _arr_blocks(plans):
    """[(arr, première_ligne_index, dernière_ligne_index)] sur la liste triée."""
    blocks, i = [], 0
    while i < len(plans):
        j = i
        while j + 1 < len(plans) and plans[j + 1]["arr"] == plans[i]["arr"]:
            j += 1
        blocks.append((plans[i]["arr"], i, j))
        i = j + 1
    return blocks


def _put_arr(ws, st, col, first_row, plans, src_col, src_row):
    for arr, i, j in _arr_blocks(plans):
        r0, r1 = first_row + i, first_row + j
        for r in range(r0, r1 + 1):
            c = st.style(col, r, src_col, src_row)
            c.border = _thin_all()
        ws.cell(row=r0, column=col, value=arr)
        if r1 > r0:
            ws.merge_cells(start_row=r0, start_column=col, end_row=r1, end_column=col)


def _copy_header(st, colmap, rows, skip=None, values=True):
    """Copie style (+ valeurs) des lignes d'en-tête pour toutes les colonnes destination."""
    ws_src, ws = st.src, st.dst
    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)
        for r in rows:
            c = st.style(dc, r, sl, r)
            if values and (skip is None or (dc, r) not in skip):
                v = ws_src[f"{sl}{r}"].value
                if v is not None:
                    c.value = v
    for r in rows:
        st.row_h(r, r)


def _map_merges(st, colmap, max_row, exclude=()):
    """Recrée les fusions d'en-tête du gabarit pour les colonnes uniques (hors blocs répétés)."""
    inv = {}
    for dc, sl in enumerate(colmap, start=1):
        inv.setdefault(sl, []).append(dc)
    for m in st.src.merged_cells.ranges:
        if m.max_row > max_row:
            continue
        a, b = L(m.min_col), L(m.max_col)
        if a in exclude or b in exclude:
            continue
        if a not in inv or b not in inv or len(inv[a]) != 1 or len(inv[b]) != 1:
            continue
        da, db = inv[a][0], inv[b][0]
        if db - da != m.max_col - m.min_col:
            continue
        st.dst.merge_cells(start_row=m.min_row, start_column=da, end_row=m.max_row, end_column=db)


def _sum(col, rows):
    if not rows:
        return None
    return "=SUM(" + ",".join(f"{col}{r}" for r in rows) + ")"


def _ratio(num, den):
    return f'=IFERROR({num}/{den},"")'


# ----------------------------------------------------------------- PLANAGE
def build_planage(wb, tpl, plans):
    src = tpl["PLANAGE"]
    ws = wb.create_sheet("PLANAGE")
    st = Stamper(src, ws)
    _sheet_view(src, ws)

    groups = sorted({(p_["mm"], bool(p_.get("demolition"))) for p in plans for p_ in p.get("planage", [])})
    n = len(plans)
    fixed = _range_letters("A", "H")
    tail = _range_letters("AM", "AU")
    block = _range_letters("O", "T")
    colmap = _build_colmap([(fixed, 1), (block, len(groups)), (tail, 1)])
    ncols = len(colmap)
    g0 = len(fixed) + 1  # première colonne du premier groupe
    tail0 = len(fixed) + 6 * len(groups) + 1

    skip = set()
    for gi in range(len(groups)):
        for k in range(6):
            skip.add((g0 + 6 * gi + k, 4))
    _copy_header(st, colmap, range(1, 6), skip=skip)
    _map_merges(st, colmap, 5)
    ws["D3"].value = 2.1
    for gi, (mm, demo) in enumerate(groups):
        c0 = g0 + 6 * gi
        ws.cell(row=4, column=c0, value=mm)
        lab = "mm épais. - Planage démolition" if demo else "mm épais. - Planage"
        ws.cell(row=4, column=c0 + 1, value=lab)
        ws.merge_cells(start_row=4, start_column=c0 + 1, end_row=4, end_column=c0 + 5)

    first = 6
    for r in range(n):
        row = first + r
        st.row_h(row, 6)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, row, sl, 6)
    last = first + n - 1
    _put_arr(ws, st, 1, first, plans, "A", 6)

    gcol = {g: g0 + 6 * i for i, g in enumerate(groups)}
    for i, p in enumerate(plans):
        r = first + i
        ws.cell(row=r, column=2, value=p["plan"])
        ws.cell(row=r, column=3, value=p.get("street"))
        ws.cell(row=r, column=4, value=p.get("from"))
        ws.cell(row=r, column=5, value=p.get("to"))
        for pl in p.get("planage", []):
            c0 = gcol[(pl["mm"], bool(pl.get("demolition")))]
            ws.cell(row=r, column=c0, value="x")
            sup = L(c0)
            hrs = L(c0 + 4)
            ws.cell(row=r, column=c0 + 1,
                    value=f'=IF(ISNUMBER({sup}{r}),{sup}{r}*{pl["mm"] / 1000}*$D$3,"")')
            ws.cell(row=r, column=c0 + 5,
                    value=f'=IF(AND(ISNUMBER({sup}{r}),ISNUMBER({hrs}{r}),{hrs}{r}<>0),{sup}{r}/{hrs}{r},"")')

    # blocs de bas de feuille
    r0 = last + 3
    v1 = [first + i for i, p in enumerate(plans) if p.get("annex") != "V2"]
    v2 = [first + i for i, p in enumerate(plans) if p.get("annex") == "V2"]
    layout = [("PCPR plan", 32, v1), ("PCPR Bordereau", 33, None), ("PRCPR plan", 35, v2),
              ("PRCPR Bordereau", 36, None), ("Pont plan", 38, None), ("Pont Bordereau", 39, None)]
    rows_at = {}
    for k, (label, srow, sel) in enumerate(layout):
        r = r0 + k
        rows_at[label] = r
        st.row_h(r, srow)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, srow)
        ws.cell(row=r, column=6, value=label)
        if sel is not None and label in ("PCPR plan", "PRCPR plan"):
            for gi in range(len(groups)):
                c0 = g0 + 6 * gi
                for k2 in range(5):
                    col = L(c0 + k2)
                    ws[f"{col}{r}"] = _sum(col, sel)
                ws[f"{L(c0 + 5)}{r}"] = _ratio(f"{L(c0)}{r}", f"{L(c0 + 4)}{r}")
    rt = r0 + len(layout)
    st.row_h(rt, 41)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rt, sl, 41)
    ws.cell(row=rt, column=5, value="TOTAL :")
    for gi in range(len(groups)):
        c0 = g0 + 6 * gi
        for k2 in range(5):
            col = L(c0 + k2)
            ws[f"{col}{rt}"] = f"={col}{rows_at['PCPR plan']}+{col}{rows_at['PRCPR plan']}+{col}{rows_at['Pont plan']}"
        ws[f"{L(c0 + 5)}{rt}"] = _ratio(f"{L(c0)}{rt}", f"{L(c0 + 4)}{rt}")
    rb = rt + 1
    st.row_h(rb, 42)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rb, sl, 42)
    ws.cell(row=rb, column=5, value="Bordereau = ")
    for gi in range(len(groups)):
        c0 = g0 + 6 * gi
        for k2 in range(6):
            col = L(c0 + k2)
            ws[f"{col}{rb}"] = (f"={col}{rows_at['PCPR Bordereau']}+{col}{rows_at['PRCPR Bordereau']}"
                                f"+{col}{rows_at['Pont Bordereau']}")
    rp = rb + 3
    for k, (lab, unit_row, num_off, unit) in enumerate([("Production :", 45, 0, "m2 / Hr"), ("", 46, 1, "tm / Hr")]):
        r = rp + k
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, unit_row)
        if k == 0:
            ws.cell(row=r, column=5, value=lab)
        for gi in range(len(groups)):
            c0 = g0 + 6 * gi
            ws[f"{L(c0 + 1)}{r}"] = _ratio(f"{L(c0 + num_off)}{rt}", f"{L(c0 + 4)}{rt}")
            ws.cell(row=r, column=c0 + 2, value=unit)

    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)
    ws.freeze_panes = src.freeze_panes
    return {"first": first, "last": last, "tail0": tail0, "ncols": ncols, "v1": v1, "v2": v2}


# ----------------------------------------------------------------- PAVAGE
def build_pavage(wb, tpl, plans):
    src = tpl["PAVAGE"]
    ws = wb.create_sheet("PAVAGE")
    st = Stamper(src, ws)
    _sheet_view(src, ws)

    keys = sorted({(ROLE_ORDER.get(l_["role"], 3), l_["role"], l_["mix"], l_["mm"])
                   for p in plans for l_ in p.get("layers", [])})
    n = len(plans)
    fixed = _range_letters("A", "K")
    block = _range_letters("R", "W")
    tail = _range_letters("AP", "BE")
    colmap = _build_colmap([(fixed, 1), (block, len(keys)), (tail, 1)])
    g0 = len(fixed) + 1
    t0 = len(fixed) + 6 * len(keys) + 1

    skip = set()
    for gi in range(len(keys)):
        for k in range(6):
            skip.add((g0 + 6 * gi + k, 3))
            skip.add((g0 + 6 * gi + k, 4))
    _copy_header(st, colmap, range(1, 6), skip=skip)
    _map_merges(st, colmap, 5)
    ws["D3"].value = 2.4
    for gi, (_, role, mix, mm) in enumerate(keys):
        c0 = g0 + 6 * gi
        ws.cell(row=3, column=c0, value=f"{ROLE_LABEL.get(role, 'Couche')} - {mix}")
        ws.merge_cells(start_row=3, start_column=c0, end_row=3, end_column=c0 + 5)
        ws.cell(row=4, column=c0, value=mm)
        ws.cell(row=4, column=c0 + 1, value="mm épais.")
        ws.merge_cells(start_row=4, start_column=c0 + 1, end_row=4, end_column=c0 + 5)

    first = 6
    for i in range(n):
        row = first + i
        st.row_h(row, 6)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, row, sl, 6)
    last = first + n - 1
    _put_arr(ws, st, 1, first, plans, "A", 6)

    kcol = {k: g0 + 6 * i for i, k in enumerate(keys)}
    for i, p in enumerate(plans):
        r = first + i
        for col, src_col in ((2, "B"), (3, "C"), (4, "D"), (5, "E")):
            ws.cell(row=r, column=col, value=f'=IF(PLANAGE!{src_col}{r}="","",PLANAGE!{src_col}{r})')
        if p.get("vtm"):
            ws.cell(row=r, column=9, value="OUI")
        if p.get("gbr") not in (None, ""):
            ws.cell(row=r, column=10, value=p["gbr"])
        for l_ in p.get("layers", []):
            key = (ROLE_ORDER.get(l_["role"], 3), l_["role"], l_["mix"], l_["mm"])
            c0 = kcol[key]
            sup, hrs = L(c0), L(c0 + 4)
            ws.cell(row=r, column=c0, value="x")
            ws.cell(row=r, column=c0 + 1,
                    value=f'=IF(ISNUMBER({sup}{r}),{sup}{r}*{l_["mm"] / 1000}*$D$3,"")')
            ws.cell(row=r, column=c0 + 5,
                    value=f'=IF(AND(ISNUMBER({L(c0 + 1)}{r}),ISNUMBER({hrs}{r}),{hrs}{r}<>0),{L(c0 + 1)}{r}/{hrs}{r},"")')

    # ligne de totaux de la partie droite (AP..BB)
    rs = last + 2
    st.row_h(rs, 32)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rs, sl, 32)
    for sl in ("AP", "AQ", "AR", "AS", "AT", "AU", "AW", "AX", "BA", "BB"):
        dcs = [i for i, x in enumerate(colmap, start=1) if x == sl]
        for dc in dcs:
            col = L(dc)
            ws[f"{col}{rs}"] = f"=SUM({col}{first}:{col}{last})"

    r0 = rs + 1
    v1 = [first + i for i, p in enumerate(plans) if p.get("annex") != "V2"]
    v2 = [first + i for i, p in enumerate(plans) if p.get("annex") == "V2"]
    layout = [("PCPR plan", 33, v1), ("PCPR Bordereau", 34, None), ("PRCPR plan", 36, v2),
              ("PRCPR Bordereau", 37, None), ("Pont plan", 39, None), ("Pont Bordereau", 40, None)]
    rows_at = {}
    for k, (label, srow, sel) in enumerate(layout):
        r = r0 + k
        rows_at[label] = r
        st.row_h(r, srow)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, srow)
        ws.cell(row=r, column=6, value=label)
        if sel is not None and label in ("PCPR plan", "PRCPR plan"):
            for gi in range(len(keys)):
                c0 = g0 + 6 * gi
                for k2 in range(5):
                    col = L(c0 + k2)
                    ws[f"{col}{r}"] = _sum(col, sel)
                ws[f"{L(c0 + 5)}{r}"] = _ratio(f"{L(c0 + 1)}{r}", f"{L(c0 + 4)}{r}")
    rt = r0 + len(layout) + 1
    st.row_h(rt, 43)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rt, sl, 43)
    ws.cell(row=rt, column=5, value="TOTAL :")
    rb = rt + 1
    st.row_h(rb, 44)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rb, sl, 44)
    ws.cell(row=rb, column=5, value="Bordereau = ")
    for gi in range(len(keys)):
        c0 = g0 + 6 * gi
        for k2 in range(5):
            col = L(c0 + k2)
            ws[f"{col}{rt}"] = f"={col}{rows_at['PCPR plan']}+{col}{rows_at['PRCPR plan']}+{col}{rows_at['Pont plan']}"
            ws[f"{col}{rb}"] = (f"={col}{rows_at['PCPR Bordereau']}+{col}{rows_at['PRCPR Bordereau']}"
                                f"+{col}{rows_at['Pont Bordereau']}")
        ws[f"{L(c0 + 5)}{rt}"] = _ratio(f"{L(c0 + 1)}{rt}", f"{L(c0 + 4)}{rt}")
    rp = rb + 2
    for k, (lab, unit_row, num_off, unit) in enumerate([("Production :", 47, 0, "m2 / Hr"), ("", 48, 1, "tm / Hr")]):
        r = rp + k
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, unit_row)
        if k == 0:
            ws.cell(row=r, column=5, value=lab)
        for gi in range(len(keys)):
            c0 = g0 + 6 * gi
            ws[f"{L(c0 + 1)}{r}"] = _ratio(f"{L(c0 + (0 if k == 0 else 1))}{rt}", f"{L(c0 + 4)}{rt}")
            ws.cell(row=r, column=c0 + 2, value=unit)

    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)
    ws.freeze_panes = src.freeze_panes
    return {"keys": keys}


# ----------------------------------------------------------------- AJUSTEMENT
def build_ajustement(wb, tpl, plans):
    src = tpl["AJUSTEMENT"]
    ws = wb.create_sheet("AJUSTEMENT")
    st = Stamper(src, ws)
    _sheet_view(src, ws)

    known = set(AJ_MAP)
    cont = sorted({t for p in plans for t in p.get("counts", {}) if t == "CONT" or t.endswith("_CONT")})
    if not cont:
        cont = ["CONT"]
    n = len(plans)
    fixed = _range_letters("A", "H")
    mid = _range_letters("I", "AC")
    tail = _range_letters("AE", "AJ")
    colmap = _build_colmap([(fixed, 1), (mid, 1), (["AD"], len(cont)), (tail, 1)])
    c_cont0 = len(fixed) + len(mid) + 1
    c_cont1 = c_cont0 + len(cont) - 1

    skip = {(c_cont0 + k, r) for k in range(len(cont)) for r in (4, 5)}
    _copy_header(st, colmap, range(1, 6), skip=skip)
    _map_merges(st, colmap, 5, exclude=("AD",))
    ws.cell(row=4, column=c_cont0, value="Services à contourner")
    if len(cont) > 1:
        ws.merge_cells(start_row=4, start_column=c_cont0, end_row=4, end_column=c_cont1)
    for k, t in enumerate(cont):
        ws.cell(row=5, column=c_cont0 + k, value=t)
        ws.cell(row=5, column=c_cont0 + k).alignment = Alignment(horizontal="center", vertical="center",
                                                                 wrap_text=True)
    if len(cont) == 1:
        ws.cell(row=4, column=c_cont0).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["B2"] = None

    first = 6
    for i in range(n):
        row = first + i
        st.row_h(row, 6)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, row, sl, 6)
    last = first + n - 1
    _put_arr(ws, st, 1, first, plans, "A", 6)

    col_of_src = {}
    for dc, sl in enumerate(colmap, start=1):
        col_of_src.setdefault(sl, dc)
    for i, p in enumerate(plans):
        r = first + i
        for col, src_col in ((2, "B"), (3, "C"), (4, "D"), (5, "E")):
            ws.cell(row=r, column=col, value=f'=IF(PLANAGE!{src_col}{r}="","",PLANAGE!{src_col}{r})')
        acc = {}
        for t, nb in (p.get("counts") or {}).items():
            if t in AJ_MAP:
                acc[AJ_MAP[t]] = acc.get(AJ_MAP[t], 0) + nb
            elif t in cont:
                ws.cell(row=r, column=c_cont0 + cont.index(t), value=nb)
            elif t == "CONT" or t.endswith("_CONT"):
                pass
        for sl, nb in acc.items():
            ws.cell(row=r, column=col_of_src[sl], value=nb)

    # totaux
    rt = last + 3
    count_cols = [col_of_src[x] for x in _range_letters("I", "AC")] + list(range(c_cont0, c_cont1 + 1)) \
        + [col_of_src["AE"]]
    for rr, srow in ((rt, 31), (rt + 1, 32)):
        st.row_h(rr, srow)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, rr, sl, srow)
    ws.cell(row=rt, column=7, value="TOTAL :")
    ws.cell(row=rt + 1, column=7, value="Bordereau = ")
    for dc in count_cols:
        col = L(dc)
        ws[f"{col}{rt}"] = f"=SUM({col}{first}:{col}{last})"
    v2 = [first + i for i, p in enumerate(plans) if p.get("annex") == "V2"]
    rr = rt + 3
    for k, (lab, srow) in enumerate((("PRCPR", 37), ("PCPR", 38))):
        r = rr + k
        st.row_h(r, srow)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, srow)
        ws.cell(row=r, column=7, value=lab)
        for dc in [col_of_src[x] for x in _range_letters("I", "AC")] + list(range(c_cont0, c_cont1 + 1)):
            col = L(dc)
            if k == 0:
                ws[f"{col}{r}"] = _sum(col, v2)
            else:
                ws[f"{col}{r}"] = f"={col}{rt}-{col}{rr}"

    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)
    ws.freeze_panes = src.freeze_panes
    return {"cont": cont}


# ----------------------------------------------------------------- feuilles simples
def _simple(wb, tpl, name, plans, hdr_rows, data_src_row, data_first, cols, plan_cols, total=None, extra=None):
    """Délai / Min. planage / Signalisation : en-tête recopié, numéros de plan et rues seulement."""
    src = tpl[name]
    ws = wb.create_sheet(name)
    st = Stamper(src, ws)
    _sheet_view(src, ws)
    colmap = _range_letters("A", L(src.max_column)) if cols is None else cols
    _copy_header(st, colmap, hdr_rows)
    for m in src.merged_cells.ranges:
        if m.max_row <= max(hdr_rows):
            ws.merge_cells(start_row=m.min_row, start_column=m.min_col, end_row=m.max_row, end_column=m.max_col)
    n = len(plans)
    for i in range(n):
        r = data_first + i
        st.row_h(r, data_src_row)
        for dc, sl in enumerate(colmap, start=1):
            st.style(dc, r, sl, data_src_row)
    return ws, st, colmap


def build_delai(wb, tpl, plans, pl_first):
    ws, st, colmap = _simple(wb, tpl, "Délai", plans, range(1, 4), 4, 4, None, None)
    n = len(plans)
    _put_arr(ws, st, 1, 4, plans, "A", 4)
    for i in range(n):
        r = 4 + i
        ws.cell(row=r, column=2, value=f"=PLANAGE!B{pl_first + i}")
        ws.cell(row=r, column=3, value=f"=PLANAGE!C{pl_first + i}")
    rt = 4 + n + 1
    st.row_h(rt, 25)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rt, sl, 25)
    for dc in range(5, 14):
        col = L(dc)
        ws[f"{col}{rt}"] = f"=SUM({col}4:{col}{rt - 2})"
    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)
    ws.freeze_panes = tpl["Délai"].freeze_panes


def build_minplanage(wb, tpl, plans, pl_first):
    ws, st, colmap = _simple(wb, tpl, "Min. planage", plans, range(1, 5), 5, 5, None, None)
    n = len(plans)
    _put_arr(ws, st, 1, 5, plans, "A", 5)
    for i in range(n):
        r = 5 + i
        ws.cell(row=r, column=2, value=f"=PLANAGE!B{pl_first + i}")
        ws.cell(row=r, column=3, value=f"=PLANAGE!C{pl_first + i}")
    rt = 5 + n
    st.row_h(rt, 25)
    for dc, sl in enumerate(colmap, start=1):
        st.style(dc, rt, sl, 25)
    ws.cell(row=rt, column=6, value="mobilisations")
    for col in ("E", "M", "R", "W"):
        ws[f"{col}{rt}"] = f"=SUM({col}5:{col}{rt - 1})"
    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)


def build_signalisation(wb, tpl, plans, pl_first, pv_first):
    ws, st, colmap = _simple(wb, tpl, "Signalisation", plans, range(1, 3), 7, 3, None, None)
    n = len(plans)
    for i in range(n):
        r = 3 + i
        ws.cell(row=r, column=1, value=f"=PLANAGE!B{pl_first + i}")
        ws.cell(row=r, column=2, value=f"=PLANAGE!C{pl_first + i}")
        ws.cell(row=r, column=9, value=f"=PAVAGE!B{pv_first + i}")
        ws.cell(row=r, column=10, value=f"=PAVAGE!C{pv_first + i}")
        ws.cell(row=r, column=19, value=f"=A{r}")
        ws.cell(row=r, column=20, value=f"=J{r}")
    rt = 3 + n + 1
    st.style(CI("Y"), rt, "Y", 30)
    ws[f"Y{rt}"] = f"=SUM(Y3:Y{rt - 2})"
    for dc, sl in enumerate(colmap, start=1):
        st.col_dims(dc, sl)


# ----------------------------------------------------------------- VÉRIFIER
VERIF_HEAD = ["Numéro de plan", "Rue", "Fichier", "Page", "Étiquette lue", "Type supposé", "Couleur appliquée",
              "Confiance", "Raison du doute", "Position x (px, 150 dpi)", "Position y (px, 150 dpi)"]


def build_verifier(wb, plans, failed, notes):
    ws = wb.create_sheet("VÉRIFIER")
    ws.sheet_view.showGridLines = True
    rows = []
    for p in plans:
        for v in p.get("verify") or []:
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, f"{v.get('id', '')} / {v.get('code', '')}",
                         v.get("type"), v.get("couleur"), v.get("conf"), v.get("raisons"), v.get("x_px"),
                         v.get("y_px")])
        for pr in p.get("problems") or []:
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, f"(zone {pr.get('tile')})", "", "", "",
                         pr.get("reason"), "", ""])
        # services hors modèle (pas de colonne dans AJUSTEMENT)
        for t, nb in sorted((p.get("counts") or {}).items()):
            if t in AJ_MAP or t == "CONT" or t.endswith("_CONT"):
                continue
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, f"{t} ×{nb}", t, "", "",
                         "type hors modèle : pas de colonne dans AJUSTEMENT", "", ""])
        if not p.get("planage") and not p.get("layers"):
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, "(encadré TECHNIQUE)", "", "", "",
                         "épaisseurs de planage et de pavage non lues : à compléter", "", ""])
        elif p.get("tech_note"):
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, "(encadré TECHNIQUE)", "", "", "",
                         p["tech_note"], "", ""])
        if p.get("annex_missing"):
            rows.append([p["plan"], p.get("street"), p.get("fileName"), 1, "(annexes DTSI-V)", "", "", "",
                         "plan absent des annexes V1/V2 : arrondissement, De, À, VTM à compléter", "", ""])
    for n in failed or []:
        rows.append(["", "", n, "", "", "", "", "", "PDF non traité (erreur) : à relancer", "", ""])
    for n in notes or []:
        rows.append(["", "", "", "", "", "", "", "", n, "", ""])
    if not rows:
        rows.append(["", "", "", "", "Aucun service à vérifier", "", "", "", "", "", ""])
    ws.append(VERIF_HEAD)
    for r in rows:
        ws.append(r)
    thin = _thin_all()
    for c in ws[1]:
        c.font = Font(name="Calibri", sz=11, b=True, color=BLACK)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Calibri", sz=11, color=BLACK)
            c.border = thin
            c.alignment = Alignment(vertical="center", wrap_text=(c.column == 9))
        row[7].number_format = "0%"
    widths = [14, 30, 44, 7, 22, 16, 18, 11, 60, 14, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "A2"


# ----------------------------------------------------------------- point d'entrée
def build_xlsx(data):
    """data = {"plans": [...], "failed": [...], "notes": [...]} -> octets du fichier .xlsx"""
    tpl = load_workbook(TEMPLATE)
    plans = sorted(data.get("plans") or [], key=lambda p: (str(p.get("arr") or "~"), int(p.get("plan") or 0)))
    for p in plans:
        p["arr"] = p.get("arr") or ""
    wb = Workbook()
    wb.remove(wb.active)
    info = build_planage(wb, tpl, plans)
    build_pavage(wb, tpl, plans)
    build_ajustement(wb, tpl, plans)
    build_delai(wb, tpl, plans, info["first"])
    build_minplanage(wb, tpl, plans, info["first"])
    build_signalisation(wb, tpl, plans, info["first"], info["first"])
    build_verifier(wb, plans, data.get("failed"), data.get("notes"))
    wb.calculation.fullCalcOnLoad = True
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
