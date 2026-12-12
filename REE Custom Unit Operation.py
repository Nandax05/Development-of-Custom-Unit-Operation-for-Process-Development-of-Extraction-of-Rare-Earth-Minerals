# -*- coding: utf-8 -*-
from __future__ import division
import math
import datetime

try:
    import System
    HAS_DOTNET = True
except ImportError:
    HAS_DOTNET = False

# ==============================================================================
# 1. BUILT-IN 17-REE & SALT DATABASE (AUTO-DETECTED FROM COMPOUND NAME)
# ==============================================================================
REE_DATABASE = {
    "SC": {"name": "Scandium",     "aw": 44.9559,  "z": 3},
    "Y":  {"name": "Yttrium",      "aw": 88.9058,  "z": 3},
    "LA": {"name": "Lanthanum",    "aw": 138.9055, "z": 3},
    "CE": {"name": "Cerium",       "aw": 140.1160, "z": 3},
    "PR": {"name": "Praseodymium", "aw": 140.9077, "z": 3},
    "ND": {"name": "Neodymium",    "aw": 144.2420, "z": 3},
    "PM": {"name": "Promethium",   "aw": 145.0000, "z": 3},
    "SM": {"name": "Samarium",     "aw": 150.3600, "z": 3},
    "EU": {"name": "Europium",     "aw": 151.9640, "z": 3},
    "GD": {"name": "Gadolinium",   "aw": 157.2500, "z": 3},
    "TB": {"name": "Terbium",      "aw": 158.9254, "z": 3},
    "DY": {"name": "Dysprosium",   "aw": 162.5000, "z": 3},
    "HO": {"name": "Holmium",      "aw": 164.9303, "z": 3},
    "ER": {"name": "Erbium",       "aw": 167.2590, "z": 3},
    "TM": {"name": "Thulium",      "aw": 168.9342, "z": 3},
    "YB": {"name": "Ytterbium",    "aw": 173.0450, "z": 3},
    "LU": {"name": "Lutetium",     "aw": 174.9668, "z": 3},
}

ANION_MW = {"CL": 35.453, "NO3": 62.0049, "SO4": 96.0626, "O": 15.9994}


def identify_ree_species(comp_name):
    u = comp_name.strip().upper().replace(" ", "").replace("-", "")
    sym = None
    for s, info in REE_DATABASE.items():
        if info["name"].upper() in u:
            sym = s
            break
    if sym is None:
        for s in sorted(REE_DATABASE.keys(), key=len, reverse=True):
            if u.startswith(s):
                sym = s
                break

    if sym is None:
        return {"symbol": None, "metal_aw": None, "valence": 3, "metal_atoms": 1,
                "anion": "NONE", "anion_count": 0, "is_oxide": False}

    info = REE_DATABASE[sym]
    metal_atoms, anion, anion_count, is_oxide = 1, "NONE", 0, False
    if "CL3" in u or "CHLORIDE" in u:
        anion, anion_count = "CL", 3
    elif "NO3" in u or "NITRATE" in u:
        anion, anion_count = "NO3", 3
    elif "SO4" in u or "SULFATE" in u or "SULPHATE" in u:
        anion, metal_atoms, anion_count = "SO4", 2, 3
    elif "6O11" in u:
        anion, metal_atoms, anion_count, is_oxide = "O", 6, 11, True
    elif "2O3" in u or "OXIDE" in u:
        anion, metal_atoms, anion_count, is_oxide = "O", 2, 3, True

    return {
        "symbol": sym, "metal_aw": info["aw"], "valence": info["z"],
        "metal_atoms": metal_atoms, "anion": anion,
        "anion_count": anion_count, "is_oxide": is_oxide
    }


# ==============================================================================
# 2. REOGRID-COMPATIBLE SPREADSHEET ADAPTER & NUMERICAL HELPERS
# ==============================================================================
class DWSIMSpreadsheetAdapter(object):
    def __init__(self, flowsheet_obj):
        self.flowsheet = flowsheet_obj
        self.sheet = None
        if hasattr(flowsheet_obj, "GetSpreadsheetObject"):
            try:
                self.sheet = flowsheet_obj.GetSpreadsheetObject()
            except Exception:
                self.sheet = None
        if self.sheet is None and hasattr(flowsheet_obj, "FormSpreadsheet"):
            self.sheet = flowsheet_obj.FormSpreadsheet
        if self.sheet is None:
            raise ValueError("Could not access the DWSIM Spreadsheet object.")

    def _ws(self):
        if hasattr(self.sheet, "Spreadsheet") and self.sheet.Spreadsheet is not None:
            return self.sheet.Spreadsheet.CurrentWorksheet
        if hasattr(self.sheet, "CurrentWorksheet") and self.sheet.CurrentWorksheet is not None:
            return self.sheet.CurrentWorksheet
        return self.sheet

    def _ensure_capacity(self, ws, row, col):
        try:
            if hasattr(ws, "RowCount") and row >= ws.RowCount:
                ws.RowCount = row + 100
            if hasattr(ws, "ColumnCount") and col >= ws.ColumnCount:
                ws.ColumnCount = col + 5
        except Exception:
            pass

    def get_cell(self, row, col):
        ws = self._ws()
        try:
            v = ws.GetCellData(row, col)
        except Exception:
            try:
                v = ws.Cells[row, col].Data
            except Exception:
                v = None
        return "" if v is None else str(v).strip()

    def set_cell(self, row, col, val):
        ws = self._ws()
        self._ensure_capacity(ws, row, col)
        try:
            ws.SetCellData(row, col, val)
        except Exception:
            ws.Cells[row, col].Data = val

    def write_row(self, row, vals):
        for c_i, val in enumerate(vals):
            self.set_cell(row, c_i, val)

    def clear_range(self, start_row, n_rows, n_cols=14):
        ws = self._ws()
        max_r = start_row + n_rows
        if hasattr(ws, "RowCount"):
            max_r = min(max_r, ws.RowCount)
        for r in range(start_row, max_r):
            for c in range(n_cols):
                try:
                    ws.SetCellData(r, c, "")
                except Exception:
                    try:
                        ws.Cells[r, c].Data = ""
                    except Exception:
                        pass


def safe_float(val, default=None):
    if val is None:
        return default
    s = str(val).strip()
    if s == "" or s.upper() in ("NONE", "NA", "N/A", "-"):
        return default
    try:
        return float(s)
    except Exception:
        return default


def solve_tridiagonal(a, b, c, d):
    n = len(d)
    if n == 1:
        if abs(b[0]) < 1e-30:
            raise ValueError("Singular 1x1 system.")
        return [d[0] / b[0]]
    cp, dp = [0.0] * n, [0.0] * n
    cp[0] = c[0] / b[0]
    dp[0] = d[0] / b[0]
    for i in range(1, n):
        denom = b[i] - a[i] * cp[i - 1]
        if abs(denom) < 1e-30:
            raise ValueError("Singular matrix at local stage %d." % (i + 1))
        cp[i] = (c[i] / denom) if i < n - 1 else 0.0
        dp[i] = (d[i] - a[i] * dp[i - 1]) / denom
    x = [0.0] * n
    x[n - 1] = dp[n - 1]
    for i in range(n - 2, -1, -1):
        x[i] = dp[i] - cp[i] * x[i + 1]
    return x


# ==============================================================================
# 3. SPREADSHEET PARSER
# ==============================================================================
def parse_spreadsheet(adapter, max_scan=250):
    tags = {}
    for r in range(max_scan):
        v = adapter.get_cell(r, 0).upper()
        if v in ("[CONFIG]", "[COMPONENT_RULES]", "[STREAM_RULES]", "[EQUILIBRIUM]", "[END_EQUILIBRIUM]"):
            tags[v] = r

    for req in ("[CONFIG]", "[COMPONENT_RULES]", "[STREAM_RULES]", "[EQUILIBRIUM]", "[END_EQUILIBRIUM]"):
        if req not in tags:
            raise ValueError("Missing required spreadsheet tag: %s" % req)

    config = {}
    r = tags["[CONFIG]"] + 2
    while r < tags["[COMPONENT_RULES]"]:
        k = adapter.get_cell(r, 0).upper()
        v = adapter.get_cell(r, 1)
        if k:
            config[k] = v
        r += 1

    comp_rules = {}
    r = tags["[COMPONENT_RULES]"] + 2
    while r < tags["[STREAM_RULES]"]:
        cname = adapter.get_cell(r, 0)
        role = adapter.get_cell(r, 1).upper()
        if cname and role:
            comp_rules[cname] = {
                "role": role,
                "rho_override": safe_float(adapter.get_cell(r, 2), None),
            }
        r += 1

    in_rules, out_rules = {}, {}
    r = tags["[STREAM_RULES]"] + 2
    while r < tags["[EQUILIBRIUM]"]:
        stag = adapter.get_cell(r, 0)
        if stag:
            direction = (adapter.get_cell(r, 1) or "IN").upper()
            side = (adapter.get_cell(r, 2) or "A").upper()
            stg_raw = safe_float(adapter.get_cell(r, 3), 1.0)
            entry = {"side": side, "stage": int(stg_raw)}
            if direction in ("OUT", "OUTLET", "EXIT"):
                out_rules[stag] = entry
            else:
                in_rules[stag] = entry
        r += 1

    eq_rules = {}
    r = tags["[EQUILIBRIUM]"] + 2
    while r < tags["[END_EQUILIBRIUM]"]:
        stg_str = adapter.get_cell(r, 0).upper()
        comp = adapter.get_cell(r, 1)
        if stg_str and comp:
            stg_key = stg_str if stg_str in ("ALL", "EXT", "SCRUB", "STRIP") else int(float(stg_str))
            eq_rules[(stg_key, comp)] = {
                "type": (adapter.get_cell(r, 2) or "POWER_LAW").upper(),
                "basis": (adapter.get_cell(r, 3) or "MOLARITY").upper(),
                "p1": safe_float(adapter.get_cell(r, 4), 0.0),
                "p2": safe_float(adapter.get_cell(r, 5), 3.0),
                "p3": safe_float(adapter.get_cell(r, 6), 3.0),
                "p4": safe_float(adapter.get_cell(r, 7), 0.0),
            }
        r += 1

    return config, comp_rules, in_rules, out_rules, eq_rules, tags["[END_EQUILIBRIUM]"]


# ==============================================================================
# 4. INTEGRATED STEADY-STATE & DYNAMIC SOLVER (WITH SAPONIFICATION)
# ==============================================================================
def solve_integrated_circuit(config, comp_rules, in_rules, eq_rules, inlets_data, comp_props):
    sim_mode = config.get("SIMULATION_MODE", "STEADY").upper()
    dyn_model = config.get("DYNAMIC_MODEL", "HOMOGENEOUS").upper()
    ext_type = config.get("EXTRACTION_TYPE", "REE_DYNAMIC").upper()

    n_ext = int(safe_float(config.get("N_EXT_STAGES", 2), 2))
    n_scrub = int(safe_float(config.get("N_SCRUB_STAGES", 0), 0))
    n_strip = int(safe_float(config.get("N_STRIP_STAGES", 0), 0))
    org_recycle = str(config.get("ORGANIC_RECYCLE", "NO")).upper() in ("YES", "TRUE", "1")
    scrub_recycle = str(config.get("SCRUB_DISCHARGE_RECYCLE", "NO")).upper() in ("YES", "TRUE", "1")

    sap_raw = safe_float(config.get("SAPONIFICATION_FRACTION", 0.0), 0.0)
    sap_frac = (sap_raw / 100.0) if sap_raw > 1.0 else sap_raw
    sap_frac = max(0.0, min(0.95, sap_frac))
    h_floor = safe_float(config.get("MIN_ACIDITY_M", 0.005), 0.005)

    density_model = config.get("DENSITY_MODEL", "COMPOSITION").upper()
    ligand_basis = config.get("LIGAND_BASIS", "DIMER").upper()
    dimer_n = 1.0 if ligand_basis == "MONOMER" else safe_float(config.get("DIMER_AGGREGATION_NUMBER", 2.0), 2.0)
    max_iter = int(safe_float(config.get("MAX_ITERATIONS", 1000), 1000))
    tol = safe_float(config.get("RESIDUAL_TOLERANCE", 1e-8), 1e-8)
    rho_e_def = safe_float(config.get("DEFAULT_EXTRACT_DENSITY", 826.0), 826.0)
    rho_r_def = safe_float(config.get("DEFAULT_RAFFINATE_DENSITY", 1000.0), 1000.0)

    sections, cur = [], 0
    if n_ext > 0:
        sections.append(("EXT", cur, cur + n_ext)); cur += n_ext
    if n_scrub > 0:
        sections.append(("SCRUB", cur, cur + n_scrub)); cur += n_scrub
    if n_strip > 0:
        sections.append(("STRIP", cur, cur + n_strip)); cur += n_strip
    n_tot = cur
    if n_tot <= 0:
        raise ValueError("Total stages (N_EXT + N_SCRUB + N_STRIP) must be >= 1.")

    sec_map = {name: (s, e) for name, s, e in sections}
    stage_sec = [""] * n_tot
    for name, s, e in sections:
        for i in range(s, e):
            stage_sec[i] = name

    aq_blocks = []
    if scrub_recycle and "EXT" in sec_map and "SCRUB" in sec_map:
        aq_blocks.append((sec_map["EXT"][0], sec_map["SCRUB"][1]))
        if "STRIP" in sec_map:
            aq_blocks.append(sec_map["STRIP"])
    else:
        for _, s, e in sections:
            aq_blocks.append((s, e))

    ree_comps, extractant_comp, acid_comp, ree_meta = [], None, None, {}
    for cname, rinfo in comp_rules.items():
        role = rinfo["role"].upper()
        if role in ("REE", "REE_SALT", "REE_OXIDE"):
            ree_comps.append(cname)
            meta = identify_ree_species(cname)
            if meta["metal_aw"] is None:
                meta["metal_aw"] = comp_props.get(cname, {}).get("mw", 144.242)
            ree_meta[cname] = meta
        elif role == "EXTRACTANT" and extractant_comp is None:
            extractant_comp = cname
        elif role in ("ACID", "HYDROGEN_ION") and acid_comp is None:
            acid_comp = cname

    if ext_type == "REE_DYNAMIC" and (not ree_comps or extractant_comp is None or acid_comp is None):
        raise ValueError("REE_DYNAMIC requires at least one REE/REE_SALT, one EXTRACTANT, and one ACID.")

    all_comps = list(comp_rules.keys())
    nA_in = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    nO_in = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    anion_in_aq = [0.0] * n_tot
    anion_mw_avg = ANION_MW["CL"]

    for s_tag, s_data in inlets_data.items():
        rule = in_rules.get(s_tag, in_rules.get(s_data["port"], None))
        if rule is None:
            continue
        side_str = rule["side"]
        side = "O" if side_str in ("O", "ORG", "ORGANIC", "SOLVENT", "ORGANIC FEED", "EXTRACT") else "A"
        stg_idx = rule["stage"] - 1
        if stg_idx < 0 or stg_idx >= n_tot:
            raise ValueError("Inlet %s assigned to stage %d (valid range: 1 to %d)." % (s_tag, stg_idx + 1, n_tot))

        for c in all_comps:
            mf = s_data["molar_flows"].get(c, 0.0)
            if mf <= 0.0:
                continue
            if c in ree_meta and side == "A":
                meta = ree_meta[c]
                nA_in[stg_idx][c] += mf * meta["metal_atoms"]
                if meta["is_oxide"]:
                    if acid_comp:
                        nA_in[stg_idx][acid_comp] = max(0.0, nA_in[stg_idx][acid_comp] - mf * 2.0 * meta["anion_count"])
                elif meta["anion"] != "NONE":
                    anion_in_aq[stg_idx] += mf * meta["anion_count"]
                    anion_mw_avg = ANION_MW.get(meta["anion"], ANION_MW["CL"])
            elif c in ree_meta and side == "O":
                nO_in[stg_idx][c] += mf * ree_meta[c]["metal_atoms"]
            else:
                if side == "A":
                    nA_in[stg_idx][c] += mf
                else:
                    nO_in[stg_idx][c] += mf

    def eff_mw(c):
        return ree_meta[c]["metal_aw"] if c in ree_meta else comp_props.get(c, {}).get("mw", 18.015)

    def get_eq(i, c):
        if (i + 1, c) in eq_rules:
            return eq_rules[(i + 1, c)]
        if (stage_sec[i], c) in eq_rules:
            return eq_rules[(stage_sec[i], c)]
        if ("ALL", c) in eq_rules:
            return eq_rules[("ALL", c)]
        return None

    aq_up = [None] * n_tot
    for b_start, b_end in aq_blocks:
        for i in range(b_start, b_end - 1):
            aq_up[i] = i + 1

    def prop_aq_blocks(in_arr):
        out = [0.0] * n_tot
        for b_start, b_end in aq_blocks:
            for i in range(b_end - 1, b_start - 1, -1):
                out[i] = (out[i + 1] if i + 1 < b_end else 0.0) + in_arr[i]
        return out

    def prop_org_all(in_arr):
        out = [0.0] * n_tot
        for i in range(n_tot):
            out[i] = (out[i - 1] if i > 0 else 0.0) + in_arr[i]
        return out

    anion_aq = prop_aq_blocks(anion_in_aq)
    hr_total_stage = prop_org_all([nO_in[i][extractant_comp] for i in range(n_tot)]) if extractant_comp else [0.0] * n_tot

    nA = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    nO = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    for c in all_comps:
        ap = prop_aq_blocks([nA_in[i][c] for i in range(n_tot)])
        op = prop_org_all([nO_in[i][c] for i in range(n_tot)])
        for i in range(n_tot):
            nA[i][c], nO[i][c] = ap[i], op[i]

    def calc_props(nA_c, nO_c, hr_b_c):
        MA, MO, QA, QO = [0.0]*n_tot, [0.0]*n_tot, [0.0]*n_tot, [0.0]*n_tot
        rhoA, rhoO = [rho_r_def]*n_tot, [rho_e_def]*n_tot
        for i in range(n_tot):
            m_a = anion_aq[i] * anion_mw_avg
            v_a = m_a / rho_r_def
            for c in all_comps:
                mc = nA_c[i][c] * eff_mw(c)
                m_a += mc
                v_a += mc / comp_props.get(c, {}).get("rho", rho_r_def)
            MA[i] = max(m_a, 1e-12)
            if density_model == "COMPOSITION" and v_a > 1e-15:
                QA[i], rhoA[i] = v_a, MA[i] / v_a
            else:
                QA[i], rhoA[i] = MA[i] / rho_r_def, rho_r_def

            m_o, v_o = 0.0, 0.0
            for c in all_comps:
                mc = nO_c[i][c] * eff_mw(c)
                m_o += mc
                v_o += mc / comp_props.get(c, {}).get("rho", rho_e_def)
            if ext_type == "REE_DYNAMIC" and extractant_comp:
                mb = hr_b_c[i] * comp_props.get(extractant_comp, {}).get("mw", 306.4)
                m_o += mb
                v_o += mb / comp_props.get(extractant_comp, {}).get("rho", rho_e_def)
            MO[i] = max(m_o, 1e-12)
            if density_model == "COMPOSITION" and v_o > 1e-15:
                QO[i], rhoO[i] = v_o, MO[i] / v_o
            else:
                QO[i], rhoO[i] = MO[i] / rho_e_def, rho_e_def
        return MA, MO, QA, QO, rhoA, rhoO

    hr_bound = [0.0] * n_tot
    MA, MO, QA, QO, rhoA, rhoO = calc_props(nA, nO, hr_bound)
    E_old = [{c: 1.0 for c in all_comps} for _ in range(n_tot)]
    D_vals = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    Keq_vals = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
    H_conc = [max(nA[i][acid_comp] / QA[i], h_floor if sap_frac > 0 else 1e-4) if acid_comp else 0.0 for i in range(n_tot)]
    HR_dimer = [max((nO[i][extractant_comp] / QO[i]) / dimer_n, 1e-4) if extractant_comp else 0.0 for i in range(n_tot)]
    h_gen = [0.0] * n_tot
    h_neut = [0.0] * n_tot
    transient_rows = []

    # --------------------------------------------------------------------------
    # BRANCH A: UNSTEADY-STATE (DYNAMIC) IMPLICIT ODE SOLVER (EQS. 9-11 & 15-19)
    # --------------------------------------------------------------------------
    if sim_mode == "DYNAMIC":
        sim_time_min = safe_float(config.get("SIM_TIME_MIN", 720.0), 720.0)
        dt = max(0.05, safe_float(config.get("TIME_STEP_MIN", 1.0), 1.0))
        rep_int = max(dt, safe_float(config.get("REPORT_INTERVAL_MIN", 20.0), 20.0))
        mixer_ml = safe_float(config.get("MIXER_HOLDUP_ML", 120.0), 120.0)
        settler_ml = safe_float(config.get("SETTLER_HOLDUP_ML", 480.0), 480.0)
        org_frac = max(0.05, min(0.95, safe_float(config.get("ORG_HOLDUP_FRACTION", 0.50), 0.50)))

        # MONITOR_STAGE supports "ALL" (default), single stage "6", or list "1,2,6,7"
        mon_raw = str(config.get("MONITOR_STAGE", "ALL")).strip().upper()
        if mon_raw in ("", "ALL", "NONE", "*"):
            monitor_indices = list(range(n_tot))
        else:
            monitor_indices = []
            for tok in mon_raw.replace(";", ",").split(","):
                tok_s = tok.strip()
                if tok_s:
                    idx_val = int(float(tok_s)) - 1
                    if 0 <= idx_val < n_tot and idx_val not in monitor_indices:
                        monitor_indices.append(idx_val)
            if not monitor_indices:
                monitor_indices = list(range(n_tot))

        QA_min = [QA[i] * 1000.0 / 60.0 for i in range(n_tot)]
        QO_min = [QO[i] * 1000.0 / 60.0 for i in range(n_tot)]

        if dyn_model == "MIXER_SETTLER":
            v_mix_L = max(1e-6, mixer_ml / 1000.0)
            v_set_L = max(1e-6, settler_ml / 1000.0)
            VO_m = [org_frac * v_mix_L] * n_tot
            VA_m = [(1.0 - org_frac) * v_mix_L] * n_tot
            VO_s = [org_frac * v_set_L] * n_tot
            VA_s = [(1.0 - org_frac) * v_set_L] * n_tot
        else:
            v_tot_L = max(1e-6, (mixer_ml + settler_ml) / 1000.0)
            VO_m = [org_frac * v_tot_L] * n_tot
            VA_m = [(1.0 - org_frac) * v_tot_L] * n_tot
            VO_s = [0.0] * n_tot
            VA_s = [0.0] * n_tot

        FA_ext = [{c: nA_in[i][c] * 1000.0 / 60.0 for c in all_comps} for i in range(n_tot)]
        FO_ext = [{c: nO_in[i][c] * 1000.0 / 60.0 for c in all_comps} for i in range(n_tot)]
        HR_tot_M = [(hr_total_stage[i] / QO[i]) if QO[i] > 1e-15 else 0.0 for i in range(n_tot)]

        MA_m = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
        MO_m = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]
        H_m = [h_floor if sap_frac > 0 else 0.01 for _ in range(n_tot)]
        if acid_comp:
            for sec_name, s_start, s_end in sections:
                sec_h_in = sum(nA_in[g][acid_comp] for g in range(s_start, s_end))
                sec_q_in = sum(QA[g] for g in range(s_start, s_end)) / max(1, (s_end - s_start))
                init_h = (sec_h_in / sec_q_in) if (sec_h_in > 0 and sec_q_in > 1e-15) else 0.01
                if sap_frac > 0 and sec_name == "EXT":
                    init_h = max(h_floor, init_h * (1.0 - sap_frac))
                for g in range(s_start, s_end):
                    H_m[g] = max(1e-6, init_h)

        for i in range(n_tot):
            for c in all_comps:
                if get_eq(i, c) is None and c != acid_comp:
                    MA_m[i][c] = nA[i][c] / QA[i] if QA[i] > 1e-15 else 0.0
                    MO_m[i][c] = nO[i][c] / QO[i] if QO[i] > 1e-15 else 0.0
                    D_vals[i][c] = 1.0
                else:
                    D_vals[i][c] = 1.0

        MA_s = [{c: MA_m[i][c] for c in all_comps} for i in range(n_tot)]
        MO_s = [{c: MO_m[i][c] for c in all_comps} for i in range(n_tot)]
        H_s = list(H_m)
        h_neut_min = [0.0] * n_tot

        st_idx_strip = sec_map["STRIP"][0] if "STRIP" in sec_map else None
        n_steps = int(round(sim_time_min / dt))
        rep_every = max(1, int(round(rep_int / dt)))

        def record_snapshot(t_curr):
            src_A = MA_s if dyn_model == "MIXER_SETTLER" else MA_m
            src_O = MO_s if dyn_model == "MIXER_SETTLER" else MO_m
            src_H = H_s if dyn_model == "MIXER_SETTLER" else H_m

            pur_st = None
            if st_idx_strip is not None and ree_comps:
                tot_st = sum(src_A[st_idx_strip][rc] * eff_mw(rc) for rc in ree_comps)
                prim_st = src_A[st_idx_strip][ree_comps[0]] * eff_mw(ree_comps[0])
                pur_st = round((prim_st / tot_st * 100.0) if tot_st > 1e-12 else 0.0, 3)

            for m_idx in monitor_indices:
                hr_free_mon = src_O[m_idx].get(extractant_comp, 0.0) if extractant_comp else 0.0
                hr_dim_mon = hr_free_mon / dimer_n
                row = [round(t_curr, 2), m_idx + 1, stage_sec[m_idx], round(src_H[m_idx], 5), round(hr_dim_mon, 5)]
                for rc in ree_comps:
                    mw_m = eff_mw(rc)
                    row.append(round(src_A[m_idx][rc] * mw_m, 4))
                    row.append(round(src_O[m_idx][rc] * mw_m, 4))
                if pur_st is not None:
                    row.append(pur_st)
                transient_rows.append(row)

        for step in range(n_steps + 1):
            t_min = step * dt
            if step % rep_every == 0 or step == n_steps:
                record_snapshot(t_min)
            if step == n_steps:
                break

            N_old = {c: [VO_m[i] * MO_m[i][c] + VA_m[i] * MA_m[i][c] for i in range(n_tot)]
                     for c in all_comps if any(get_eq(i, c) is not None for i in range(n_tot))}
            H_old = list(H_m)

            for inner in range(25):
                max_d_diff = 0.0
                for i in range(n_tot):
                    h_v = max(H_m[i], h_floor if sap_frac > 0 else 1e-6)
                    hr_free_m = max(MO_m[i].get(extractant_comp, 0.0), 1e-5) if extractant_comp else 0.5
                    hr_v = max(hr_free_m / dimer_n, 1e-6)
                    for c in all_comps:
                        er = get_eq(i, c)
                        if er is None:
                            continue
                        if ext_type == "REE_DYNAMIC" and c in ree_comps:
                            p1, p2, p3, p4 = er["p1"], er["p2"], er["p3"], er["p4"]
                            keq = p1 if er["type"] == "CONSTANT_KEQ" else p1 * (h_v ** p4)
                            d_new = max(1e-12, min(1e6, keq * (hr_v ** p2) / (h_v ** p3)))
                            Keq_vals[i][c] = keq
                        else:
                            d_new = max(1e-12, er["p1"])
                        d_old = max(D_vals[i][c], 1e-12)
                        diff = abs(d_new - d_old) / max(d_new, d_old, 1e-12)
                        if diff > max_d_diff:
                            max_d_diff = diff
                        D_vals[i][c] = math.exp(0.5 * math.log(d_old) + 0.5 * math.log(d_new))

                for c in N_old:
                    for b_start, b_end in aq_blocks:
                        ns = b_end - b_start
                        a_v, b_v, c_v, d_v = [0.0]*ns, [0.0]*ns, [0.0]*ns, [0.0]*ns
                        for loc in range(ns):
                            g = b_start + loc
                            acc_c = (VO_m[g] * D_vals[g][c] + VA_m[g]) / dt
                            b_v[loc] = acc_c + QO_min[g] * D_vals[g][c] + QA_min[g]
                            rhs = FA_ext[g][c] + FO_ext[g][c] + N_old[c][g] / dt
                            if dyn_model == "MIXER_SETTLER":
                                if loc == 0:
                                    if g > 0:
                                        rhs += QO_min[g - 1] * MO_s[g - 1][c]
                                    elif org_recycle:
                                        rhs += QO_min[n_tot - 1] * MO_s[n_tot - 1][c]
                                else:
                                    rhs += QO_min[g - 1] * MO_s[g - 1][c]
                                if loc < ns - 1:
                                    rhs += QA_min[g + 1] * MA_s[g + 1][c]
                            else:
                                if loc > 0:
                                    a_v[loc] = -QO_min[g - 1] * D_vals[g - 1][c]
                                else:
                                    if g > 0:
                                        rhs += QO_min[g - 1] * MO_m[g - 1][c]
                                    elif org_recycle:
                                        rhs += QO_min[n_tot - 1] * MO_m[n_tot - 1][c]
                                if loc < ns - 1:
                                    c_v[loc] = -QA_min[g + 1]
                            d_v[loc] = rhs
                        x_sol = solve_tridiagonal(a_v, b_v, c_v, d_v)
                        for loc in range(ns):
                            g = b_start + loc
                            MA_m[g][c] = max(0.0, x_sol[loc])
                            MO_m[g][c] = D_vals[g][c] * MA_m[g][c]

                if ext_type == "REE_DYNAMIC" and extractant_comp and acid_comp:
                    for i in range(n_tot):
                        b_M = sum(dimer_n * (get_eq(i, r)["p2"] if get_eq(i, r) else 3.0) * MO_m[i][r] for r in ree_comps)
                        MO_m[i][extractant_comp] = max(1e-6, HR_tot_M[i] - b_M)

                    src_A_h = MA_s if dyn_model == "MIXER_SETTLER" else MA_m
                    src_H_h = H_s if dyn_model == "MIXER_SETTLER" else H_m
                    h_gen_min = [0.0] * n_tot
                    for i in range(n_tot):
                        up_i = aq_up[i]
                        g_min = 0.0
                        for r in ree_comps:
                            fa_in_r = FA_ext[i][r] + (QA_min[up_i] * src_A_h[up_i][r] if up_i is not None else 0.0)
                            er = get_eq(i, r)
                            g_min += (er["p3"] if er else 3.0) * (fa_in_r - QA_min[i] * MA_m[i][r])
                        h_gen_min[i] = g_min

                    h_neut_min = [0.0] * n_tot
                    sap_avail_min = sap_frac * (hr_total_stage[0] * 1000.0 / 60.0)
                    for b_idx, (b_start, b_end) in enumerate(aq_blocks):
                        if b_idx == 0 and sap_avail_min > 1e-12:
                            pos_g = sum(max(0.0, h_gen_min[g]) for g in range(b_start, b_end))
                            if pos_g > 1e-15:
                                alpha = min(1.0, sap_avail_min / pos_g)
                                for g in range(b_start, b_end):
                                    if h_gen_min[g] > 0.0:
                                        h_neut_min[g] = alpha * h_gen_min[g]
                                        sap_avail_min -= h_neut_min[g]
                        for g in range(b_end - 1, b_start - 1, -1):
                            up_g = aq_up[g]
                            h_up_flow = (QA_min[up_g] * (H_m[up_g] if dyn_model != "MIXER_SETTLER" else src_H_h[up_g])) if up_g is not None else 0.0
                            denom_h = (VA_m[g] / dt) + QA_min[g]
                            rhs_h = FA_ext[g][acid_comp] + h_up_flow + (VA_m[g] / dt) * H_old[g] + h_gen_min[g] - h_neut_min[g]
                            H_m[g] = max(h_floor if sap_frac > 0 else 1e-6, rhs_h / denom_h)

                if inner > 2 and max_d_diff < 1e-7:
                    break

            if dyn_model == "MIXER_SETTLER":
                for i in range(n_tot):
                    ro = (QO_min[i] * dt) / VO_s[i]
                    ra = (QA_min[i] * dt) / VA_s[i]
                    for c in all_comps:
                        MO_s[i][c] = (MO_s[i][c] + ro * MO_m[i][c]) / (1.0 + ro)
                        MA_s[i][c] = (MA_s[i][c] + ra * MA_m[i][c]) / (1.0 + ra)
                    H_s[i] = (H_s[i] + ra * H_m[i]) / (1.0 + ra)

        # Pass 1: Map final t = sim_time_min outlet concentrations into nA, nO (kmol/h)
        out_A = MA_s if dyn_model == "MIXER_SETTLER" else MA_m
        out_O = MO_s if dyn_model == "MIXER_SETTLER" else MO_m
        out_H = H_s if dyn_model == "MIXER_SETTLER" else H_m
        for i in range(n_tot):
            for c in all_comps:
                nA[i][c] = out_A[i][c] * QA[i]
                nO[i][c] = out_O[i][c] * QO[i]
            if acid_comp:
                nA[i][acid_comp] = out_H[i] * QA[i]
            if ext_type == "REE_DYNAMIC" and extractant_comp:
                b_i = sum(dimer_n * (get_eq(i, r)["p2"] if get_eq(i, r) else 3.0) * nO[i][r] for r in ree_comps)
                hr_bound[i] = b_i
                nO[i][extractant_comp] = max(1e-9, hr_total_stage[i] - b_i)

        # Pass 2: Compute stage-wise H+ generation & neutralization after ALL stages are updated
        for i in range(n_tot):
            h_gen[i] = 0.0
            h_neut[i] = h_neut_min[i] * 60.0 / 1000.0
            for r in ree_comps:
                up_i = aq_up[i]
                aq_in_i = (nA[up_i][r] if up_i is not None else 0.0) + nA_in[i][r]
                er = get_eq(i, r)
                h_gen[i] += (er["p3"] if er else 3.0) * (aq_in_i - nA[i][r])

        MA, MO, QA, QO, rhoA, rhoO = calc_props(nA, nO, hr_bound)
        for i in range(n_tot):
            if acid_comp:
                H_conc[i] = max(nA[i][acid_comp] / QA[i], h_floor if sap_frac > 0 else 1e-6)
            if extractant_comp:
                HR_dimer[i] = max((nO[i][extractant_comp] / QO[i]) / dimer_n, 1e-6)
        converged, iters, final_res = True, n_steps, 0.0

    # --------------------------------------------------------------------------
    # BRANCH B: STEADY-STATE ALGEBRAIC TRIDIAGONAL SOLVER
    # --------------------------------------------------------------------------
    else:
        omega = 0.20 if n_tot <= 6 else 0.12
        prev_res, converged, iters, final_res = 1e9, False, 0, 1e9
        org_rec_c = {c: 0.0 for c in all_comps}

        for it in range(1, max_iter + 1):
            iters = it
            E_calc = [{c: 0.0 for c in all_comps} for _ in range(n_tot)]

            for i in range(n_tot):
                for c in all_comps:
                    er = get_eq(i, c)
                    if er is None:
                        continue
                    if ext_type == "REE_DYNAMIC" and c in ree_comps:
                        eq_t = er["type"]
                        p1, p2, p3, p4 = er["p1"], er["p2"], er["p3"], er["p4"]
                        h_val = max(H_conc[i], h_floor if sap_frac > 0 else 1e-6)
                        hr_val = max(HR_dimer[i], 1e-6)
                        keq = p1 if eq_t == "CONSTANT_KEQ" else p1 * (h_val ** p4)
                        d_val = keq * (hr_val ** p2) / (h_val ** p3)
                        Keq_vals[i][c], D_vals[i][c] = keq, d_val
                        E_calc[i][c] = max(1e-12, min(1e6, d_val * (QO[i] / QA[i])))
                    else:
                        d_val = er["p1"]
                        D_vals[i][c] = d_val
                        E_calc[i][c] = max(1e-12, d_val * (QO[i] / QA[i]))

            res = 0.0
            for i in range(n_tot):
                for c in all_comps:
                    if get_eq(i, c) is not None:
                        diff = abs(E_calc[i][c] - E_old[i][c]) / max(abs(E_calc[i][c]), abs(E_old[i][c]), 1e-12)
                        if diff > res:
                            res = diff
            final_res = res
            if it > 3 and res <= tol:
                converged = True
                break
            if it > 3 and res > prev_res * 1.05:
                omega = max(0.03, omega * 0.8)
            prev_res = res

            for i in range(n_tot):
                for c in all_comps:
                    if get_eq(i, c) is not None:
                        if it == 1:
                            E_old[i][c] = E_calc[i][c]
                        else:
                            E_old[i][c] = math.exp((1.0 - omega) * math.log(max(E_old[i][c], 1e-12)) +
                                                   omega * math.log(max(E_calc[i][c], 1e-12)))

            for c in all_comps:
                if not any(get_eq(i, c) is not None for i in range(n_tot)):
                    continue
                for b_start, b_end in aq_blocks:
                    ns = b_end - b_start
                    a_v, b_v, c_v, d_v = [0.0]*ns, [0.0]*ns, [0.0]*ns, [0.0]*ns
                    for loc in range(ns):
                        g = b_start + loc
                        if loc > 0:
                            a_v[loc] = -E_old[g - 1][c]
                        b_v[loc] = 1.0 + E_old[g][c]
                        if loc < ns - 1:
                            c_v[loc] = -1.0
                        rhs = nA_in[g][c] + nO_in[g][c]
                        if loc == 0:
                            if g > 0:
                                rhs += nO[g - 1][c]
                            elif org_recycle:
                                rhs += org_rec_c[c]
                        d_v[loc] = rhs
                    x_aq = solve_tridiagonal(a_v, b_v, c_v, d_v)
                    for loc in range(ns):
                        g = b_start + loc
                        nA[g][c] = max(0.0, x_aq[loc])
                        nO[g][c] = max(0.0, E_old[g][c] * nA[g][c])
                if org_recycle:
                    org_rec_c[c] = nO[n_tot - 1][c]

            if ext_type == "REE_DYNAMIC":
                for i in range(n_tot):
                    b_i = sum(dimer_n * (get_eq(i, r)["p2"] if get_eq(i, r) else 3.0) * nO[i][r] for r in ree_comps)
                    hr_bound[i] = b_i
                    nO[i][extractant_comp] = max(1e-9, hr_total_stage[i] - b_i)

                for i in range(n_tot):
                    gen_i = 0.0
                    for r in ree_comps:
                        p_idx = aq_up[i]
                        aq_in_i = (nA[p_idx][r] if p_idx is not None else 0.0) + nA_in[i][r]
                        delta_n = aq_in_i - nA[i][r]
                        er = get_eq(i, r)
                        gen_i += (er["p3"] if er else 3.0) * delta_n
                    h_gen[i] = gen_i

                for i in range(n_tot):
                    h_neut[i] = 0.0
                sap_avail = sap_frac * hr_total_stage[0]

                for b_idx, (b_start, b_end) in enumerate(aq_blocks):
                    if b_idx == 0 and sap_avail > 1e-12:
                        pos_gen_tot = sum(max(0.0, h_gen[g]) for g in range(b_start, b_end))
                        if pos_gen_tot > 1e-15:
                            alpha = min(1.0, sap_avail / pos_gen_tot)
                            for g in range(b_start, b_end):
                                if h_gen[g] > 0.0:
                                    n_g = alpha * h_gen[g]
                                    h_neut[g] = n_g
                                    sap_avail -= n_g
                    for g in range(b_end - 1, b_start - 1, -1):
                        h_prev = nA[g + 1][acid_comp] if (g + 1 < b_end) else 0.0
                        nA[g][acid_comp] = max(1e-9, h_prev + nA_in[g][acid_comp] + h_gen[g] - h_neut[g])
                    if b_idx == 0 and sap_avail > 1e-12:
                        avail_raff = max(0.0, nA[b_start][acid_comp] - h_floor * QA[b_start])
                        extra_n = min(sap_avail, avail_raff)
                        if extra_n > 0.0:
                            h_neut[b_start] += extra_n
                            nA[b_start][acid_comp] -= extra_n
                            sap_avail -= extra_n

            MA, MO, QA, QO, rhoA, rhoO = calc_props(nA, nO, hr_bound)
            for i in range(n_tot):
                if acid_comp:
                    H_conc[i] = max(nA[i][acid_comp] / QA[i], h_floor if sap_frac > 0 else 1e-6)
                if extractant_comp:
                    HR_dimer[i] = max((nO[i][extractant_comp] / QO[i]) / dimer_n, 1e-6)

    ind_mb = {}
    for c in all_comps:
        mw_c = eff_mw(c)
        m_in = sum(nA_in[i][c] + nO_in[i][c] for i in range(n_tot)) * mw_c
        net_rxn = ((sum(h_gen) - sum(h_neut)) * mw_c) if (ext_type == "REE_DYNAMIC" and c == acid_comp) else 0.0
        if c == extractant_comp and ext_type == "REE_DYNAMIC":
            m_out = (nO[n_tot - 1][c] + hr_bound[n_tot - 1]) * mw_c
        elif c in ree_comps and org_recycle:
            m_out = 0.0
        else:
            m_out = nO[n_tot - 1][c] * mw_c
        for b_start, _ in aq_blocks:
            m_out += nA[b_start][c] * mw_c
        abs_err = abs((m_in + net_rxn) - m_out)
        rel_err = abs_err / max(abs(m_in + net_rxn), 1e-15) * 100.0
        ind_mb[c] = {"m_in": m_in, "net_rxn": net_rxn, "m_out": m_out, "abs_err": abs_err, "rel_err": rel_err}

    max_loading = max((hr_bound[i] / max(hr_total_stage[i], 1e-12) * 100.0) for i in range(n_tot)) if extractant_comp else 0.0

    return {
        "sim_mode": sim_mode, "dyn_model": dyn_model,
        "converged": converged, "iterations": iters, "residual": final_res,
        "ext_type": ext_type, "density_model": density_model,
        "ligand_basis": ligand_basis, "dimer_n": dimer_n,
        "sap_frac": sap_frac, "max_loading": max_loading,
        "sections": sections, "sec_map": sec_map, "stage_sec": stage_sec,
        "aq_blocks": aq_blocks, "n_tot": n_tot, "all_comps": all_comps,
        "ree_comps": ree_comps, "extractant": extractant_comp, "acid": acid_comp,
        "ree_meta": ree_meta, "nA_in": nA_in, "nO_in": nO_in, "nA": nA, "nO": nO,
        "QA": QA, "QO": QO, "MA": MA, "MO": MO, "rhoA": rhoA, "rhoO": rhoO,
        "H_conc": H_conc, "HR_dimer": HR_dimer, "hr_bound": hr_bound,
        "h_gen": h_gen, "h_neut": h_neut, "D": D_vals, "Keq": Keq_vals,
        "ind_mb": ind_mb, "anion_aq": anion_aq, "anion_mw_avg": anion_mw_avg,
        "eff_mw": eff_mw, "org_recycle": org_recycle, "scrub_recycle": scrub_recycle,
        "transient_rows": transient_rows
    }


# ==============================================================================
# 5. NULL-SAFE DWSIM STREAM READERS / WRITERS
# ==============================================================================
def read_dwsim_inlet(sobj):
    overall = sobj.Phases[0]
    comp_names, z_vals, mws = [], [], []
    for kvp in overall.Compounds:
        cobj = kvp.Value
        cname = str(cobj.Name)
        mf = cobj.MoleFraction
        z_v = float(mf) if mf is not None else 0.0
        mw_v = float(cobj.ConstantProperties.Molar_Weight) if cobj.ConstantProperties is not None else 18.015
        comp_names.append(cname)
        z_vals.append(z_v)
        mws.append(mw_v)

    mf_raw = None
    try:
        mf_raw = sobj.GetMolarFlow()
    except Exception:
        mf_raw = None
    if mf_raw is None:
        mf_raw = overall.Properties.molarflow
    tot_mol_s = float(mf_raw) if mf_raw is not None else 0.0
    return comp_names, z_vals, mws, (tot_mol_s * 3600.0 / 1000.0)


def get_stream_tp(sobj):
    T_k, P_pa = 298.15, 101325.0
    if sobj is None:
        return T_k, P_pa
    try:
        t_val = sobj.GetTemperature()
        if t_val is not None and float(t_val) > 0:
            T_k = float(t_val)
    except Exception:
        pass
    try:
        p_val = sobj.GetPressure()
        if p_val is not None and float(p_val) > 0:
            P_pa = float(p_val)
    except Exception:
        pass
    return T_k, P_pa


def write_dwsim_outlet(stream, comp_names, molar_flows_kmol_h, ref_stream):
    if stream is None:
        return
    tot_kmol_h = sum(molar_flows_kmol_h.values())
    tot_mol_s = tot_kmol_h * 1000.0 / 3600.0
    z_list = [(molar_flows_kmol_h.get(c, 0.0) / tot_kmol_h) if tot_kmol_h > 1e-15 else 0.0 for c in comp_names]

    T_k, P_pa = get_stream_tp(ref_stream)
    stream.SetTemperature(T_k)
    stream.SetPressure(P_pa)
    stream.SetMolarFlow(tot_mol_s)
    try:
        if HAS_DOTNET:
            stream.SetOverallComposition(System.Array[System.Double](z_list))
        else:
            stream.SetOverallComposition(z_list)
    except Exception:
        overall = stream.Phases[0]
        for idx, cname in enumerate(comp_names):
            if overall.Compounds.ContainsKey(cname):
                overall.Compounds[cname].MoleFraction = z_list[idx]


# ==============================================================================
# 6. COMPREHENSIVE RESULTS & DIAGNOSTICS REPORTER
# ==============================================================================
def write_all_results(adapter, start_row, clear_rows, config, comp_rules, res):
    adapter.clear_range(start_row, clear_rows, 14)
    r = start_row

    max_mb = max([v["rel_err"] for v in res["ind_mb"].values()]) if res["ind_mb"] else 0.0
    mb_limit = 1.0 if res["sim_mode"] == "DYNAMIC" else 1e-2
    tot_aq_in = sum(sum(res["nA_in"][i][c] * res["eff_mw"](c) for c in res["all_comps"]) for i in range(res["n_tot"]))
    tot_org_in = sum(sum(res["nO_in"][i][c] * res["eff_mw"](c) for c in res["all_comps"]) for i in range(res["n_tot"]))
    tot_org_out = res["MO"][res["n_tot"] - 1]
    raf_idx = res["sec_map"]["EXT"][0] if "EXT" in res["sec_map"] else 0
    tot_raf = res["MA"][raf_idx]
    load_note = "%.2f%% (OK)" % res["max_loading"] if res["max_loading"] <= 80.0 else "%.2f%% (HIGH - Gel Risk)" % res["max_loading"]
    mode_label = ("%s (%s)" % (res["sim_mode"], res["dyn_model"])) if res["sim_mode"] == "DYNAMIC" else "STEADY"

    # --- 1. [RESULTS] ---
    adapter.write_row(r, ["[RESULTS]"]); r += 1
    summary = [
        ("Status", "OK" if (res["converged"] and max_mb < mb_limit) else "WARNING"),
        ("Simulation Mode", mode_label),
        ("Extraction Type", res["ext_type"]),
        ("Number of Stages", "%d (EXT=%s, SCRUB=%s, STRIP=%s)" % (
            res["n_tot"], config.get("N_EXT_STAGES", 0),
            config.get("N_SCRUB_STAGES", 0), config.get("N_STRIP_STAGES", 0))),
        ("Density Model", res["density_model"]),
        ("Ligand Basis", "%s (n=%.1f)" % (res["ligand_basis"], res["dimer_n"])),
        ("Saponification (%)", round(res["sap_frac"] * 100.0, 2)),
        ("Max Organic Loading (%)", load_note),
        ("Organic Recycle / Scrub Recycle", "%s / %s" % (res["org_recycle"], res["scrub_recycle"])),
        ("Convergence", "Completed (%d steps)" % res["iterations"] if res["sim_mode"] == "DYNAMIC" else ("Converged" if res["converged"] else "Not Converged")),
        ("Iterations / Residual", "%d / %.3e" % (res["iterations"], res["residual"])),
        ("Max Independent MB Error (%)", round(max_mb, 6)),
        ("Total Aqueous In (kg/h)", round(tot_aq_in, 8)),
        ("Total Organic In (kg/h)", round(tot_org_in, 8)),
        ("Total Organic Out (kg/h)", round(tot_org_out, 8)),
        ("Raffinate Out (kg/h)", round(tot_raf, 8)),
        ("Organic / Raffinate Density (kg/m3)", "%.4f / %.4f" % (res["rhoO"][res["n_tot"] - 1], res["rhoA"][raf_idx])),
        ("Timestamp", "Run: " + datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]
    for k, v in summary:
        adapter.write_row(r, [k, v]); r += 1
    r += 1

    # --- 1B. [TRANSIENT_RESULTS] (All monitored stages across simulation time) ---
    if res["sim_mode"] == "DYNAMIC" and res["transient_rows"]:
        adapter.write_row(r, ["[TRANSIENT_RESULTS]"]); r += 1
        t_headers = ["Time (min)", "Stage", "Section", "[H+] (mol/L)", "[HR_dimer]_free (mol/L)"]
        for rc in res["ree_comps"]:
            t_headers.append("%s C_Aq (g/L)" % rc)
            t_headers.append("%s C_Org (g/L)" % rc)
        if "STRIP" in res["sec_map"] and res["ree_comps"]:
            t_headers.append("Strip Prod %s Purity (%%)" % res["ree_comps"][0])
        adapter.write_row(r, t_headers); r += 1
        for trow in res["transient_rows"]:
            adapter.write_row(r, trow); r += 1
        r += 1

    # --- 2. [REE_CIRCUIT_PERFORMANCE] ---
    adapter.write_row(r, ["[REE_CIRCUIT_PERFORMANCE]"]); r += 1
    adapter.write_row(r, [
        "REE Component", "Ext/Overall Rec (%)", "Loaded Org Purity (%)",
        "Scrubbed (%) from Org", "Scrubbed Org Purity (%)",
        "Strip Eff (%)", "Strip Prod (g/L REE)", "Final Product Purity (%)"
    ]); r += 1

    ext_end = (res["sec_map"]["EXT"][1] - 1) if "EXT" in res["sec_map"] else None
    sc_end = (res["sec_map"]["SCRUB"][1] - 1) if "SCRUB" in res["sec_map"] else None
    st_start = res["sec_map"]["STRIP"][0] if "STRIP" in res["sec_map"] else None
    st_end = (res["sec_map"]["STRIP"][1] - 1) if "STRIP" in res["sec_map"] else None

    tot_lo_ree = sum(res["nO"][ext_end][rc] * res["eff_mw"](rc) for rc in res["ree_comps"]) if ext_end is not None else 0.0
    tot_sc_ree = sum(res["nO"][sc_end][rc] * res["eff_mw"](rc) for rc in res["ree_comps"]) if sc_end is not None else 0.0
    tot_st_ree = sum(res["nA"][st_start][rc] * res["eff_mw"](rc) for rc in res["ree_comps"]) if st_start is not None else 0.0

    for rc in res["ree_comps"]:
        mw_m = res["eff_mw"](rc)
        if "EXT" in res["sec_map"]:
            b0_start, b0_end = res["aq_blocks"][0]
            f_in = sum(res["nA_in"][i][rc] for i in range(b0_start, b0_end))
            f_raf = res["nA"][b0_start][rc]
            ext_eff = ((f_in - f_raf) / f_in * 100.0) if f_in > 1e-15 else 0.0
            lo_pur = (res["nO"][ext_end][rc] * mw_m / tot_lo_ree * 100.0) if tot_lo_ree > 1e-15 else 0.0
        else:
            ext_eff, lo_pur = 0.0, 0.0

        if sc_end is not None and ext_end is not None:
            org_in_sc = res["nO"][ext_end][rc]
            org_out_sc = res["nO"][sc_end][rc]
            scrub_pct = ((org_in_sc - org_out_sc) / org_in_sc * 100.0) if org_in_sc > 1e-15 else 0.0
            sc_pur = (org_out_sc * mw_m / tot_sc_ree * 100.0) if tot_sc_ree > 1e-15 else 0.0
        else:
            scrub_pct, sc_pur = 0.0, 0.0

        if st_start is not None:
            org_in_st = res["nO"][st_start - 1][rc] if st_start > 0 else res["nO_in"][0][rc]
            org_out_st = res["nO"][st_end][rc]
            strip_eff = ((org_in_st - org_out_st) / org_in_st * 100.0) if org_in_st > 1e-15 else 0.0
            c_st_prod = res["nA"][st_start][rc] * mw_m / res["QA"][st_start]
            st_pur = (res["nA"][st_start][rc] * mw_m / tot_st_ree * 100.0) if tot_st_ree > 1e-15 else 0.0
        else:
            strip_eff, c_st_prod, st_pur = 0.0, 0.0, 0.0

        adapter.write_row(r, [
            rc, round(ext_eff, 4), round(lo_pur, 4),
            round(scrub_pct, 4), round(sc_pur, 4),
            round(strip_eff, 4), round(c_st_prod, 4), round(st_pur, 4)
        ]); r += 1

    if len(res["ree_comps"]) >= 2:
        r += 1
        adapter.write_row(r, ["[SEPARATION_FACTORS_BETA]"]); r += 1
        adapter.write_row(r, ["Pair (A / B)", "Avg Beta (EXT)", "Avg Beta (SCRUB)", "Avg Beta (Overall)"]); r += 1
        for idx_a in range(len(res["ree_comps"])):
            for idx_b in range(idx_a + 1, len(res["ree_comps"])):
                ca, cb = res["ree_comps"][idx_a], res["ree_comps"][idx_b]
                def avg_beta(rng):
                    vals = [res["D"][i][ca] / res["D"][i][cb] for i in rng if res["D"][i][cb] > 1e-12]
                    return (sum(vals) / len(vals)) if vals else 0.0
                b_ext = avg_beta(range(*res["sec_map"]["EXT"])) if "EXT" in res["sec_map"] else 0.0
                b_scr = avg_beta(range(*res["sec_map"]["SCRUB"])) if "SCRUB" in res["sec_map"] else 0.0
                b_all = avg_beta(range(res["n_tot"]))
                adapter.write_row(r, ["%s / %s" % (ca, cb), round(b_ext, 4), round(b_scr, 4), round(b_all, 4)]); r += 1
    r += 1

    # --- 3. [STAGE_RESULTS] ---
    adapter.write_row(r, ["[STAGE_RESULTS]"]); r += 1
    adapter.write_row(r, [
        "Stage", "Section", "A_out (kg/h)", "O_out (kg/h)", "Q_A (m3/h)", "Q_O (m3/h)",
        "rho_A (kg/m3)", "rho_O (kg/m3)", "[HR_dimer]_free (mol/L)", "[H+] (mol/L)", "H+_Gen (kmol/h)"
    ]); r += 1
    for i in range(res["n_tot"]):
        adapter.write_row(r, [
            i + 1, res["stage_sec"][i], round(res["MA"][i], 8), round(res["MO"][i], 8),
            round(res["QA"][i], 8), round(res["QO"][i], 8), round(res["rhoA"][i], 6),
            round(res["rhoO"][i], 6), round(res["HR_dimer"][i], 8), round(res["H_conc"][i], 8),
            round(res["h_gen"][i], 8)
        ]); r += 1
    r += 1

    # --- 4. [STAGE_CONCENTRATIONS] ---
    adapter.write_row(r, ["[STAGE_CONCENTRATIONS]"]); r += 1
    adapter.write_row(r, [
        "Stage", "Section", "Component", "C_Aq (g/L)", "C_Org_Free (g/L)",
        "C_Org_Total (g/L)", "D_k", "Keq_j"
    ]); r += 1
    for i in range(res["n_tot"]):
        for c in res["all_comps"]:
            mw_c = res["eff_mw"](c)
            c_aq = res["nA"][i][c] * mw_c / res["QA"][i]
            c_org_f = res["nO"][i][c] * mw_c / res["QO"][i]
            c_org_t = ((res["nO"][i][c] + res["hr_bound"][i]) * mw_c / res["QO"][i]) if (c == res["extractant"] and res["ext_type"] == "REE_DYNAMIC") else c_org_f
            adapter.write_row(r, [
                i + 1, res["stage_sec"][i], c, round(c_aq, 8), round(c_org_f, 8),
                round(c_org_t, 8), round(res["D"][i][c], 8), round(res["Keq"][i][c], 8)
            ]); r += 1
    r += 1

    # --- 5. [COMPONENT_PERFORMANCE] ---
    adapter.write_row(r, ["[COMPONENT_PERFORMANCE]"]); r += 1
    adapter.write_row(r, [
        "Component", "Role", "Total In (kg/h)", "Raffinate R (kg/h)",
        "Scrub Disch (kg/h)", "Strip Prod (kg/h)", "Org Out (kg/h)",
        "Avg D_k (EXT)", "Ind. MB Error (%)"
    ]); r += 1
    for c in res["all_comps"]:
        mw_c = res["eff_mw"](c)
        role = comp_rules[c]["role"]
        m_in = res["ind_mb"][c]["m_in"]
        m_raf = (res["nA"][res["sec_map"]["EXT"][0]][c] * mw_c) if "EXT" in res["sec_map"] else 0.0
        m_scr = (res["nA"][res["sec_map"]["SCRUB"][0]][c] * mw_c) if ("SCRUB" in res["sec_map"] and not res["scrub_recycle"]) else 0.0
        m_str = (res["nA"][res["sec_map"]["STRIP"][0]][c] * mw_c) if "STRIP" in res["sec_map"] else 0.0
        m_org = ((res["nO"][-1][c] + res["hr_bound"][-1]) * mw_c) if (c == res["extractant"] and res["ext_type"] == "REE_DYNAMIC") else (res["nO"][-1][c] * mw_c)
        ext_ds = [res["D"][i][c] for i in range(*res["sec_map"]["EXT"])] if "EXT" in res["sec_map"] else [0.0]
        avg_d = sum(ext_ds) / len(ext_ds)
        adapter.write_row(r, [
            c, role, round(m_in, 8), round(m_raf, 8), round(m_scr, 8),
            round(m_str, 8), round(m_org, 8), round(avg_d, 8), round(res["ind_mb"][c]["rel_err"], 6)
        ]); r += 1
    r += 1

    # --- 6. [EXTRACTANT_AND_ACID_BALANCE] ---
    if res["ext_type"] == "REE_DYNAMIC" and res["extractant"] and res["acid"]:
        ext_c, ac_c = res["extractant"], res["acid"]
        mw_hr = res["eff_mw"](ext_c)
        hr_in = sum(res["nO_in"][i][ext_c] for i in range(res["n_tot"]))
        hr_f_out = res["nO"][-1][ext_c]
        hr_b_out = res["hr_bound"][-1]
        hr_disc = abs(hr_in - (hr_f_out + hr_b_out))

        h_in = sum(res["nA_in"][i][ac_c] for i in range(res["n_tot"]))
        h_gen_ext = sum(res["h_gen"][i] for i in range(*res["sec_map"]["EXT"])) if "EXT" in res["sec_map"] else 0.0
        h_gen_scr = sum(res["h_gen"][i] for i in range(*res["sec_map"]["SCRUB"])) if "SCRUB" in res["sec_map"] else 0.0
        h_gen_str = sum(res["h_gen"][i] for i in range(*res["sec_map"]["STRIP"])) if "STRIP" in res["sec_map"] else 0.0
        h_gen_tot = sum(res["h_gen"])
        h_neut_tot = sum(res["h_neut"])
        h_out = sum(res["nA"][b_start][ac_c] for b_start, _ in res["aq_blocks"])
        h_disc = abs((h_in + h_gen_tot - h_neut_tot) - h_out)

        adapter.write_row(r, ["[EXTRACTANT_AND_ACID_BALANCE]"]); r += 1
        bal_rows = [
            ("Total Extractant In (kmol/h | kg/h)", "%.8f | %.8f" % (hr_in, hr_in * mw_hr)),
            ("Free Extractant in Org Out (kmol/h | kg/h)", "%.8f | %.8f" % (hr_f_out, hr_f_out * mw_hr)),
            ("Bound Extractant in Org Out (kmol/h | kg/h)", "%.8f | %.8f" % (hr_b_out, hr_b_out * mw_hr)),
            ("Free Extractant in Raffinate R (kmol/h)", 0.0),
            ("Extractant Balance Discrepancy (kmol/h | kg/h)", "%.3e | %.3e" % (hr_disc, hr_disc * mw_hr)),
            ("Initial Acid H+ In (kmol/h)", round(h_in, 8)),
            ("H+ Generated in Extraction (kmol/h)", round(h_gen_ext, 8)),
            ("H+ Net Change in Scrubbing (kmol/h)", round(h_gen_scr, 8)),
            ("H+ Consumed in Stripping (kmol/h)", round(h_gen_str, 8)),
            ("Overall Circuit Net H+ Reaction (kmol/h)", round(h_gen_tot, 8)),
            ("H+ Neutralized by Saponification (kmol/h)", round(h_neut_tot, 8)),
            ("Total Acid H+ Out (kmol/h)", round(h_out, 8)),
            ("Acid Balance Discrepancy (kmol/h)", round(h_disc, 10)),
            ("Final [H+] Raffinate (mol/L)", round(res["H_conc"][raf_idx], 6)),
        ]
        for k, v in bal_rows:
            adapter.write_row(r, [k, v]); r += 1
        r += 1

    # --- 7. [PHASE_CONSISTENCY_DIAGNOSTICS] ---
    adapter.write_row(r, ["[PHASE_CONSISTENCY_DIAGNOSTICS]"]); r += 1
    adapter.write_row(r, [
        "Stage", "Section", "rho_Org (kg/m3)", "Sum C_Org (g/L)", "Org Density Diff (g/L)",
        "rho_Aq (kg/m3)", "Sum C_Aq (g/L)", "Aq Density Diff (g/L)"
    ]); r += 1
    for i in range(res["n_tot"]):
        sum_c_org = sum(((res["nO"][i][c] + (res["hr_bound"][i] if (c == res["extractant"] and res["ext_type"] == "REE_DYNAMIC") else 0.0)) * res["eff_mw"](c) / res["QO"][i]) for c in res["all_comps"])
        sum_c_aq = (sum(res["nA"][i][c] * res["eff_mw"](c) for c in res["all_comps"]) + res["anion_aq"][i] * res["anion_mw_avg"]) / res["QA"][i]
        adapter.write_row(r, [
            i + 1, res["stage_sec"][i],
            round(res["rhoO"][i], 6), round(sum_c_org, 6), round(abs(res["rhoO"][i] - sum_c_org), 8),
            round(res["rhoA"][i], 6), round(sum_c_aq, 6), round(abs(res["rhoA"][i] - sum_c_aq), 8)
        ]); r += 1
    r += 1

    # --- 8. [INDEPENDENT_MASS_BALANCE] ---
    adapter.write_row(r, ["[INDEPENDENT_MASS_BALANCE]"]); r += 1
    adapter.write_row(r, ["Component", "Mass In (kg/h)", "Net Reaction (kg/h)", "Mass Out (kg/h)", "Abs Error (kg/h)", "Rel Error (%)"]); r += 1
    for c in res["all_comps"]:
        mb = res["ind_mb"][c]
        adapter.write_row(r, [
            c, round(mb["m_in"], 8), round(mb["net_rxn"], 8), round(mb["m_out"], 8),
            round(mb["abs_err"], 10), round(mb["rel_err"], 6)
        ]); r += 1


# ==============================================================================
# 7. MAIN EXECUTION
# ==============================================================================
def main():
    adapter = DWSIMSpreadsheetAdapter(Flowsheet)
    config, comp_rules, in_rules, out_rules, eq_rules, end_eq_row = parse_spreadsheet(adapter)

    port_in = {("ims%d" % k): globals().get("ims%d" % k, None) for k in range(1, 7)}
    port_out = {("oms%d" % k): globals().get("oms%d" % k, None) for k in range(1, 7)}

    inlets_data, comp_props = {}, {}
    ref_aq, ref_org, dwsim_comp_names = None, None, []

    for pname, sobj in port_in.items():
        if sobj is None:
            continue
        stag = sobj.GraphicObject.Tag if (hasattr(sobj, "GraphicObject") and sobj.GraphicObject is not None) else pname
        comp_names, z_vals, mws, tot_kmol_h = read_dwsim_inlet(sobj)
        dwsim_comp_names = comp_names
        mflows = {}
        for idx, cname in enumerate(comp_names):
            mflows[cname] = z_vals[idx] * tot_kmol_h
            if cname not in comp_props:
                role = comp_rules.get(cname, {}).get("role", "INERT_AQ")
                rho_ov = comp_rules.get(cname, {}).get("rho_override")
                def_rho = (safe_float(config.get("DEFAULT_EXTRACT_DENSITY", 826.0), 826.0)
                           if role in ("EXTRACTANT", "DILUENT", "SOLVENT", "INERT_ORG")
                           else safe_float(config.get("DEFAULT_RAFFINATE_DENSITY", 1000.0), 1000.0))
                comp_props[cname] = {"mw": mws[idx], "rho": rho_ov if rho_ov else def_rho}
        inlets_data[stag] = {"port": pname, "molar_flows": mflows}

        rule = in_rules.get(stag, in_rules.get(pname, {}))
        if rule.get("side", "A") in ("O", "ORG", "ORGANIC", "SOLVENT"):
            if ref_org is None:
                ref_org = sobj
        else:
            if ref_aq is None:
                ref_aq = sobj

    if not inlets_data:
        raise ValueError("No connected inlet material streams found (ims1-ims6).")
    if ref_org is None:
        ref_org = ref_aq
    if ref_aq is None:
        ref_aq = ref_org

    res = solve_integrated_circuit(config, comp_rules, in_rules, eq_rules, inlets_data, comp_props)

    clear_rows = int(safe_float(config.get("CLEAR_RESULT_ROWS", 1000), 1000))
    write_all_results(adapter, end_eq_row + 2, clear_rows, config, comp_rules, res)

    def build_aq_out(stg_idx):
        flows = {}
        for c in dwsim_comp_names:
            if c in res["ree_meta"]:
                flows[c] = res["nA"][stg_idx].get(c, 0.0) / res["ree_meta"][c]["metal_atoms"]
            else:
                flows[c] = res["nA"][stg_idx].get(c, 0.0)
        return flows

    def build_org_out(stg_idx):
        flows = {}
        for c in dwsim_comp_names:
            if c in res["ree_meta"]:
                flows[c] = res["nO"][stg_idx].get(c, 0.0) / res["ree_meta"][c]["metal_atoms"]
            elif c == res["extractant"]:
                flows[c] = res["nO"][stg_idx].get(c, 0.0) + res["hr_bound"][stg_idx]
            else:
                flows[c] = res["nO"][stg_idx].get(c, 0.0)
        return flows

    for pname, sobj in port_out.items():
        if sobj is None:
            continue
        stag = sobj.GraphicObject.Tag if (hasattr(sobj, "GraphicObject") and sobj.GraphicObject is not None) else pname
        rule = out_rules.get(stag, out_rules.get(pname, None))
        if rule is None:
            continue
        stg_idx = rule["stage"] - 1
        if stg_idx < 0 or stg_idx >= res["n_tot"]:
            raise ValueError("Outlet %s assigned to stage %d (valid range: 1 to %d)." % (stag, stg_idx + 1, res["n_tot"]))
        if rule["side"] in ("O", "ORG", "ORGANIC", "SOLVENT", "EXTRACT"):
            write_dwsim_outlet(sobj, dwsim_comp_names, build_org_out(stg_idx), ref_org)
        else:
            write_dwsim_outlet(sobj, dwsim_comp_names, build_aq_out(stg_idx), ref_aq)

    max_mb = max([v["rel_err"] for v in res["ind_mb"].values()]) if res["ind_mb"] else 0.0
    mb_limit = 1.0 if res["sim_mode"] == "DYNAMIC" else 1e-2
    Flowsheet.WriteMessage("Integrated REE Circuit [%s] (%d stages, SAP=%.0f%%): %s (%d iters/steps, res=%.2e, max MB err=%.4f%%, max load=%.1f%%)" % (
        res["sim_mode"], res["n_tot"], res["sap_frac"] * 100.0,
        "OK" if (res["converged"] and max_mb < mb_limit) else "WARN",
        res["iterations"], res["residual"], max_mb, res["max_loading"]))


main()
