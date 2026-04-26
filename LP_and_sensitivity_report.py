# LP_and_sensitivity_report.py
# Numeric LP solver macro for LibreOffice Calc.
#
# Run the solve_and_report macro.  A dialog prompts for:
#   - Decision variable cells  (range whose values the solver may change, e.g. B2:B5)
#   - Objective cell            (single formula cell to optimise, e.g. B10)
#   - Direction                 (MIN or MAX)
#   - Constraints               (one per line:  CELL OP VALUE, e.g. B7 <= 100)
#   - Non-negative flag         (whether all decision variables must be >= 0)
#   - Report cell               (top-left cell for the sensitivity table, e.g. D1)
#
# LP coefficients are determined automatically by perturbing each decision
# variable by a small delta and observing the change in objective / constraint
# cells, so the user never has to write out the analytic equations.
# Requires that all formula cells involved are linear in the decision variables.
#
# Sensitivity report columns (one row per decision variable):
#   Cell | Final Value | Reduced Cost | Obj. Coefficient
#        | Allowable Increase | Allowable Decrease
#
# Reduced cost: for non-basic variables this shows how much the objective
# coefficient must improve before the variable enters the optimal solution.
# For basic variables it is always 0.
#
# Allowable increase/decrease: how much the objective coefficient can change
# without altering the optimal basis (i.e., which variables are non-zero).
# 1E+30 means the coefficient can change without limit in that direction.

import json
import os
import re
import subprocess
import sys

import unohelper
from com.sun.star.awt import XActionListener

desktop = XSCRIPTCONTEXT.getDesktop()
model   = desktop.getCurrentComponent()

_STATE_FILE = os.path.join(
    os.path.expanduser("~"),
    ".config", "libreoffice", "4", "user", "Scripts", "python", "SolveLP_state.json",
)

def _load_state():
    try:
        with open(_STATE_FILE) as f:
            return json.load(f)
    except Exception:
        return {}

def _save_state(state):
    try:
        with open(_STATE_FILE, "w") as f:
            json.dump(state, f, indent=2)
    except Exception:
        pass


# ── utilities ─────────────────────────────────────────────────────────────────

def _sheet():
    return model.getCurrentController().getActiveSheet()


def _message(title, text):
    win = model.getCurrentController().getFrame().getContainerWindow()
    from com.sun.star.awt.MessageBoxType    import INFOBOX
    from com.sun.star.awt.MessageBoxButtons import BUTTONS_OK
    win.getToolkit().createMessageBox(win, INFOBOX, BUTTONS_OK, title, text).execute()


def _cell_name(row, col):
    """0-indexed (row, col) -> 'B3' style address string."""
    name, c = "", col
    while True:
        name = chr(65 + c % 26) + name
        # Excel columns are 1-indexed per digit (A=1 … Z=26, then AA=27 …),
        # so subtract 1 before shifting to the next digit to keep the arithmetic
        # in sync with that offset.
        c    = c // 26 - 1
        if c < 0:
            break
    return f"{name}{row + 1}"


def _parse_range(s):
    """'B2:B5' or 'B2' -> list of (row, col) tuples (0-indexed)."""
    try:
        addr = _sheet().getCellRangeByName(s.strip().upper()).getRangeAddress()
        return [
            (r, c)
            for r in range(addr.StartRow,    addr.EndRow    + 1)
            for c in range(addr.StartColumn, addr.EndColumn + 1)
        ]
    except Exception as exc:
        raise ValueError(f"Invalid range '{s}': {exc}") from exc


def _parse_constraints(text):
    """
    Parse one constraint per line of the form  CELL OP VALUE, e.g.:
        B7 <= 100
        B8 >= 0
        B9 = 50.5
    Returns list of dicts: {cell: (row, col), op: str, rhs: float}
    """
    pat = re.compile(
        r'^([A-Za-z]+\d+)\s*(<=|>=|=)\s*([+-]?\d*\.?\d+(?:[eE][+-]?\d+)?)$'
    )
    result = []
    for n, raw in enumerate(text.strip().splitlines(), 1):
        line = raw.strip()
        if not line:
            continue
        m = pat.match(line)
        if not m:
            raise ValueError(
                f"Line {n}: cannot parse '{line}'\n"
                "Format: CELL OP VALUE  (e.g.  B7 <= 100)"
            )
        cells = _parse_range(m.group(1))
        if len(cells) != 1:
            raise ValueError(f"Line {n}: constraint must reference a single cell.")
        result.append({"cell": cells[0], "op": m.group(2), "rhs": float(m.group(3))})
    return result


def ensure_scipy():
    try:
        import scipy  # noqa: F401
    except ImportError:
        target = os.path.join(
            os.path.expanduser("~"),
            ".config/libreoffice/4/user/Scripts/python/pythonpath",
        )
        os.makedirs(target, exist_ok=True)
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "--target", target, "scipy"]
        )
        sys.path.insert(0, target)


# ── input dialog ──────────────────────────────────────────────────────────────

def _run_dialog():
    """Show the solver dialog.  Returns a dict of user inputs, or None if cancelled."""

    prev = _load_state()

    ctx  = XSCRIPTCONTEXT.getComponentContext()
    smgr = ctx.ServiceManager

    W, H = 168, 168
    dm = smgr.createInstance("com.sun.star.awt.UnoControlDialogModel")
    dm.Width, dm.Height = W, H
    dm.Title     = "LP Solver"
    dm.Closeable = True
    dm.Moveable  = True

    PAD = 6

    def lbl(name, x, y, w, h, text):
        m = dm.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
        m.PositionX, m.PositionY, m.Width, m.Height, m.Label = x, y, w, h, text
        dm.insertByName(name, m)

    def edit(name, x, y, w, h, text="", multi=False):
        m = dm.createInstance("com.sun.star.awt.UnoControlEditModel")
        m.PositionX, m.PositionY, m.Width, m.Height, m.Text = x, y, w, h, text
        if multi:
            m.MultiLine = True
            m.VScroll   = True
        dm.insertByName(name, m)

    def dropdown(name, x, y, w, h, items, sel=0):
        m = dm.createInstance("com.sun.star.awt.UnoControlListBoxModel")
        m.PositionX, m.PositionY, m.Width, m.Height = x, y, w, h
        m.StringItemList = tuple(items)
        m.SelectedItems  = (sel,)
        m.Dropdown       = True
        dm.insertByName(name, m)

    def checkbox(name, x, y, w, h, label, checked=True):
        m = dm.createInstance("com.sun.star.awt.UnoControlCheckBoxModel")
        m.PositionX, m.PositionY, m.Width, m.Height = x, y, w, h
        m.Label, m.State = label, int(checked)
        dm.insertByName(name, m)

    def button(name, x, y, w, h, label):
        m = dm.createInstance("com.sun.star.awt.UnoControlButtonModel")
        m.PositionX, m.PositionY, m.Width, m.Height, m.Label = x, y, w, h, label
        dm.insertByName(name, m)

    # Row 1 – decision variables
    lbl ("lbl_v", PAD, 6,  78, 8, "Decision variables:")
    edit("ed_v",  68,  5,  W - 68 - PAD, 12, prev.get("vars", ""))

    # Row 2 – objective cell + direction
    dir_sel = 1 if prev.get("dir", "MIN") == "MAX" else 0
    lbl     ("lbl_o",  PAD,          22, 78,               8, "Objective cell:")
    edit    ("ed_o",   68,           21, W - 68 - PAD - 48, 12, prev.get("obj", ""))
    dropdown("lb_dir", W - PAD - 44, 21, 44,                12, ["MIN", "MAX"], dir_sel)

    # Row 3 – constraints
    lbl ("lbl_c", PAD, 38, W - 2*PAD, 8,
         "Constraints  (one per line: B7<=100 or B8=75 or B9 >= 50):")
    edit("ed_c",  PAD, 48, W - 2*PAD, 60, prev.get("constraints", ""), multi=True)

    # Row 4 – report cell
    lbl ("lbl_r", PAD, 113, 78, 8, "Sensitivity report cell:")
    edit("ed_r",  88,  112, W - 88 - PAD, 12, prev.get("report", ""))

    # Row 5 – non-negative checkbox
    checkbox("cb_nn", PAD, 128, 160, 10, "Variables non-negative (>= 0)",
             prev.get("nonneg", True))

    # Row 6 – buttons
    button("btn_ok",     W - 2*PAD - 88, 147, 42, 14, "Solve")
    button("btn_cancel", W -   PAD - 42, 147, 42, 14, "Cancel")

    dlg = smgr.createInstance("com.sun.star.awt.UnoControlDialog")
    dlg.setModel(dm)

    win = model.getCurrentController().getFrame().getContainerWindow()
    dlg.createPeer(win.getToolkit(), win)

    result = [None]

    class Listener(unohelper.Base, XActionListener):
        def __init__(self, tag): self._tag = tag
        def actionPerformed(self, _evt):
            if self._tag == "ok":
                result[0] = {
                    "vars":        dlg.getControl("ed_v").getText().strip(),
                    "obj":         dlg.getControl("ed_o").getText().strip(),
                    "dir":         dlg.getControl("lb_dir").getSelectedItem(),
                    "constraints": dlg.getControl("ed_c").getText().strip(),
                    "report":      dlg.getControl("ed_r").getText().strip(),
                    "nonneg":      dlg.getControl("cb_nn").getState() == 1,
                }
            dlg.endExecute()

    dlg.getControl("btn_ok").addActionListener(Listener("ok"))
    dlg.getControl("btn_cancel").addActionListener(Listener("cancel"))

    dlg.execute()
    dlg.dispose()
    return result[0]


# ── numerical LP extraction ───────────────────────────────────────────────────

def _extract_lp(var_cells, obj_cell, constraints):
    """
    Determine LP coefficients by finite differences.

    For each decision variable x_j, we add a small delta and measure:
      - the change in the objective cell  -> objective coefficient c_j
      - the change in each constraint cell -> constraint row A[i][j]

    For a linear formula g_i(x):
        g_i(x) = intercept_i + A[i] . x
    The linprog constraint  A[i].x <= rhs_i  becomes:
        A[i].x <= rhs_i - intercept_i
    where  intercept_i = g_i(x0) - A[i].x0.

    Returns (c_obj, A_ub, b_ub, A_eq, b_eq, x0).
    """
    sheet = _sheet()
    n     = len(var_cells)
    DELTA = 1.0   # any nonzero value works for truly linear formulas

    def val(row, col):
        return sheet.getCellByPosition(col, row).getValue()

    def set_var(j, v):
        r, c = var_cells[j]
        sheet.getCellByPosition(c, r).setValue(v)

    # Baseline values
    x0 = [val(r, c) for r, c in var_cells]
    f0 = val(*obj_cell)
    g0 = [val(*spec["cell"]) for spec in constraints]

    c_obj = []
    A     = [[0.0] * n for _ in range(len(constraints))]

    for j in range(n):
        set_var(j, x0[j] + DELTA)
        model.calculateAll()

        c_obj.append((val(*obj_cell) - f0) / DELTA)
        for i, spec in enumerate(constraints):
            A[i][j] = (val(*spec["cell"]) - g0[i]) / DELTA

        set_var(j, x0[j])   # restore before next perturbation

    model.calculateAll()    # restore dependent cells to baseline

    # Build linprog-compatible constraint matrices
    A_ub, b_ub, A_eq, b_eq = [], [], [], []
    for i, spec in enumerate(constraints):
        row       = A[i]
        # g_i(x) = intercept + A[i]·x, so A[i]·x <= rhs  ↔  A[i]·x <= rhs - intercept.
        # The intercept is non-zero whenever the decision variables start at x0 ≠ 0.
        intercept = g0[i] - sum(row[j] * x0[j] for j in range(n))
        b         = spec["rhs"] - intercept
        op        = spec["op"]
        if op == "<=":
            A_ub.append(row)
            b_ub.append(b)
        elif op == ">=":
            # linprog only accepts <=; negate both sides to convert A·x >= b
            # into -A·x <= -b before appending.
            A_ub.append([-v for v in row])
            b_ub.append(-b)
        else:   # "="
            A_eq.append(row)
            b_eq.append(b)

    return c_obj, A_ub, b_ub, A_eq, b_eq, x0


# ── sensitivity analysis ──────────────────────────────────────────────────────

def _sensitivity_analysis(c_obj, A_ub, b_ub, A_eq, b_eq, nonneg, direction, res,
                           constraints=None, constraint_map=None):
    """
    Compute sensitivity analysis for both decision variables and constraints.

    Variable sensitivity (one entry per decision variable):
      reduced_cost   -- how much the obj. coefficient must improve before a
                        non-basic variable enters the solution (0 for basic vars)
      allow_increase -- max increase in obj. coefficient that keeps same basis
      allow_decrease -- max decrease in obj. coefficient that keeps same basis

    Constraint sensitivity (one entry per original constraint, when
    constraints and constraint_map are supplied):
      shadow_price   -- change in optimal objective per unit increase in RHS
      allow_increase -- max increase in RHS that keeps same basis
      allow_decrease -- max decrease in RHS that keeps same basis

    Returns (var_sens, constraint_sens).  Either element can be None when the
    computation is not possible (degenerate LP, unconstrained variables, etc.).
    All values are in terms of the original objective direction (MAX/MIN).
    """
    import numpy as np

    n    = len(c_obj)
    m_ub = len(A_ub)
    m_eq = len(A_eq)
    m    = m_ub + m_eq   # total constraints in equality form
    TOL  = 1e-8
    INF  = float('inf')

    # ── unconstrained-variable fallback ────────────────────────────────────────
    # With lb = -∞ the basis-at-bound identification breaks down.  Return just
    # the reduced costs (from scipy's dual) and skip ranging.
    if not nonneg:
        rc_raw = list(res.lower.marginals)
        sign   = -1.0 if direction == "MAX" else 1.0
        return ([{"reduced_cost":   sign * rc_raw[j],
                  "allow_increase": None,
                  "allow_decrease": None} for j in range(n)],
                None)

    # ── build augmented equality-form system ───────────────────────────────────
    # Full variables: [x_0 … x_{n-1},  s_0 … s_{m_ub-1}]
    # Constraints:    [A_ub | I]  x̄ = b_ub
    #                 [A_eq | 0]  x̄ = b_eq
    x_opt  = np.array(res.x, dtype=float)
    A_ub_m = np.array(A_ub, dtype=float) if m_ub > 0 else np.empty((0, n))
    A_eq_m = np.array(A_eq, dtype=float) if m_eq > 0 else np.empty((0, n))

    s_opt = (np.array(b_ub, dtype=float) - A_ub_m @ x_opt) if m_ub > 0 \
            else np.empty(0)
    z     = np.concatenate([x_opt, s_opt])          # shape (n + m_ub,)

    # Objective for the MIN problem scipy actually solved
    c_solve = np.array([-ci for ci in c_obj] if direction == "MAX"
                       else list(c_obj), dtype=float)
    c_full  = np.concatenate([c_solve, np.zeros(m_ub)])  # slacks are free (zero cost)

    # Full constraint matrix
    if m_ub > 0 and m_eq > 0:
        C = np.block([[A_ub_m, np.eye(m_ub)],
                      [A_eq_m, np.zeros((m_eq, m_ub))]])
    elif m_ub > 0:
        C = np.hstack([A_ub_m, np.eye(m_ub)])
    elif m_eq > 0:
        C = A_eq_m.copy()
    else:
        # No constraints: reduced cost = objective coefficient, no ranging.
        var_sens = [{"reduced_cost":   c_obj[j],
                     "allow_increase": INF,
                     "allow_decrease": INF} for j in range(n)]
        return var_sens, None

    # ── basis identification ───────────────────────────────────────────────────
    # A variable is basic when it is strictly above its lower bound (0).
    basic_mask   = z > TOL
    basic_idx    = np.where( basic_mask)[0].tolist()
    nonbasic_idx = np.where(~basic_mask)[0].tolist()

    if len(basic_idx) != m:
        # Degenerate LP (some basic variables sit exactly at 0).
        # Fall back to scipy's dual for reduced costs; skip ranging.
        rc_raw = list(res.lower.marginals)
        sign   = -1.0 if direction == "MAX" else 1.0
        return ([{"reduced_cost":   sign * rc_raw[j],
                  "allow_increase": None,
                  "allow_decrease": None} for j in range(n)],
                None)

    # ── basis factorisation ────────────────────────────────────────────────────
    B     = C[:, basic_idx]
    N_mat = C[:, nonbasic_idx]
    c_B   = c_full[basic_idx]

    try:
        B_inv = np.linalg.inv(B)
    except np.linalg.LinAlgError:
        return None, None   # singular basis – shouldn't happen for a valid LP

    # Standard simplex reduced cost formula: c̄ = c - c_B B⁻¹ A.
    # For basic variables this is 0 by construction; for non-basic variables
    # it is >= 0 at optimality (for minimisation).
    rc_full     = c_full - (c_B @ B_inv) @ C   # shape (n + m_ub,)
    rc_nonbasic = rc_full[nonbasic_idx]

    # B^{-1} N  (used for obj-coefficient ranging of basic variables)
    B_inv_N = B_inv @ N_mat                     # shape (m, |nonbasic|)

    # Values of basic variables at the optimal solution
    x_B = np.array([z[basic_idx[k]] for k in range(m)])

    # ── per-variable ranging ───────────────────────────────────────────────────
    var_sens = []
    for j in range(n):
        if basic_mask[j]:
            # Basic variable: reduced cost is 0 by construction.
            # How much can c_solve[j] change before some non-basic variable's
            # reduced cost drops below 0?
            p     = basic_idx.index(j)
            alpha = B_inv_N[p, :]          # p-th row of B^{-1} N

            allow_inc_solve = INF
            allow_dec_solve = INF
            for k in range(len(nonbasic_idx)):
                a  = float(alpha[k])
                dk = float(rc_nonbasic[k])  # >= 0 by optimality
                # Ratio test: if c_solve[j] changes by Δ, nonbasic k's reduced
                # cost changes by -a·Δ.  The basis stays optimal while
                # dk - a·Δ >= 0, giving the limiting ratio Δ = dk / a.
                if a > TOL:
                    allow_inc_solve = min(allow_inc_solve, dk / a)
                elif a < -TOL:
                    allow_dec_solve = min(allow_dec_solve, dk / (-a))

            rc_min = 0.0

        else:
            # Non-basic at lower bound 0.
            # Reduced cost rc_j >= 0 (optimality for MIN).
            # c_solve[j] can decrease by rc_j before x_j wants to enter basis.
            rc_min          = float(rc_full[j])
            allow_inc_solve = INF
            allow_dec_solve = max(0.0, rc_min)

        # ── translate to original objective direction ──────────────────────────
        # For MAX we solved MIN with c_solve = -c_obj.
        # Increasing c_obj[j] by δ = decreasing c_solve[j] by δ, and vice versa.
        if direction == "MAX":
            rc        = -rc_min
            allow_inc = allow_dec_solve   # inc in c_obj ↔ dec in c_solve
            allow_dec = allow_inc_solve   # dec in c_obj ↔ inc in c_solve
        else:
            rc        = rc_min
            allow_inc = allow_inc_solve
            allow_dec = allow_dec_solve

        var_sens.append({
            "reduced_cost":   rc,
            "allow_increase": allow_inc,
            "allow_decrease": allow_dec,
        })

    # ── constraint sensitivity ─────────────────────────────────────────────────
    # Shadow price: μ = c_B @ B_inv.  μ[i] = d(obj_MIN) / d(b_full[i]).
    #
    # RHS ranging for constraint at row r in C:
    #   When b_full[r] shifts by δ, the basic variable values shift by
    #   B_inv[:, r] * δ.  Feasibility requires all x_B + B_inv[:, r]*δ >= 0.
    #
    # For >= constraints stored negated in A_ub:
    #   increasing the original RHS decreases b_full → directions are flipped.
    # For MAX objective:
    #   the shadow price sign is negated (c_solve = -c_obj).
    constraint_sens = None
    if constraints is not None and constraint_map is not None:
        mu       = c_B @ B_inv          # dual vector, shape (m,)
        sign_dir = -1.0 if direction == "MAX" else 1.0

        constraint_sens = []
        for spec, cmap in zip(constraints, constraint_map):
            row_in_C = (cmap["idx"] if cmap["type"] == "ub"
                        else m_ub + cmap["idx"])
            negated  = cmap["negated"]

            # μ[row] = dObj_MIN / d(b_full[row]).  Two sign corrections:
            # · negated (>=): b_full = -rhs, so dObj/d(rhs) = -μ[row]
            # · MAX direction: c_solve = -c_obj, so dObj_orig/d(rhs) = -μ[row]
            mu_i         = float(mu[row_in_C])
            sign_neg     = -1.0 if negated else 1.0
            shadow_price = sign_dir * sign_neg * mu_i

            # When b_full[row_in_C] shifts by δ, the basic variable values
            # shift by B_inv[:, row_in_C] * δ.  Feasibility (x_B >= 0) gives:
            #   col[k] < 0  →  δ <= x_B[k] / (-col[k])   (caps the increase)
            #   col[k] > 0  →  δ >= -x_B[k] / col[k]     (caps the decrease)
            col       = B_inv[:, row_in_C]
            allow_pos = INF   # max increase of b_full[row_in_C]
            allow_neg = INF   # max decrease of b_full[row_in_C]
            for k in range(m):
                a  = float(col[k])
                xk = float(x_B[k])
                if a < -TOL:
                    allow_pos = min(allow_pos, xk / (-a))
                elif a > TOL:
                    allow_neg = min(allow_neg, xk / a)

            # For negated (>=) constraints b_full = -rhs, so directions flip.
            if negated:
                allow_inc, allow_dec = allow_neg, allow_pos
            else:
                allow_inc, allow_dec = allow_pos, allow_neg

            constraint_sens.append({
                "shadow_price":   shadow_price,
                "allow_increase": allow_inc,
                "allow_decrease": allow_dec,
            })

    return var_sens, constraint_sens


# ── sensitivity table writer ──────────────────────────────────────────────────

def _write_sensitivity_table(start_row, start_col, var_cells, c_obj, sens):
    """Write the sensitivity report to the sheet starting at (start_row, start_col)."""
    sheet = _sheet()

    headers = [
        "Cell", "Final Value", "Reduced Cost",
        "Obj. Coefficient", "Allowable Increase", "Allowable Decrease",
    ]
    for offset, h in enumerate(headers):
        sheet.getCellByPosition(start_col + offset, start_row).setString(h)

    def write_cell(row, col_offset, value):
        cell = sheet.getCellByPosition(start_col + col_offset, row)
        if isinstance(value, str):
            cell.setString(value)
        else:
            cell.setValue(value)

    for j, (vr, vc) in enumerate(var_cells):
        r    = start_row + 1 + j
        s    = sens[j]
        name = _cell_name(vr, vc)
        val  = sheet.getCellByPosition(vc, vr).getValue()

        write_cell(r, 0, name)
        write_cell(r, 1, val)
        write_cell(r, 2, s["reduced_cost"])
        write_cell(r, 3, c_obj[j])

        for offset, key in [(4, "allow_increase"), (5, "allow_decrease")]:
            v = s[key]
            if v is None:
                write_cell(r, offset, "N/A")
            elif v >= 1e29:
                write_cell(r, offset, 1e30)
            else:
                write_cell(r, offset, v)


# ── constraint sensitivity table writer ──────────────────────────────────────

def _write_constraint_table(start_row, start_col, constraints, sens):
    """Write the constraint sensitivity table to the sheet."""
    sheet = _sheet()

    headers = [
        "Constraint", "Final Value", "Shadow Price",
        "Constraint RHS", "Allowable Increase", "Allowable Decrease",
    ]
    for offset, h in enumerate(headers):
        sheet.getCellByPosition(start_col + offset, start_row).setString(h)

    def write_cell(row, col_offset, value):
        cell = sheet.getCellByPosition(start_col + col_offset, row)
        if isinstance(value, str):
            cell.setString(value)
        else:
            cell.setValue(value)

    for i, (spec, s) in enumerate(zip(constraints, sens)):
        r        = start_row + 1 + i
        cr, cc   = spec["cell"]
        label    = f"{_cell_name(cr, cc)} {spec['op']} {spec['rhs']:g}"
        final_v  = sheet.getCellByPosition(cc, cr).getValue()

        write_cell(r, 0, label)
        write_cell(r, 1, final_v)
        write_cell(r, 2, s["shadow_price"])
        write_cell(r, 3, spec["rhs"])

        for offset, key in [(4, "allow_increase"), (5, "allow_decrease")]:
            v = s[key]
            if v is None:
                write_cell(r, offset, "N/A")
            elif v >= 1e29:
                write_cell(r, offset, 1e30)
            else:
                write_cell(r, offset, v)


# ── entry point ───────────────────────────────────────────────────────────────

def solve_and_report(*args):
    ensure_scipy()
    try:
        from scipy.optimize import linprog
    except ImportError:
        _message("Error", "scipy is not available.\nInstall it and restart LibreOffice.")
        return None

    inp = _run_dialog()
    if inp is None:
        return None
    _save_state(inp)

    # Parse and validate inputs
    try:
        var_cells = _parse_range(inp["vars"])
        if not var_cells:
            _message("Input Error", "No decision variable cells found.")
            return None

        obj_list = _parse_range(inp["obj"])
        if len(obj_list) != 1:
            _message("Input Error", "Objective must reference a single cell.")
            return None
        obj_cell = obj_list[0]

        constraints = _parse_constraints(inp["constraints"])

        # Map each original constraint to its row in A_ub or A_eq, and record
        # whether it was negated (>= constraints are stored negated in A_ub).
        constraint_map = []
        ub_idx = eq_idx = 0
        for spec in constraints:
            if spec["op"] in ("<=", ">="):
                constraint_map.append(
                    {"type": "ub", "idx": ub_idx, "negated": spec["op"] == ">="}
                )
                ub_idx += 1
            else:
                constraint_map.append({"type": "eq", "idx": eq_idx, "negated": False})
                eq_idx += 1

        report_cell = None
        if inp["report"]:
            rc_list = _parse_range(inp["report"])
            if len(rc_list) != 1:
                _message("Input Error", "Report cell must be a single cell (e.g. D1).")
                return None
            report_cell = rc_list[0]

    except ValueError as exc:
        _message("Input Error", str(exc))
        return None

    direction = inp["dir"]
    n         = len(var_cells)
    bounds    = [(0, None)] * n if inp["nonneg"] else [(None, None)] * n

    # Extract LP coefficients numerically
    try:
        c_obj, A_ub, b_ub, A_eq, b_eq, _x0 = _extract_lp(
            var_cells, obj_cell, constraints
        )
    except Exception as exc:
        _message("Extraction Error", f"Could not compute LP coefficients:\n{exc}")
        return None

    # scipy always minimises; negate objective for maximisation
    c_solve = [-ci for ci in c_obj] if direction == "MAX" else list(c_obj)

    res = linprog(
        c_solve,
        A_ub   = A_ub or None,
        b_ub   = b_ub or None,
        A_eq   = A_eq or None,
        b_eq   = b_eq or None,
        bounds = bounds,
        method = "highs",
    )

    if not res.success:
        _message("LP Solver – No Solution", res.message)
        return None

    # Write optimal decision variable values back to the sheet
    sheet = _sheet()
    for j, (row, col) in enumerate(var_cells):
        sheet.getCellByPosition(col, row).setValue(res.x[j])
    model.calculateAll()

    obj_val = -res.fun if direction == "MAX" else res.fun

    # Sensitivity analysis
    var_sens = constraint_sens = None
    if report_cell is not None:
        try:
            var_sens, constraint_sens = _sensitivity_analysis(
                c_obj, A_ub, b_ub, A_eq, b_eq, inp["nonneg"], direction, res,
                constraints, constraint_map,
            )
        except Exception as exc:
            _message("Sensitivity Warning",
                     f"Sensitivity analysis failed:\n{exc}\n\n"
                     "The optimal solution has still been written to the sheet.")

        if var_sens is not None:
            _write_sensitivity_table(
                report_cell[0], report_cell[1], var_cells, c_obj, var_sens
            )
            if constraint_sens is not None and constraints:
                # Place constraint table one blank row below the variable table.
                con_row = report_cell[0] + 1 + len(var_cells) + 1
                _write_constraint_table(
                    con_row, report_cell[1], constraints, constraint_sens
                )

    # Summary message
    lines = [f"Objective ({direction}): {obj_val:.6g}", "", "Decision variables:"]
    for j, (row, col) in enumerate(var_cells):
        lines.append(f"  {_cell_name(row, col)} = {res.x[j]:.6g}")
    if report_cell is not None and var_sens is not None:
        lines.append(f"\nSensitivity report written to "
                     f"{_cell_name(report_cell[0], report_cell[1])}.")
    elif report_cell is not None and var_sens is None:
        lines.append("\nSensitivity report could not be computed.")
    _message("LP Solver – Optimal Solution", "\n".join(lines))

    return None

# Show only solve_and_report in the LibreOffice macro browser:
g_exportedScripts = (solve_and_report,)
