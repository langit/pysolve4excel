"""Solve an Excel Solver model using `xlcalculator`, `openpyxl`, and `scipy`.

Fixes vs. the previous version
------------------------------
1. No more "save the workbook with openpyxl and reload it" step.  That
   round-trip silently dropped cells that only exist as empty placeholders,
   so xlcalculator raised KeyError: 'Production!J58' while linking a defined
   name.  The workbook is now handed to xlcalculator untouched.
2. Defined names are repaired instead of being text-substituted:
   * sheet-local names (e.g. Production!AllNewPrices) are loaded too,
     xlcalculator only reads workbook-level names;
   * names that point at *ranges* are resolved correctly (xlcalculator passes
     a list-of-lists to its parser, so range names were never substituted);
   * whole column/row names (Production!$G:$J, what-if table leftovers) and
     #REF! names are dropped instead of being expanded to 1,048,576 rows.
3. Defined names are resolved with Excel's scoping rules: a sheet-local
   name shadows the workbook-level name of the same spelling.  A single flat
   lookup makes Future!B56 use Production!AllNewPrices, which turned a
   bilinear model into a "linear" one and sent MILP to a garbage solution.
   '$' absolute-reference markers are removed (xlcalculator looks up
   "Sheet1!$B$28" literally and returns a blank cell).
4. OFFSET() is resolved to a direct reference where the offset is a constant.
5. SUMPRODUCT/MMULT are reimplemented (xlcalculator's SUMPRODUCT misaligns
   arrays that share column labels).
6. Algorithm selection (in order):
     * affine model                      -> LP/MILP (scipy.optimize.milp)
     * affine constraints, NLP objective -> successive linear programming:
       each iteration solves a linear program - objective gradient, linearised
       constraints, box/trust-region - and a quadratic model along the LP
       direction picks the step, so every accepted iterate is verified
       feasible (this is the reliable case for Excel Solver models, where the
       nonlinearity sits in the objective);
     * anything else                     -> SLSQP.
   If SLP stops short of a first-order point it hands its feasible point to
   SLSQP as a warm start (disable with --slp-only, tune with --slp-iters N).
   The MILP branch is guarded: the MILP point is only accepted if it is
   feasible and no worse than the (feasible) starting point.
6b. Decision (changing) cells may themselves contain formulas, e.g.
   B13 = MIN(B25,B35).  They are evaluated once so the workbook supplies the
   starting point, then frozen: the optimiser overwrites them and they are
   never recomputed from their formula.  The solved number replaces the
   formula in the saved workbook (same as Excel's Solver).
7. The model is evaluated in dependency order once per trial point instead of
   re-walking the graph for every objective/constraint cell (~20 ms instead of
   several seconds per point).
"""
try:
    import numpy as np, openpyxl
    from openpyxl.utils import get_column_letter, range_boundaries
    from scipy.optimize import Bounds, LinearConstraint, milp, minimize
    from xlcalculator import Evaluator, ModelCompiler, model as xlmodel, parser as xlparser, reader as xlreader, xltypes
    from xlcalculator.xlfunctions import xl, func_xltypes, xlerrors
except ImportError:
    input('''This program requires openpyxl and scipy.
Install them by running this command:

    pip install openpyxl scipy xlcalculator

Press Enter key to exit...''')
    exit()

import sys, re
from pathlib import Path


# ---------------------------------------------------------------------------
# 1. Functions xlcalculator is missing / gets wrong
# ---------------------------------------------------------------------------

@xl.register()
def MMULT(a, b):
    """Dot product of two equal-length ranges (all this workbook needs)."""
    def flat(v):
        if hasattr(v, "flat"):
            return np.array([float(x) for x in v.flat], dtype=float)
        if hasattr(v, "tolist"):
            return np.array(v.tolist(), dtype=float).ravel()
        return np.array([float(v)], dtype=float)

    va, vb = flat(a), flat(b)
    if va.size != vb.size:
        return xlerrors.ValueExcelError("#VALUE!")
    return func_xltypes.Number(float(np.dot(va, vb)))


@xl.register("SUMPRODUCT")
def SUMPRODUCT(*arrays):
    """Excel SUMPRODUCT (element-wise product, then sum)."""
    mats = []
    for a in arrays:
        arr = np.array(getattr(a, "values", a), dtype=float)
        if arr.ndim == 0:
            arr = arr.reshape(1, 1)
        elif arr.ndim == 1:
            arr = arr.reshape(1, -1)
        mats.append(arr)
    shape = mats[0].shape
    for arr in mats:
        if arr.shape != shape and arr.size != 1:
            return xlerrors.ValueExcelError("#VALUE!")
    total = np.ones(shape)
    for arr in mats:
        total = total * arr
    return func_xltypes.Number(float(total.sum()))


# ---------------------------------------------------------------------------
# 2. xlcalculator compatibility patches
# ---------------------------------------------------------------------------

_MAX_RANGE_CELLS = 20000


def _install_patches():
    def _name_address(defn):
        if isinstance(defn, xltypes.XLCell):
            return defn.address
        cells = defn.cells
        return (f"{defn.sheet}!{cells[0][0].split('!', 1)[1]}:"
                f"{cells[-1][-1].split('!', 1)[1]}")

    def build_defined_names(self):
        for name in list(self.defined_names):
            addr = str(self.defined_names[name]).replace("$", "").strip()
            if "!" not in addr:                       # constant, #REF!, ...
                del self.defined_names[name]
                continue
            rng = addr.split("!", 1)[1]
            if re.fullmatch(r"[A-Z]+:[A-Z]+|\d+:\d+", rng):   # whole col/row
                del self.defined_names[name]
                continue
            try:
                c1, r1, c2, r2 = range_boundaries(rng)
            except ValueError:
                del self.defined_names[name]
                continue
            if (c2 - c1 + 1) * (r2 - r1 + 1) > _MAX_RANGE_CELLS:
                del self.defined_names[name]
                continue
            if ":" not in addr:
                if addr not in self.model.cells:
                    del self.defined_names[name]
                    continue
                self.model.defined_names[name] = self.model.cells[addr]
            else:
                self.model.defined_names[name] = xltypes.XLRange(addr, name=name)
                self.model.ranges[addr] = self.model.defined_names[name]

    def link_cells_to_defined_names(self):
        for name in self.model.defined_names:
            defn = self.model.defined_names[name]
            addresses = ([defn.address] if isinstance(defn, xltypes.XLCell)
                         else [c for column in defn.cells for c in column])
            for address in addresses:
                cell = self.model.cells.get(address)
                if cell is None:                       # cell absent from the XML
                    cell = xltypes.XLCell(address, "")
                    self.model.cells[address] = cell
                cell.defined_names.append(name)

    def build_code(self):
        # Name lookup is per-sheet: a sheet-local name shadows the workbook
        # name of the same spelling (Excel scoping rules).  A single flat
        # dict would give e.g. Production!AllNewPrices inside Future!B56.
        sheet_maps = getattr(self, "sheet_name_maps", None)
        fallback = {n: _name_address(d) for n, d in self.defined_names.items()}
        for address in self.cells:
            formula = self.cells[address].formula
            if formula is None:
                continue
            names = fallback if sheet_maps is None else \
                sheet_maps.get(formula.sheet_name, fallback)
            formula.formula = _strip_dollars(formula.formula)
            terms = []
            for token in xlparser.FormulaParser().tokenize(formula.formula):
                if token.ttype == "operand" and token.tsubtype == "range":
                    term = names.get(token.tvalue, token.tvalue)
                    if "!" not in term:
                        term = f"{formula.sheet_name}!{term}"
                    if term not in terms:
                        terms.append(term)
            formula.terms = terms
            formula.ast = xlparser.FormulaParser().parse(formula.formula, names)

    xlmodel.ModelCompiler.build_defined_names = build_defined_names
    xlmodel.ModelCompiler.link_cells_to_defined_names = link_cells_to_defined_names
    xlmodel.Model.build_code = build_code


def _strip_dollars(formula):
    """Remove absolute reference markers; xlcalculator looks cells up literally."""
    out, quoted = [], None
    for ch in formula:
        if quoted:
            out.append(ch)
            if ch == quoted:
                quoted = None
        elif ch in "'\"":
            quoted = ch
            out.append(ch)
        elif ch != "$":
            out.append(ch)
    return "".join(out)


class _Reader(xlreader.Reader):
    """Read sheet-local defined names as well as workbook-level ones."""

    def read_defined_names(self, ignore_sheets=[], ignore_hidden=False):
        names = super().read_defined_names(ignore_sheets, ignore_hidden)
        for ws in self.book.worksheets:
            if ws.title in ignore_sheets:
                continue
            try:
                local = list(ws.defined_names.items())
            except AttributeError:                     # very old openpyxl
                continue
            for name, defn in local:
                value = (defn.value or "").strip()
                if defn.hidden is None and value and value != "#REF!":
                    names[name] = value
        return names


# ---------------------------------------------------------------------------
# 3. OFFSET(...) -> direct cell reference
# ---------------------------------------------------------------------------

_REF_RE = re.compile(r"(?:(?:'[^']+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?\d+")


def _split_args(text):
    args, depth, quoted, cur = [], 0, None, []
    for ch in text:
        if quoted:
            cur.append(ch)
            if ch == quoted:
                quoted = None
            continue
        if ch in "'\"":
            quoted = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            args.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    args.append("".join(cur))
    return args


def _find_calls(text, func):
    for match in re.finditer(rf"\b{func}\s*\(", text, re.I):
        depth, i, quoted = 0, match.end() - 1, None
        while i < len(text):
            ch = text[i]
            if quoted:
                if ch == quoted:
                    quoted = None
            elif ch in "'\"":
                quoted = ch
            elif ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    yield match.start(), i + 1, text[match.end():i]
                    break
            i += 1


def _static_value(expr, sheet, values):
    """Evaluate a tiny arithmetic expression built from constants and cells."""
    def repl(match):
        ref = match.group(0).replace("$", "")
        ref_sheet, coord = ref.split("!", 1) if "!" in ref else (sheet, ref)
        value = values.get((ref_sheet.strip("'").upper(), coord.upper()))
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError(f"non-constant reference {ref}")
        return repr(float(value))

    text = _REF_RE.sub(repl, expr)
    text = re.sub(r"\bMOD\s*\(", "mod(", text, flags=re.I)
    if not re.fullmatch(r"(?:mod|[0-9eE+\-*/(),.%\s])+", text):
        raise ValueError(f"unsupported expression {expr}")
    return eval(text, {"__builtins__": {}}, {"mod": lambda a, b: a % b})


def resolve_offset_formulas(model, values):
    """Replace OFFSET(anchor, rows, cols[, h, w]) with a direct reference."""
    done = 0
    for address, cell in model.cells.items():
        formula = cell.formula
        if formula is None or "OFFSET" not in formula.formula.upper():
            continue
        sheet = address.split("!", 1)[0]
        text = formula.formula
        while True:
            spans = [s for s in _find_calls(text, "OFFSET")]
            if not spans:
                break
            start, end, body = spans[0]
            args = _split_args(body)
            try:
                anchor = args[0].strip().replace("$", "").strip("'")
                a_sheet, a_coord = (anchor.split("!", 1) if "!" in anchor
                                    else (sheet, anchor))
                c0, r0, _, _ = range_boundaries(a_coord)
                rows = int(round(_static_value(args[1], sheet, values)))
                cols = int(round(_static_value(args[2], sheet, values)))
                height = int(round(_static_value(args[3], sheet, values))) \
                    if len(args) > 3 and args[3].strip() else 1
                width = int(round(_static_value(args[4], sheet, values))) \
                    if len(args) > 4 and args[4].strip() else 1
            except Exception:
                break                                   # leave OFFSET as is
            first = f"{get_column_letter(c0 + cols)}{r0 + rows}"
            if height == 1 and width == 1:
                ref = first if a_sheet.lower() == sheet.lower() else f"{a_sheet}!{first}"
            else:
                ref = (f"{get_column_letter(c0 + cols)}{r0 + rows}:"
                       f"{get_column_letter(c0 + cols + width - 1)}{r0 + rows + height - 1}")
            if "!" not in ref:
                ref = ref if a_sheet.lower() == sheet.lower() else f"{a_sheet}!{ref}"
            text = text[:start] + ref + text[end:]
            done += 1
        formula.formula = text
    return done


# ---------------------------------------------------------------------------
# 4. Solver metadata
# ---------------------------------------------------------------------------

OBJ_KEYS = ("solver_opt", "solver_obj", "solver_obj_cell", "solver_set_cell")
TOL = 1e-6


def expand_range(ref, default_sh):
    sh, rng = ref.split("!") if "!" in ref else (default_sh, ref)
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    return [f"{sh}!{get_column_letter(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

def choose_model(models):
    if len(models)==1: return next(iter(models))
    idx = input(f'''Found models on the following worksheets:
{'\n'.join(f'{i}. {sht}' for i, sht in enumerate(models, start=1))}
Choose one to optimize [1-{len(models)}]: ''').strip()
    try: idx = int(idx)
    except: return
    for i, t in enumerate(models, start=1):
        if i == idx: return t

def parse_solver(wb, sheet=None):
    models = {ws.title: {n.lower(): d.attr_text for n, d in ws.defined_names.items() if n.lower().startswith("solver_")}
              for ws in wb.worksheets}
    models = {k: v for k, v in models.items() if any(o in v for o in OBJ_KEYS)}
    if not models:
        raise ValueError("No Solver metadata found. Click Solve/Save in Excel first.")

    if sheet: sheet = sheet.lower()
    sh = next((t for t in models if t.lower() == sheet), 
        wb.active.title if wb.active.title in models else None)
    while sh is None: sh = choose_model(models)
    print('Solving model on sheet:', sh)

    raw = models[sh]
    names = {**{n.lower(): d.attr_text for n, d in wb.defined_names.items()},
             **{n.lower(): d.attr_text for n, d in wb[sh].defined_names.items()}}

    def res(ref):
        txt = ref.lstrip("=").strip()
        for _ in range(10):
            s = txt.replace("$", "").replace("'", "")
            if "!" in s:
                return s
            try:
                range_boundaries(s)
                return f"{sh}!{s}"
            except ValueError:
                txt = names[txt.lower()].lstrip("=").strip()
        raise ValueError(f"Cannot resolve {ref}")

    vars_ = [c for p in raw["solver_adj"].split(",") if p.strip() for c in expand_range(res(p), sh)]
    cons, i = [], 1
    while f"solver_lhs{i}" in raw:
        lhs = expand_range(res(raw[f"solver_lhs{i}"]), sh)
        rel = int(float(raw[f"solver_rel{i}"].lstrip("=")))
        rhs_s = raw[f"solver_rhs{i}"].lstrip("=").strip()
        try:
            rhs = [float(rhs_s)] * len(lhs)
        except ValueError:
            rhs = expand_range(res(rhs_s), sh)
        cons.extend(zip(lhs, [rel] * len(lhs), rhs))
        i += 1
    tol = float(raw.get("solver_pre", "0.000001").lstrip("=") or 1e-6)
    return sh, res(raw[next(k for k in OBJ_KEYS if k in raw)]), int(float(raw.get("solver_typ", "2").lstrip("="))), \
        float(raw.get("solver_val", "0").lstrip("=") or 0.0), vars_, raw.get("solver_neg", "1").lstrip("=") == "1", cons, tol


# ---------------------------------------------------------------------------
# 5. Dependency-ordered evaluation
# ---------------------------------------------------------------------------

class ModelEval:
    """Evaluate a set of cells once per trial point, in dependency order."""

    def __init__(self, evaluator, model, roots, decisions=()):
        self.ev, self.model = evaluator, model
        self.decisions = set(decisions)      # decision cells are never recomputed
        self.order = self._order(roots)
        self.formula_cells = [a for a in self.order
                              if self.model.cells.get(a) is not None
                              and self.model.cells[a].formula is not None
                              and a not in self.decisions]

    def _deps(self, address):
        cell = self.model.cells.get(address)
        formula = cell.formula if cell is not None else None
        if formula is None:
            return []
        deps = []
        for term in formula.terms:
            if term in self.model.ranges:
                deps.extend(c for row in self.model.ranges[term].cells for c in row)
            else:
                deps.append(term)
        return deps

    def _order(self, roots):
        seen, order, stack = set(), [], [(r, False) for r in reversed(roots)]
        while stack:
            address, done = stack.pop()
            if done:
                order.append(address)
                continue
            if address in seen:
                continue
            seen.add(address)
            stack.append((address, True))
            for dep in reversed(self._deps(address)):
                if dep not in seen:
                    stack.append((dep, False))
        return order

    def prime(self):
        """One pass with *every* formula active, decision cells included.

        Decision cells are allowed to carry a formula (e.g. =MIN(B25,B35)) so
        that the workbook itself supplies their starting value; afterwards they
        are frozen and only `run()` writes to them.
        """
        for address in self.order:
            cell = self.model.cells.get(address)
            if cell is None or cell.formula is None:
                continue
            cell.formula.evaluate = True
            self.ev.evaluate(address)
            cell.formula.evaluate = False

    def number(self, address, default=0.0):
        """Current numeric value of a model cell."""
        cell = self.model.cells.get(address)
        value = cell.value if cell is not None else None
        if isinstance(value, func_xltypes.ExcelType):
            value = value.value
        if isinstance(value, bool):
            return float(value)
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str):
            try:
                return float(value)
            except ValueError:
                pass
        return default

    def run(self, x=None, variables=()):
        if x is not None:
            for cell, value in zip(variables, x):
                self.model.set_cell_value(cell, float(value))
        for address in self.formula_cells:
            formula = self.model.cells[address].formula
            formula.evaluate = True          # recompute this cell ...
            self.ev.evaluate(address)        # ... its inputs are up to date
            formula.evaluate = False         # later lookups use the cached value

    def value(self, address):
        value = self.model.cells[address].value
        if isinstance(value, func_xltypes.ExcelType):
            return float(value.value)
        return float(value)


# ---------------------------------------------------------------------------
# 6. Solve
# ---------------------------------------------------------------------------

def _cell_values(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    return {(ws.title.upper(), c.coordinate.upper()): c.value
            for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if c.value is not None}


def _sheet_name_maps(book):
    """{sheet: {name: address}} honouring Excel's local-shadows-global scoping."""
    ref_re = re.compile(r"^(?:'[^']+'|[^'!]+)!\$?[A-Z]{1,3}\$?\d+"
                        r"(?::\$?[A-Z]{1,3}\$?\d+)?$")

    def clean(defn):
        value = (defn.value or "").strip()
        if defn.hidden is not None or not value or value == "#REF!":
            return None
        value = value.replace("$", "")
        # Named constants / formulas must not be textually substituted.
        return value if ref_re.match(value) else None

    glob = {}
    for name, defn in book.defined_names.items():
        value = clean(defn)
        if value is not None:
            glob[name] = value

    maps = {}
    for ws in book.worksheets:
        local = dict(glob)
        try:
            items = list(ws.defined_names.items())
        except AttributeError:                         # very old openpyxl
            items = []
        for name, defn in items:
            value = clean(defn)
            if value is not None:
                local[name] = value
        maps[ws.title] = local
    return maps


def _build_model(path):
    compiler = ModelCompiler()
    archive = _Reader(str(path))
    archive.read()
    compiler.parse_archive(archive)
    model = compiler.model
    model.sheet_name_maps = _sheet_name_maps(archive.book)
    resolve_offset_formulas(model, _cell_values(path))
    model.build_code()
    model.ranges.clear()
    ModelCompiler.build_ranges(compiler)
    return model


def solve_excel(path, mode="auto", sheet=None, slp_only=False, slp_max_iter=40):
    wb = openpyxl.load_workbook(path, data_only=False, keep_vba=str(path).lower().endswith(".xlsm"))
    sh, obj_cell, obj_type, obj_val, var_cells, non_neg, constraints, tol = parse_solver(wb, sheet)
    tol = max(tol, 1e-9)                       # Solver "precision" setting
    if obj_type == 3:
        constraints.append((obj_cell, 2, obj_val))
    sign = -1.0 if obj_type == 1 else 1.0  # 1=max, 2=min, 3=target

    model = _build_model(path)
    evaluator = Evaluator(model)

    n = len(var_cells)
    lb = np.zeros(n) if non_neg else np.full(n, -np.inf)
    ub, integ, C = np.full(n, np.inf), np.zeros(n), []
    for lhs, rel, rhs in constraints:
        if rel in (4, 5):
            j = var_cells.index(lhs)
            integ[j] = 1.0
            if rel == 5:
                lb[j], ub[j] = max(lb[j], 0.0), min(ub[j], 1.0)
        else:
            C.append((lhs, rel, rhs))

    roots = [obj_cell] + [lhs for lhs, _, _ in C] + \
            [rhs for _, _, rhs in C if isinstance(rhs, str)]
    engine = ModelEval(evaluator, model, roots, decisions=var_cells)
    m_cons = len(C)

    def vals(x):
        """Objective and constraint residuals at x (one model pass)."""
        engine.run(x, var_cells)
        o = engine.value(obj_cell)
        g = np.empty(m_cons)
        for k, (lhs, _, rhs) in enumerate(C):
            lv = engine.value(lhs)
            rv = engine.value(rhs) if isinstance(rhs, str) else float(rhs)
            g[k] = lv - rv
        scale = np.maximum.reduce([np.ones(m_cons), np.abs(g)])
        return o, g, scale

    def violation(x):
        _, g, scale = vals(x)
        return max((max(0.0, g[k]) if rel == 1 else max(0.0, -g[k]) if rel == 3 else abs(g[k])) / scale[k]
                   for k, (_, rel, _) in enumerate(C)) if C else 0.0

    # ---- linearly-constrained fast path -------------------------------
    def fd_jac_raw(x):
        o0, g0, _ = vals(x)
        f0 = np.concatenate(([o0], g0))
        J = np.empty((len(f0), n))
        for i in range(n):
            h = max(1e-4, 1e-5 * abs(x[i]))
            xp = x.copy()
            xp[i] += h
            oi, gi, _ = vals(xp)
            J[:, i] = (np.concatenate(([oi], gi)) - f0) / h
        return f0, J

    engine.prime()
    formula_decisions = [c for c in var_cells
                         if model.cells.get(c) is not None and model.cells[c].formula is not None]
    if formula_decisions:
        print(f"{len(formula_decisions)} decision cell(s) carry formulas; their "
              f"current results are used as the starting point and are replaced "
              f"by the solved values.")
    x0 = np.array([engine.number(c) for c in var_cells])

    NON_SMOOTH = ("ROUND(", "ROUNDUP(", "ROUNDDOWN(", "INT(", "TRUNC(", "IF(",
                  "MIN(", "MAX(", "ABS(", "MOD(")
    closure_text = " ".join(str(model.cells[a].formula.formula).upper()
                            for a in engine.order
                            if model.cells.get(a) is not None
                            and model.cells[a].formula is not None)
    nonsmooth = any(token in closure_text for token in NON_SMOOTH)

    # ---- choose the algorithm -------------------------------------------
    #   affine model                       -> LP / MILP
    #   affine constraints, NLP objective  -> successive linear programming
    #   anything else                      -> SLSQP
    is_linear = mode == "linear"
    cons_affine = False
    J = d = f0 = None
    if mode in ("linear", "auto"):
        f0, J = fd_jac_raw(x0)
        d = f0 - J @ x0
        if not is_linear:
            rng_l = np.random.default_rng(11)
            span = max(1.0, float(np.abs(x0).max()))
            probes = [x0 * 1.7 + 0.5,
                      x0 + rng_l.uniform(0.2, 1.0, size=n) * span]
            probed = []
            linear_ok = True
            for probe in probes:
                fp, Jp = fd_jac_raw(probe)
                probed.append((probe, fp, Jp))
                if not np.allclose(fp, J @ probe + d, rtol=1e-6, atol=1e-3):
                    linear_ok = False
            is_linear = linear_ok and not nonsmooth

            if not is_linear and m_cons:
                cons_roots = [lhs for lhs, _, _ in C] + \
                             [rhs for _, _, rhs in C if isinstance(rhs, str)]
                cons_text = " ".join(
                    str(model.cells[a].formula.formula).upper()
                    for a in ModelEval(evaluator, model, cons_roots).order
                    if model.cells.get(a) is not None
                    and model.cells[a].formula is not None)
                if True:   # numeric test below; a step (INT) just linearises flat
                    ctol = 1e-6 * max(1.0, float(np.abs(f0[1:]).max()))
                    jtol = 1e-6 * max(1.0, float(np.abs(J[1:]).max()))
                    cons_affine = all(
                        np.allclose(fp[1:], f0[1:] + J[1:] @ (probe - x0),
                                    rtol=1e-6, atol=ctol)
                        and np.allclose(Jp[1:], J[1:], rtol=1e-6, atol=jtol)
                        for probe, fp, Jp in probed)

    print(f"Model check: affine={is_linear} affine_constraints={cons_affine}")

    x_best = None
    if is_linear:
        A, bl, bu = [], [], []
        for k, (_, rel, _) in enumerate(C):
            A.append(J[k + 1])
            bl.append(-np.inf if rel == 1 else -d[k + 1])
            bu.append(np.inf if rel == 3 else -d[k + 1])
        res = milp(c=np.zeros(n) if obj_type == 3 else sign * J[0], integrality=integ,
                   bounds=Bounds(lb, ub),
                   constraints=LinearConstraint(np.array(A), bl, bu) if C else None)
        if res.x is not None and violation(res.x) <= tol:
            # A linearisation can be wrong; never accept a "solution" that is
            # worse than the starting point that is already feasible.
            obj_milp = vals(res.x)[0]
            obj_x0 = vals(x0)[0]
            gain = sign * (obj_milp - obj_x0)      # <0 means "improved"
            if gain > 1e-6 * max(1.0, abs(obj_x0)):
                print(f"MILP result rejected (objective {obj_milp:.4f} "
                      f"< start {obj_x0:.4f}); falling back to NLP.")
            else:
                x_best = res.x
                print("Linear model: MILP succeeded.")

    # ---- successive linear programming ----------------------------------
    RELS = np.array([rel for _, rel, _ in C], dtype=int) if C else np.zeros(0, dtype=int)
    scale_vec = np.maximum(1.0, np.abs(x0))

    def _viol(g, scale):
        if not len(C):
            return 0.0
        return float(max((max(0.0, g[k]) if RELS[k] == 1 else max(0.0, -g[k]) if RELS[k] == 3
                          else abs(g[k])) / scale[k] for k in range(len(C))))

    def _lp_step(cost, xk, ck, Jc, lo, hi):
        """Solve the linearised problem inside the trust region."""
        if np.any(hi < lo):
            return None
        con = None
        if len(ck):
            # relax exactly-tight rows a little: the true feasibility of every
            # accepted iterate is re-checked in the line search anyway
            rhs = Jc @ xk - ck + 0.1 * tol * np.maximum(1.0, np.abs(ck))
            lower = np.where(RELS == 3, rhs, np.where(RELS == 2, rhs, -np.inf))
            upper = np.where(RELS == 1, rhs, np.where(RELS == 2, rhs, np.inf))
            con = LinearConstraint(Jc, lower, upper)
        try:
            res = milp(cost, integrality=integ, bounds=Bounds(lo, hi), constraints=con)
        except Exception:
            return None, -1
        if res.status == 0 and res.x is not None:
            return res.x, 0
        return None, res.status                 # 2 == infeasible

    def _lp_min_violation(xk, delta):
        """Phase-1 LP: minimise the total linearised constraint violation.

        Elastic slacks (p, q >= 0) keep this LP feasible no matter how far xk
        is from the feasible region, so it always yields a step in a
        feasibility-restoring direction.  The returned point ignores the
        objective entirely.
        """
        m = len(C)
        if m == 0:
            return None
        _, ck, _ = vals(xk)
        _, Jk = fd_jac_raw(xk)
        Jc = Jk[1:]
        m = len(ck)

        tr = np.maximum(delta * scale_vec, integ)
        x_lo = np.maximum(lb, xk - tr)
        x_hi = np.minimum(ub, xk + tr)

        # decision vector z = [x (n), p (m), q (m)]
        nz = n + 2 * m
        cost = np.concatenate([np.zeros(n), np.ones(2 * m)])
        lo = np.concatenate([x_lo, np.zeros(2 * m)])
        hi = np.concatenate([x_hi, np.full(2 * m, np.inf)])
        integrality = np.concatenate([integ, np.zeros(2 * m)])

        # linearised residual g_i(x) ~= Jc_i x - base_i
        base = Jc @ xk - ck
        rows, lows, highs = [], [], []
        for i in range(m):
            a = np.zeros(nz)
            a[:n] = Jc[i]
            if RELS[i] == 1:               # g_i <= 0  ->  Jc x - p_i <= base
                ap = a.copy(); ap[n + i] = -1.0
                rows.append(ap); lows.append(-np.inf); highs.append(base[i])
            elif RELS[i] == 3:             # g_i >= 0  ->  Jc x + q_i >= base
                aq = a.copy(); aq[n + m + i] = 1.0
                rows.append(aq); lows.append(base[i]); highs.append(np.inf)
            else:                          # equality: -q_i <= g_i <= p_i
                ap = a.copy(); ap[n + i] = -1.0
                aq = a.copy(); aq[n + m + i] = 1.0
                rows.append(ap); lows.append(-np.inf); highs.append(base[i])
                rows.append(aq); lows.append(base[i]); highs.append(np.inf)

        con = LinearConstraint(np.array(rows), np.array(lows), np.array(highs))
        try:
            res = milp(cost, integrality=integrality,
                       bounds=Bounds(lo, hi), constraints=con)
        except Exception:
            return None
        if res.status == 0 and res.x is not None:
            return res.x[:n]
        return None

    def slp(start, max_iter=60):
        xk = np.clip(start.astype(float), lb, ub)
        ok, ck, sk = vals(xk)

        # ---- phase-1: restore feasibility before optimising -----------------
        # Excel's starting values are frequently infeasible.  Every step the
        # optimiser accepts is required to be feasible, and with affine
        # *equality* constraints any partial step between an infeasible start
        # and the feasible LP endpoint is infeasible as well, so the Armijo
        # line search below can never accept a single step and SLP gives up
        # with "no feasible iterate found".  Fix: first drive the violation
        # down to tol with an elastic LP (ignoring the objective), then run the
        # normal objective-reducing SLP from that feasible point.
        if C and _viol(ck, sk) > tol:
            print(f"  SLP: start is infeasible (max violation "
                  f"{_viol(ck, sk):.2e}); running phase-1 restoration.")
            delta1 = 0.5
            for _ in range(40):
                xn = _lp_min_violation(xk, delta1)
                if xn is None:
                    delta1 *= 4.0
                    if delta1 > 1e6:
                        break
                    continue
                on, cn, sn = vals(xn)
                if _viol(cn, sn) < _viol(ck, sk):
                    xk, ok, ck, sk = xn, on, cn, sn
                else:
                    delta1 *= 2.0
                    if delta1 > 1e6:
                        break
                if _viol(ck, sk) <= tol:
                    break
            if _viol(ck, sk) <= tol:
                print(f"  SLP: phase-1 restored feasibility "
                      f"(max violation {_viol(ck, sk):.2e}).")
            else:
                print(f"  SLP: phase-1 could not reach tol "
                      f"(max violation {_viol(ck, sk):.2e}); the model itself "
                      f"may be infeasible.  Handing point to SLSQP.")

        f_cur = sign * ok
        best = (f_cur, xk.copy()) if _viol(ck, sk) <= tol else None
        delta = 0.5
        it = stall = 0
        converged = False
        for it in range(1, max_iter + 1):
            f_lin, Jk = fd_jac_raw(xk)
            G = sign * Jk[0]                         # gradient of the signed objective
            tr = np.maximum(delta * scale_vec, integ)   # >=1 for integer vars
            lo = np.maximum(lb, xk - tr)
            hi = np.minimum(ub, xk + tr)
            xn, status = _lp_step(G, xk, f_lin[1:], Jk[1:], lo, hi)
            if xn is None:
                if status == 2 and delta < 64:       # feasible region outside the box
                    delta *= 4.0
                    continue
                delta *= 0.5
                if delta < 1e-7:
                    break
                continue
            dvec = xn - xk
            pred = float(G @ dvec)                   # predicted change (signed obj.)
            if pred > -1e-12 * max(1.0, abs(f_cur)):
                converged = True
                break                                # first-order optimal
            # quadratic model along the LP direction: bilinear/concave
            # objectives cannot be trusted over a full trust-region step
            if integ.any():
                t = 1.0
            else:
                t_probe = 2.0e-2
                op, cp, sp = vals(xk + t_probe * dvec)
                c2 = 2.0 * ((sign * op - f_cur) - t_probe * pred) / t_probe ** 2
                t = float(np.clip(-pred / c2, 1e-4, 1.0)) if c2 > 1e-12 else 1.0
            improved = False
            while t > 1e-4:
                xt = xk + t * dvec
                ot, ct, st = vals(xt)
                if _viol(ct, st) <= tol:             # feasibility at every step
                    ft = sign * ot
                    if ft <= f_cur + 1e-4 * t * pred:      # Armijo
                        improved = True
                        break
                t *= 0.5
            if improved:
                rho = (f_cur - ft) / max(-t * pred, 1e-300)
                xk, f_cur = xt, ft
                if best is None or f_cur < best[0]:
                    best = (f_cur, xk.copy())
                # the useful step length is t*delta: keep the trust region
                # proportional to it so the next LP direction is not a wildly
                # over-long vertex direction
                delta = float(np.clip(delta * t * (2.0 if rho > 0.75 else 1.0),
                                      1e-6, 20.0))
                stall = 0
                if it % 10 == 0:
                    print(f"    SLP iteration {it}: objective={sign * f_cur:.1f} "
                          f"trust region={delta:.3g} step={t:.3g} "
                          f"rho={rho:.2f} max violation={_viol(ct, st):.1e}", flush=True)
            else:
                stall += 1
                delta *= 0.5
                if delta < 1e-7 or stall > 15:
                    break
        if best is None:
            print("  SLP: no feasible iterate found; passing the "
                  "least-violating point to SLSQP.")
            return xk, False
        print(f"  SLP: iterations={it} objective={sign * best[0]:.6f} "
              f"max violation={violation(best[1]):.2e}"
              f"{'' if converged else ' (not converged)'}")
        return best[1], converged

    slp_converged = False
    if x_best is None and cons_affine and mode != "nonlinear":
        print("Affine constraints, nonlinear objective: SLP.")
        result = slp(x0, max_iter=slp_max_iter)
        if result is not None:
            x_best, slp_converged = result

    # ---- NLP path (SLSQP) -----------------------------------------------
    if x_best is None or (cons_affine and not slp_converged and not is_linear and not slp_only):
        if x_best is not None:
            print("  SLP stopped short of a first-order point; finishing with SLSQP.")
        # scale the objective to O(1) so SLSQP's relative tolerances work
        SCALE = max(1.0, abs(vals(x0)[0]))
        cache = {}

        vcache = {}

        def scaled(x, scale=None):
            """signed scaled objective, normalised constraint slacks"""
            o, g, s = vals(x)
            s = scale if scale is not None else s
            f = np.concatenate(([sign * o / SCALE], -g / s))
            if scale is None:
                vcache[x.tobytes()] = f
            return f, s

        def constraint_value(x, k):
            key = x.tobytes()
            if key not in vcache:
                scaled(x)
            return vcache[key][k + 1]

        def nlp_jac(x):
            f0, s = scaled(x)
            J = np.empty((len(f0), n))
            for i in range(n):
                h = max(1e-4, 1e-5 * abs(x[i]))
                xp = x.copy()
                xp[i] += h
                J[:, i] = (scaled(xp, s)[0] - f0) / h
            return f0, J

        def fun(x):
            key = x.tobytes()
            if key not in vcache:
                scaled(x)
            return vcache[key][0]

        def all_jac(x):
            key = x.tobytes()
            if key not in cache:
                cache[key] = nlp_jac(x)
            return cache[key][1]

        cons = [{"type": "ineq", "fun": (lambda x, k=k: constraint_value(x, k)),
                 "jac": (lambda x, k=k: all_jac(x)[k + 1])} for k in range(m_cons)]
        bounds = [(None if np.isinf(l) else l, None if np.isinf(u) else u)
                  for l, u in zip(lb, ub)]
        counter = {"k": 0}

        def _progress(xk, *args):
            counter["k"] += 1
            if counter["k"] % 10 == 0:
                print(f"    iteration {counter['k']}: objective={sign * vals(xk)[0]:.1f} "
                      f"max violation={violation(xk):.1e}", flush=True)

        rng = np.random.default_rng(7)
        warm = x0 if x_best is None else x_best
        starts = [warm, x0]
        best = None if x_best is None else (sign * vals(x_best)[0], x_best)
        for start in starts:
            res = minimize(fun, np.clip(start, lb, ub),
                           jac=lambda x: all_jac(x)[0], method="SLSQP",
                           bounds=bounds, constraints=cons,
                           options={"maxiter": 400, "ftol": 1e-10},
                           callback=_progress)
            f_signed = res.fun * SCALE                 # signed objective F = sign*profit
            viol = violation(res.x)
            print(f"  SLSQP: {res.message} | iterations={res.nit} | "
                  f"objective={sign * f_signed:.2f} | max violation={viol:.2e}")
            if viol <= tol and (best is None or f_signed < best[0]):
                best = (f_signed, res.x)
                break                     # feasible solution found
        x_best = best[1] if best else None

    if x_best is None:
        print("Optimization Failed: no feasible point found.")
        return None

    objective = vals(x_best)[0]
    print(f"Optimal objective: {objective:.6f}")
    for j, (cell, value) in enumerate(zip(var_cells, x_best)):
        s, coord = cell.split("!")
        wb[s][coord] = int(round(value)) if integ[j] == 1 else float(value)
    wb.calculation.fullCalcOnLoad = True
    return wb


def _dialog(save=False, initfile=""):
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk(); root.withdraw(); root.attributes("-topmost", True)
    kw = dict(title="Save solved model" if save else "Select Excel Solver Workbook",
              filetypes=[("Excel", "*.xlsx *.xlsm")])
    p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=initfile, **kw) if save else filedialog.askopenfilename(**kw)
    root.destroy()
    return p


_install_patches()


if __name__ == "__main__":
    argv = sys.argv[1:]
    mode = "nonlinear" if "--nonlinear" in argv else "linear" if "--linear" in argv else "auto"
    slp_only = "--slp-only" in argv
    try:
        slp_max_iter = int(argv[argv.index("--slp-iters") + 1]) if "--slp-iters" in argv else 40
    except (ValueError, IndexError):
        slp_max_iter = 40
    sheet = argv[argv.index("--sheet") + 1] if "--sheet" in argv else None
    files = [a for a in argv if not a.startswith("--") and a not in (sheet, str(slp_max_iter))]
    if (sel := files[0] if files else _dialog()) and (wb := solve_excel(sel, mode, sheet, slp_only, slp_max_iter)):
        if out := _dialog(save=True, initfile=f"pysolved-{Path(sel).name}"):
            wb.save(out); print("Saved to:", out)
