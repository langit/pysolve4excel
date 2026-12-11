"""Solve an Excel Solver model using `formulas`, `openpyxl`, and `scipy`.

Evaluation backend
------------------
Formula evaluation is delegated to `formulas` (a formula engine that builds a
dependency graph for the workbook).  It replaces the previous `xlcalculator`
backend together with all of its workarounds:

* defined names keep Excel's scoping rules (a sheet-local name shadows the
  global one), and range names, `$`-absolute references and SUMPRODUCT/MMULT
  are handled natively;
* `formulas` still ignores *sheet-local* defined names and has no `OFFSET()`,
  so `_prepare_workbook()` evaluates a temporary copy in which those two are
  folded into plain references.  The file you pass in is never modified, and
  the saved result comes from the original workbook;
* evaluation runs through a compiled `formulas` pipe (`ExcelModel.compile`),
  which costs one graph pass per trial point (~0.1 s on a 66-variable model).

Custom functions: `formulas` resolves every function name through a flat
name -> callable table (`formulas.get_functions()`), so a workbook that calls
an add-in UDF can be solved by putting that callable in `CUSTOM_FUNCTIONS`
below (or by passing `functions={...}` to `solve_excel`).  Tested with
formulas 1.3.3 and 1.3.4.

Solver
------
1. Solver metadata (`solver_adj`, `solver_lhs*`, ...) is read from the
   workbook's defined names with openpyxl, exactly as Excel stores it.
2. Decision (changing) cells may themselves contain formulas, e.g.
   B13 = MIN(B25,B35).  Their value in the saved workbook is the starting
   point; afterwards they are frozen: the optimiser supplies their value and
   the formula is never re-evaluated.  The solved number replaces the formula
   in the saved workbook (same as Excel's Solver).
3. One `formulas` pass yields the objective and every constraint residual at a
   trial point, so a finite-difference gradient costs one pass per variable.
4. Algorithm selection (in order):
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
"""
try:
    import numpy as np, openpyxl, formulas
    from openpyxl.utils import get_column_letter, range_boundaries
    from openpyxl.worksheet.formula import ArrayFormula
    from formulas.ranges import Ranges as _Ranges
    from scipy.optimize import Bounds, LinearConstraint, milp, minimize
except ImportError:
    input('''This program requires openpyxl, scipy and formulas.
Install them by running this command:

    pip install openpyxl scipy formulas

Press Enter key to exit...''')
    exit()

import os, sys, re, tempfile, atexit
from pathlib import Path


# ---------------------------------------------------------------------------
# 1. Custom Excel functions
# ---------------------------------------------------------------------------

#: Excel functions that `formulas` does not provide, typically UDFs coming
#: from an Excel add-in.  Keys are the names used in the workbook's formulas,
#: values are plain callables; `formulas` passes the already-evaluated
#: arguments, so a range arrives as a numpy array.
#:
#: Example::
#:
#:     def margin(price, cost):
#:         price, cost = np.asarray(price, float), np.asarray(cost, float)
#:         return (price - cost) / price
#:
#:     CUSTOM_FUNCTIONS = {"MARGIN": margin}
CUSTOM_FUNCTIONS = {}


def register_functions(functions=None):
    """Install `CUSTOM_FUNCTIONS` (plus `functions`) into formulas' table.

    `formulas` resolves every function through a flat name -> callable table,
    so adding an entry is all it takes for the parser to accept a workbook
    that calls an otherwise unknown (e.g. add-in) function.

    Releases differ in how the table is published: some export
    `formulas.set_functions()`, newer ones hand out the live registry from
    `get_functions()` so mutating it is enough.  Both are handled, and when
    nothing is being added the library is left completely alone.
    """
    wanted = dict(CUSTOM_FUNCTIONS)
    if functions:
        wanted.update(functions)
    if not wanted:
        return None
    table = formulas.get_functions()
    try:
        table.update(wanted)
    except (AttributeError, TypeError):            # read-only mapping
        table = dict(table)
        table.update(wanted)
    _publish_functions(table, wanted)
    return table


def _publish_functions(table, wanted):
    """Write `table` back into `formulas`, if that is still needed."""
    def visible():
        funcs = formulas.get_functions()
        return [name for name in wanted if name not in funcs]

    # 1.3.x: get_functions() is lru_cached and returns the live table, so the
    # update made by the caller already took effect.
    if not visible():
        return
    owners = [formulas]
    for name in ("functions", "functions.functions"):
        try:
            module = getattr(formulas, name, None)
        except Exception:                      # lazy submodule import failed
            module = None
        if module is not None and module is not formulas:
            owners.append(module)
    for owner in owners:
        setter = getattr(owner, "set_functions", None)
        if callable(setter):
            setter(table)
            if not visible():
                return
    for owner in owners:
        registry = getattr(owner, "FUNCTIONS", None)
        if isinstance(registry, dict) and registry is not table:
            registry.update(table)
            if not visible():
                return
    raise RuntimeError(
        "this build of formulas does not allow custom functions to be "
        f"registered (missing: {', '.join(sorted(visible()))})")


# ---------------------------------------------------------------------------
# 2. Workbook access through `formulas`
# ---------------------------------------------------------------------------

_NODE_RE = re.compile(
    r"^'?\[[^\]]+\](?P<sheet>(?:[^']|'')+)'?!\$?"
    r"(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)"
    r"(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?$")

_LOCAL_REF = re.compile(
    r"^(?:(?:'(?P<quoted>(?:[^']|'')+)'|(?P<plain>[^'!]+))!)?"
    r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)"
    r"(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?$")


def _scalar(value):
    """Unwrap a formulas/schedula value to a float."""
    for _ in range(3):
        if isinstance(value, (list, tuple)) and len(value) == 1:
            value = value[0]
        else:
            break
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float, np.number)):
        return float(value)

    # formulas.ranges.Ranges: the numbers live in its .value ndarray; empty
    # cells carry schedula's `empty` token, which is not numeric.
    wrapped = getattr(value, "value", None)
    if isinstance(wrapped, np.ndarray):
        return _scalar(wrapped)

    if isinstance(value, np.ndarray):
        flat = value.ravel()
        return _scalar(flat[0]) if flat.size else 0.0
    if isinstance(value, (str, bytes)):
        try:
            return float(value)
        except (TypeError, ValueError):
            return 0.0
    values = getattr(value, "values", None)          # pandas object
    if isinstance(values, np.ndarray):
        return _scalar(np.asarray(values))
    return 0.0


def _local_name_refs(ws):
    """{name: reference} for the sheet-local defined names of `ws`."""
    refs = {}
    try:
        items = list(ws.defined_names.items())
    except AttributeError:                         # very old openpyxl
        return refs
    for name, defn in items:
        match = _LOCAL_REF.match((defn.attr_text or "").strip())
        if not match:
            continue            # constants / formulas are left for formulas.py
        ref = f"{match.group('c1')}{match.group('r1')}"
        if match.group("c2"):
            ref += f":{match.group('c2')}{match.group('r2')}"
        sheet = match.group("quoted") or match.group("plain")
        if sheet and sheet.replace("''", "'").lower() != ws.title.lower():
            ref = "'" + sheet.replace("'", "''") + "'!" + ref
        refs[name] = ref
    return refs


def _quiet_remove(path):
    try:
        os.remove(path)
    except OSError:
        pass


_OFFSET_REF = re.compile(
    r"(?:(?:'(?P<quoted>[^']+)'|(?P<plain>[A-Za-z_][\w.]*))!)?"
    r"\$?(?P<c>[A-Z]{1,3})\$?(?P<r>\d+)")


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


def _constant_value(expr, sheet, values):
    """Evaluate an offset argument made of numbers and constant cells."""
    def repl(match):
        ref = match.group(0).replace("$", "")
        ref_sheet, coord = ref.split("!", 1) if "!" in ref else (sheet, ref)
        value = values.get((ref_sheet.strip("'").upper(), coord.upper()))
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError(f"non-constant reference {ref}")
        return repr(float(value))

    text = _OFFSET_REF.sub(repl, expr)
    text = re.sub(r"\bMOD\s*\(", "mod(", text, flags=re.I)
    if not re.fullmatch(r"(?:mod|[0-9eE+\-*/(),.%\s])+", text):
        raise ValueError(f"unsupported expression {expr}")
    return eval(text, {"__builtins__": {}}, {"mod": lambda a, b: a % b})


def _resolve_offsets(text, sheet, values):
    """Fold OFFSET(anchor, rows, cols[, h, w]) into a direct reference.

    `formulas` implements no OFFSET, so such a cell compiles to #NAME? and
    poisons everything downstream.  Only offsets that are constant at load
    time can be folded: the shift arguments must be numbers or arithmetic over
    cells whose cached value is a number.
    """
    while True:
        span = next(_find_calls(text, "OFFSET"), None)
        if span is None:
            return text
        start, end, body = span
        args = _split_args(body)
        try:
            anchor = args[0].strip()
            match = _OFFSET_REF.fullmatch(anchor)
            if match is None or not args[1].strip() or not args[2].strip():
                return text
            a_sheet = match.group("quoted") or match.group("plain") or sheet
            c0, r0, _, _ = range_boundaries(
                f"{match.group('c')}{match.group('r')}")
            rows = int(round(_constant_value(args[1], sheet, values)))
            cols = int(round(_constant_value(args[2], sheet, values)))
            height = (int(round(_constant_value(args[3], sheet, values)))
                      if len(args) > 3 and args[3].strip() else 1)
            width = (int(round(_constant_value(args[4], sheet, values)))
                     if len(args) > 4 and args[4].strip() else 1)
        except (ValueError, KeyError, IndexError, TypeError):
            return text
        row, col = r0 + rows, c0 + cols
        if row < 1 or col < 1 or height < 1 or width < 1:
            return text
        ref = f"{get_column_letter(col)}{row}"
        if height > 1 or width > 1:
            ref += f":{get_column_letter(col + width - 1)}{row + height - 1}"
        if a_sheet.replace("''", "'").lower() != sheet.lower():
            ref = "'" + a_sheet.replace("'", "''") + "'!" + ref
        text = text[:start] + ref + text[end:]


def _cached_values(path):
    """Numeric cell values as stored in the file (Excel's last calculation)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    return {(ws.title.upper(), c.coordinate.upper()): c.value
            for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)}


def _prepare_workbook(path):
    """Copy `path` into a form `formulas` can evaluate correctly.

    Two rewrites are needed, both purely textual and both scoped to the sheet
    the formula lives on:

    1. sheet-local defined names become their ranges (`formulas` registers
       only workbook-level names, see ExcelModel.add_references);
    2. OFFSET() with constant arguments becomes a direct reference
       (`formulas` has no OFFSET at all, such cells become #NAME?).

    Returns the temporary file path, or None when nothing had to change.
    """
    wb = openpyxl.load_workbook(path)
    values = None
    changed = 0
    for ws in wb.worksheets:
        names = _local_name_refs(ws)
        pattern = None
        if names:
            pattern = re.compile(
                r"(?<![A-Za-z0-9_.$])(" + "|".join(map(re.escape, names))
                + r")(?![A-Za-z0-9_.(])", re.I)
            lookup = {name.lower(): ref for name, ref in names.items()}

            def substitute(match):
                return lookup.get(match.group(1).lower(), match.group(0))

        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                array = isinstance(value, ArrayFormula)
                text = value.text if array else value
                if not isinstance(text, str) or not text.startswith("="):
                    continue
                new = text
                if pattern is not None:
                    parts = new.split('"')   # odd slices are string literals
                    for i in range(0, len(parts), 2):
                        parts[i] = pattern.sub(substitute, parts[i])
                    new = '"'.join(parts)
                if "OFFSET" in new.upper():
                    if values is None:
                        values = _cached_values(path)
                    new = _resolve_offsets(new, ws.title, values)
                if new == text:
                    continue
                cell.value = (ArrayFormula(ref=value.ref, text=new)
                              if array else new)
                changed += 1
    if not changed:
        return None
    handle, tmp = tempfile.mkstemp(prefix="pysolve-", suffix=".xlsx")
    os.close(handle)
    wb.save(tmp)
    atexit.register(_quiet_remove, tmp)
    return tmp


class Workbook:
    """A workbook loaded by `formulas` with an address -> node-id index."""

    def __init__(self, path, functions=None):
        register_functions(functions)
        self.path = Path(path)
        source = _prepare_workbook(path) or str(path)
        self.xl = formulas.ExcelModel().loads(str(source)).finish()
        if source != str(path):
            _quiet_remove(source)      # formulas read it eagerly; keep tidy
        cells = getattr(self.xl, "cells", None)
        if not cells and getattr(self.xl, "model", None) is not None:
            cells = getattr(self.xl.model, "cells", {})
        self.nodes = {}
        for key in cells:
            text = key[0] if isinstance(key, tuple) else key
            match = _NODE_RE.match(str(text))
            if match and not match.group("c2"):        # single cells only
                self.nodes[(match.group("sheet").replace("''", "'").upper(),
                            f"{match.group('c1')}{match.group('r1')}")] = key
        if not self.nodes:
            raise ValueError(f"{path}: formulas could not read any cell")
        self._pipes = {}

    def node(self, address):
        sheet, coord = address.split("!", 1)
        key = (sheet.strip("'").upper(), coord.replace("$", "").upper())
        try:
            return self.nodes[key]
        except KeyError:
            raise KeyError(f"{address} is not a cell of {self.path.name}")

    @staticmethod
    def _lookup(result, node):
        if node in result:
            return result[node]
        text = str(node)
        for key, value in result.items():
            if str(key) == text or (isinstance(key, tuple) and str(key[0]) == text):
                return value
        raise KeyError(text)

    def values(self, inputs, outputs):
        """Evaluate `outputs` with `inputs` pinned, as {address: float}.

        `inputs` maps "Sheet!A1" to a number.  Pinning a cell that carries a
        formula overrides that formula for this evaluation: that is how the
        frozen decision cells are fed to the model.
        """
        pinned = {self.node(a): float(v) for a, v in inputs.items()}
        wanted = {a: self.node(a) for a in outputs}
        try:
            result = self.xl.calculate(inputs=pinned,
                                       outputs=list(wanted.values()))
        except TypeError:                      # older/newer keyword layout
            result = self.xl.calculate(pinned, list(wanted.values()))
        return {a: _scalar(self._lookup(result, node))
                for a, node in wanted.items()}

    def function(self, inputs, outputs):
        """A compiled pipe: call it as ``pipe(*input_values)``.

        It returns the output values in `outputs` order.  `None` is returned
        when this formulas build cannot compile the graph; callers then fall
        back to `values()`, which is correct but about ten times slower.
        """
        if not inputs:
            return None
        key = (tuple(inputs), tuple(outputs))
        if key not in self._pipes:
            try:
                self._pipes[key] = self.xl.compile(
                    inputs=[self.node(a) for a in inputs],
                    outputs=[self.node(a) for a in outputs])
            except Exception:
                self._pipes[key] = None
        return self._pipes[key]

    def cell_range(self, address, value):
        """A one-cell `Ranges` pinned to `value`, for feeding a compiled pipe.

        A range built from pinned cells is assembled cell by cell, and since
        formulas 1.3.4 that assembler requires every input to carry `.values`;
        a bare number raises `AttributeError: 'float' object has no attribute
        'values'`.
        """
        return _Ranges().push(self.node(address), float(value))


# ---------------------------------------------------------------------------
# 3. Solver metadata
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
# 4. Evaluation at a trial point
# ---------------------------------------------------------------------------

class ModelEval:
    """Evaluate the objective and constraint cells at one trial point."""

    def __init__(self, workbook, roots, decisions=()):
        self.book = workbook
        self.roots = list(dict.fromkeys(roots))
        self.decisions = list(dict.fromkeys(decisions))
        self.current = {}
        self.start_values = {}
        # A compiled pipe is ~10x faster than calculate() and is built once for
        # the fixed set of decision cells / outputs this run needs.
        self.pipe = workbook.function(self.decisions, self.roots) \
            if self.decisions else None
        self._pin = None       # how the pipe wants its pinned values

    def prime(self):
        """Evaluate the workbook as saved, decision cells included.

        Decision cells are allowed to carry a formula (e.g. =MIN(B25,B35)) so
        that the workbook itself supplies their starting value; afterwards they
        are frozen and only `run()` writes to them.
        """
        self.start_values = self.book.values({}, self.roots + self.decisions)

    def number(self, address, default=0.0):
        """Numeric value of a cell in the workbook as saved."""
        return self.start_values.get(address, default)

    def run(self, x=None, variables=()):
        """One formulas pass with the decision cells pinned to `x`."""
        if x is not None and self.pipe is not None and len(x) == len(self.decisions):
            # formulas 1.3.4 wants a Ranges per pinned cell (a range built from
            # pinned cells is assembled cell by cell and the assembler reads
            # `value.values`); 1.3.3 and older take the bare numbers.
            styles = [self._pin] if self._pin else ["ranges", "numbers"]
            for style in styles:
                try:
                    if style == "ranges":
                        args = [self.book.cell_range(a, v)
                                for a, v in zip(self.decisions, x)]
                    else:
                        args = [float(v) for v in x]
                    result = self.pipe(*args)
                    if len(self.roots) == 1 and not isinstance(result, (list, tuple)):
                        result = [result]      # a single output is returned bare
                    self.current = dict(zip(self.roots, map(_scalar, result)))
                    self._pin = style
                    return
                except Exception:          # noqa: BLE001 - try the next form
                    continue
            print("  (compiled pipe unusable on this formulas build; "
                  "falling back to calculate())")
            self.pipe, self._pin = None, False
        pinned = {} if x is None else dict(zip(variables, x))
        self.current = self.book.values(pinned, self.roots)

    def value(self, address):
        return float(self.current[address])


# ---------------------------------------------------------------------------
# 5. Solve
# ---------------------------------------------------------------------------

def _formula_text(wb, roots):
    """Formulas on the sheets the model touches (for the smoothness test)."""
    out = []
    for name in {a.split("!", 1)[0] for a in roots}:
        for row in wb[name].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    out.append(cell.value.upper())
    return " ".join(out)


def solve_excel(path, mode="auto", sheet=None, slp_only=False, slp_max_iter=40,
                functions=None):
    wb = openpyxl.load_workbook(path, data_only=False, keep_vba=str(path).lower().endswith(".xlsm"))
    sh, obj_cell, obj_type, obj_val, var_cells, non_neg, constraints, tol = parse_solver(wb, sheet)
    tol = max(tol, 1e-9)                       # Solver "precision" setting
    if obj_type == 3:
        constraints.append((obj_cell, 2, obj_val))
    sign = -1.0 if obj_type == 1 else 1.0  # 1=max, 2=min, 3=target

    book = Workbook(path, functions)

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
    engine = ModelEval(book, roots, decisions=var_cells)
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

    def has_formula(address):
        sheet_name, coord = address.split("!", 1)
        value = wb[sheet_name][coord.replace("$", "")].value
        return isinstance(value, str) and value.startswith("=")

    formula_decisions = [c for c in var_cells if has_formula(c)]
    if formula_decisions:
        print(f"{len(formula_decisions)} decision cell(s) carry formulas; their "
              f"current results are used as the starting point and are replaced "
              f"by the solved values.")
    x0 = np.array([engine.number(c) for c in var_cells])

    NON_SMOOTH = ("ROUND(", "ROUNDUP(", "ROUNDDOWN(", "INT(", "TRUNC(", "IF(",
                  "MIN(", "MAX(", "ABS(", "MOD(")
    closure_text = _formula_text(wb, roots)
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
    input("Press Enter key to exit...")
