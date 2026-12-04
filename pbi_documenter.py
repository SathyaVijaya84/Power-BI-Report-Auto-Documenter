#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 PBI Documenter  -  Power BI report & semantic-model documentation generator
===============================================================================
 Reads a Power BI file and documents everything from the data source up to the
 visuals:

   SOURCE  ->  Power Query (M)  ->  Tables / Columns  ->  Relationships (joins)
           ->  Measures (DAX + lineage + complexity)  ->  RLS / Calc groups
           ->  Pages  ->  Visuals (fields, logic, complexity, workarounds)
           ->  Filters (Report / Page / Visual / Slicer / Drillthrough)
           ->  Bookmarks  ->  Findings & recommendations  ->  Unused objects

 Supported inputs
   *.pbit   Power BI template ........ full model + report (stdlib only)
   *.pbip   Power BI project ......... full model (TMDL or model.bim) + report
            (or the project folder / *.SemanticModel / *.Report folder)
   *.bim    model.bim file ........... model only
   *.pbix   Power BI report .......... report always; the model needs the
            optional 'pbixray' package (pip install pbixray). Without it, save
            the file as .pbit (File > Export > Power BI template) or .pbip.

 Outputs (written to <output folder>):
   <name>_documentation.html   single self-contained, searchable page
   <name>_documentation.xlsx   one sheet per section (needs openpyxl, else CSVs)
   <name>_documentation.md     markdown (good for Git / wiki)
   <name>_documentation.json   everything as structured data

 Usage
   python pbi_documenter.py                         (opens a file picker)
   python pbi_documenter.py "C:\\Reports\\Sales.pbix"
   python pbi_documenter.py Sales.pbit -o C:\\Docs --formats html,xlsx
   python pbi_documenter.py a.pbix b.pbit --no-visual-rating --include-auto-date
   python pbi_documenter.py Sales.pbix --redact      (mask servers/paths)
   python pbi_documenter.py --check                  (check optional packages)
   python pbi_documenter.py Sales.pbix --perf PerformanceData.json   (add measured timings)

 Privacy: 100 % offline. The script only reads the file you give it; no data
 or metadata leaves your machine. Only metadata is read, never table data.
===============================================================================
"""

import argparse
import csv
import datetime as _dt
import html
import io
import json
import os
import re
import sqlite3
import struct
import sys
import tempfile
import zipfile
from collections import Counter, OrderedDict, defaultdict

__version__ = "1.3.0"

# =============================================================================
# 1. Generic helpers
# =============================================================================


def decode_bytes(b):
    """Decode Power BI internal files (UTF-16-LE for Layout/DataModelSchema)."""
    if b is None:
        return ""
    if b[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return b.decode("utf-16")
    if len(b) > 1 and b[1:2] == b"\x00":
        return b.decode("utf-16-le", errors="replace")
    return b.decode("utf-8-sig", errors="replace")


def jload(x, default=None):
    """Parse JSON that may be a string, bytes or already a dict/list."""
    if x is None:
        return default
    if isinstance(x, (dict, list)):
        return x
    if isinstance(x, bytes):
        x = decode_bytes(x)
    x = x.strip()
    if not x:
        return default
    try:
        return json.loads(x)
    except Exception:
        return default


def as_text(x):
    """model.bim stores expressions as string OR list of lines."""
    if x is None:
        return ""
    if isinstance(x, list):
        return "\n".join(str(i) for i in x)
    return str(x)


def q_table(name):
    """Quote a table name the DAX way when needed."""
    if name is None:
        return "?"
    return name if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name) else "'" + name.replace("'", "''") + "'"


def is_auto_date(name):
    return bool(name) and (name.startswith("LocalDateTable_") or name.startswith("DateTableTemplate_"))


def stars(n):
    n = max(1, min(5, int(round(n))))
    return "\u2605" * n + "\u2606" * (5 - n)


def level_from_score(score, thresholds=(2.5, 5, 9, 14)):
    """Map numeric score to 1..5 level + label."""
    labels = ["Very Low", "Low", "Medium", "High", "Very High"]
    lvl = 1
    for t in thresholds:
        if score > t:
            lvl += 1
    return lvl, labels[lvl - 1]


SECRET_RE = re.compile(r"(?i)\b(password|pwd|secret|accountkey|sharedaccesssignature|token)\s*=\s*[^;\"]*")


def mask_secrets(s):
    return SECRET_RE.sub(lambda m: m.group(1) + "=***", s or "")


class Redactor:
    """Optionally masks server names, databases, URLs and file paths."""

    def __init__(self, enabled):
        self.enabled = enabled
        self.map = {}

    def __call__(self, value, kind="value"):
        if not self.enabled or not value:
            return value
        key = (kind, value)
        if key not in self.map:
            self.map[key] = "<%s-%d>" % (kind, len([k for k in self.map if k[0] == kind]) + 1)
        return self.map[key]


def short(s, n=160):
    s = (s or "").replace("\r", "")
    one = " ".join(s.split())
    return one if len(one) <= n else one[: n - 1] + "\u2026"


def camel_words(s):
    return re.sub(r"(?<=[a-z0-9])(?=[A-Z])", " ", s or "").strip().capitalize()


# =============================================================================
# 2. File container (zip or folder) abstraction
# =============================================================================


class Container:
    def __init__(self, path):
        self.path = path
        self.is_zip = os.path.isfile(path) and zipfile.is_zipfile(path)
        if self.is_zip:
            self.zip = zipfile.ZipFile(path)
            self._names = [n.replace("\\", "/") for n in self.zip.namelist()]
        else:
            self._names = []
            for root, _dirs, files in os.walk(path):
                for f in files:
                    full = os.path.join(root, f)
                    self._names.append(os.path.relpath(full, path).replace("\\", "/"))

    def names(self):
        return self._names

    def exists(self, name):
        return name in self._names

    def read(self, name):
        if self.is_zip:
            return self.zip.read(name)
        with open(os.path.join(self.path, name), "rb") as fh:
            return fh.read()

    def text(self, name):
        return decode_bytes(self.read(name))

    def json(self, name, default=None):
        try:
            return jload(self.text(name), default)
        except Exception:
            return default


# =============================================================================
# 3. Semantic-model loaders  ->  normalised "model.bim-like" dict
# =============================================================================


def normalise_bim(bim):
    """Take a model.bim / DataModelSchema dict and return the inner model."""
    model = bim.get("model", bim) if isinstance(bim, dict) else {}
    model.setdefault("tables", [])
    model.setdefault("relationships", [])
    model.setdefault("roles", [])
    model.setdefault("expressions", [])
    model.setdefault("dataSources", [])
    return model


# ---------- 3a. TMDL (PBIP projects) ----------------------------------------

TMDL_OBJECTS = {
    "model", "database", "table", "column", "measure", "partition", "hierarchy", "level",
    "relationship", "role", "tablePermission", "columnPermission", "expression",
    "calculationGroup", "calculationItem", "annotation", "extendedProperty", "dataSource",
    "culture", "perspective", "perspectiveTable", "perspectiveColumn", "perspectiveMeasure",
    "perspectiveHierarchy", "queryGroup", "kpi", "variation", "linguisticMetadata",
    "formatStringDefinition", "detailRowsDefinition", "refreshPolicy", "member", "ref",
    "calendar", "function", "alternateOf", "dataCoverageDefinition", "translation",
    "translatedName", "translatedCaption", "translatedDescription", "translatedDisplayFolder",
}


def tmdl_unquote(name):
    name = (name or "").strip()
    if len(name) >= 2 and name[0] == "'" and name[-1] == "'":
        return name[1:-1].replace("''", "'")
    return name


def tmdl_split_name_value(rest):
    """'Total Sales' = SUM(x)  ->  ("Total Sales", "SUM(x)")."""
    rest = rest.strip()
    if rest.startswith("'"):
        i = 1
        while i < len(rest):
            if rest[i] == "'":
                if i + 1 < len(rest) and rest[i + 1] == "'":
                    i += 2
                    continue
                break
            i += 1
        name = rest[: i + 1]
        tail = rest[i + 1:].strip()
    else:
        m = re.match(r"([^=]*?)\s*(=.*)?$", rest)
        name = m.group(1)
        tail = (m.group(2) or "").strip()
    value = None
    if tail.startswith("="):
        value = tail[1:].strip()
    return tmdl_unquote(name), value


def _indent(line):
    n = 0
    for ch in line:
        if ch == "\t":
            n += 1
        elif ch == " ":
            n += 0.25
        else:
            break
    return int(n)


def parse_tmdl_text(text):
    """Very tolerant TMDL parser -> list of nodes {kind,name,value,props,children,desc}."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    root = {"kind": "root", "children": [], "props": {}, "indent": -1}
    stack = [root]
    pending_desc = []
    i = 0

    def collect_expr(start, base_indent, first):
        """Collect a multi-line expression; returns (expr, next_index)."""
        out = []
        j = start
        if first is not None and first.startswith("```"):
            first = first[3:]
            if first.strip():
                out.append(first)
            while j < len(lines):
                ln = lines[j]
                j += 1
                if ln.strip().startswith("```"):
                    break
                out.append(ln)
            return _dedent(out), j
        if first:
            out.append(first)
        while j < len(lines):
            ln = lines[j]
            if ln.strip() == "":
                # keep blank lines only if expression continues afterwards
                k = j
                while k < len(lines) and lines[k].strip() == "":
                    k += 1
                if k < len(lines) and _indent(lines[k]) >= base_indent + 2:
                    out.extend([""] * (k - j))
                    j = k
                    continue
                break
            if _indent(ln) >= base_indent + 2:
                out.append(ln)
                j += 1
            else:
                break
        return _dedent(out), j

    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s:
            i += 1
            continue
        ind = _indent(raw)
        if s.startswith("///"):
            pending_desc.append(s[3:].strip())
            i += 1
            continue
        if s.startswith("//"):
            i += 1
            continue
        m = re.match(r"^([A-Za-z]+)(?:\s+(.*))?$", s)
        kw = m.group(1) if m else None
        is_obj = (kw in TMDL_OBJECTS and m.group(2) is not None and not re.match(r"^[A-Za-z]+\s*:", s)) or \
            (kw in ("calculationGroup", "refreshPolicy", "detailRowsDefinition", "formatStringDefinition") and m.group(2) is None)
        if kw in ("createOrReplace",):
            i += 1
            continue
        while stack and stack[-1]["indent"] >= ind:
            stack.pop()
        parent = stack[-1] if stack else root
        if is_obj:
            name, value = tmdl_split_name_value(m.group(2) or "")
            node = {"kind": kw, "name": name, "value": None, "props": {}, "children": [],
                    "indent": ind, "desc": " ".join(pending_desc) or None}
            pending_desc = []
            if value is not None:
                expr, i = collect_expr(i + 1, ind, value)
                node["value"] = expr
            else:
                i += 1
            parent["children"].append(node)
            stack.append(node)
            continue
        pending_desc = []
        pm = re.match(r"^([A-Za-z][\w]*)\s*(:|=)\s*(.*)$", s)
        if pm:
            key, sep, val = pm.group(1), pm.group(2), pm.group(3)
            if sep == "=":
                expr, i = collect_expr(i + 1, ind, val)
                parent["props"][key] = expr
            else:
                parent["props"][key] = val.strip()
                i += 1
            continue
        # bare boolean flag e.g. "isHidden"
        if re.fullmatch(r"[A-Za-z]+", s):
            parent["props"][s] = "true"
        i += 1
    return root["children"]


def _dedent(lines):
    lines = list(lines)
    while lines and not lines[-1].strip():
        lines.pop()
    real = [l for l in lines if l.strip()]
    if not real:
        return "\n".join(l.strip() for l in lines)
    # remove common leading whitespace (tabs or spaces)
    def lead(l):
        return len(l) - len(l.lstrip("\t "))
    cut = min(lead(l) for l in real)
    return "\n".join(l[cut:] if len(l) >= cut else l.strip() for l in lines)


def tmdl_split_colref(ref):
    """Sales.ProductKey  /  'Dim Product'.'Product Key'  ->  (table, column)."""
    ref = ref.strip()
    parts, cur, inq, i = [], "", False, 0
    while i < len(ref):
        ch = ref[i]
        if ch == "'":
            if inq and i + 1 < len(ref) and ref[i + 1] == "'":
                cur += "'"
                i += 2
                continue
            inq = not inq
        elif ch == "." and not inq:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
        i += 1
    parts.append(cur)
    if len(parts) >= 2:
        return parts[0].strip(), ".".join(parts[1:]).strip()
    return None, parts[0]


def _b(v, default=False):
    if v is None:
        return default
    return str(v).strip().lower() in ("true", "1", "yes")


def model_from_tmdl(container, prefix):
    files = [n for n in container.names() if n.startswith(prefix) and n.endswith(".tmdl")
             and "/cultures/" not in n]
    nodes = []
    for f in sorted(files):
        try:
            nodes.extend(parse_tmdl_text(container.text(f)))
        except Exception as e:  # keep going on a bad file
            print("   ! could not parse %s: %s" % (f, e))
    model = {"tables": [], "relationships": [], "roles": [], "expressions": [], "dataSources": []}

    def walk(nlist):
        for n in nlist:
            k = n["kind"]
            if k in ("model", "database"):
                model["culture"] = n["props"].get("culture")
                walk(n["children"])
            elif k == "table":
                model["tables"].append(tmdl_table(n))
            elif k == "relationship":
                p = n["props"]
                ft, fc = tmdl_split_colref(p.get("fromColumn", ""))
                tt, tc = tmdl_split_colref(p.get("toColumn", ""))
                model["relationships"].append({
                    "name": n["name"], "fromTable": tmdl_unquote(ft), "fromColumn": tmdl_unquote(fc),
                    "toTable": tmdl_unquote(tt), "toColumn": tmdl_unquote(tc),
                    "crossFilteringBehavior": p.get("crossFilteringBehavior", "oneDirection"),
                    "isActive": _b(p.get("isActive"), True),
                    "fromCardinality": p.get("fromCardinality", "many"),
                    "toCardinality": p.get("toCardinality", "one"),
                    "securityFilteringBehavior": p.get("securityFilteringBehavior"),
                })
            elif k == "role":
                model["roles"].append({
                    "name": n["name"], "modelPermission": n["props"].get("modelPermission", "read"),
                    "tablePermissions": [{"name": c["name"], "filterExpression": c["value"] or c["props"].get("filterExpression")}
                                         for c in n["children"] if c["kind"] == "tablePermission"],
                    "members": [c["name"] for c in n["children"] if c["kind"] == "member"],
                })
            elif k == "expression":
                model["expressions"].append({"name": n["name"], "kind": n["props"].get("kind", "m"),
                                             "expression": n["value"] or "", "description": n["desc"]})
            elif k == "dataSource":
                model["dataSources"].append({"name": n["name"], **n["props"]})
            else:
                walk(n["children"])
    walk(nodes)
    return model


def tmdl_table(n):
    t = {"name": n["name"], "description": n["desc"], "isHidden": _b(n["props"].get("isHidden")),
         "columns": [], "measures": [], "partitions": [], "hierarchies": []}
    for c in n["children"]:
        k, p = c["kind"], c["props"]
        if k == "column":
            col = {"name": c["name"], "dataType": p.get("dataType"), "isHidden": _b(p.get("isHidden")),
                   "sourceColumn": p.get("sourceColumn"), "formatString": p.get("formatString"),
                   "displayFolder": p.get("displayFolder"), "sortByColumn": tmdl_unquote(p.get("sortByColumn", "")) or None,
                   "summarizeBy": p.get("summarizeBy"), "dataCategory": p.get("dataCategory"),
                   "description": c["desc"], "type": p.get("type")}
            if c["value"]:
                col["expression"] = c["value"]
                col["type"] = col["type"] or "calculated"
            ext = [e for e in c["children"] if e["kind"] == "extendedProperty"]
            if ext:
                col["extendedProperties"] = [{"name": e["name"], "value": e["value"]} for e in ext]
            t["columns"].append(col)
        elif k == "measure":
            t["measures"].append({"name": c["name"], "expression": c["value"] or "",
                                  "formatString": p.get("formatString"), "displayFolder": p.get("displayFolder"),
                                  "description": c["desc"], "isHidden": _b(p.get("isHidden")),
                                  "formatStringDefinition": p.get("formatStringDefinition")})
        elif k == "partition":
            ptype = (c["value"] or "m").strip()
            t["partitions"].append({"name": c["name"], "mode": p.get("mode", "import"),
                                    "source": {"type": ptype, "expression": p.get("source", "")}})
        elif k == "hierarchy":
            t["hierarchies"].append({"name": c["name"], "levels": [
                {"name": l["name"], "column": tmdl_unquote(l["props"].get("column", ""))}
                for l in c["children"] if l["kind"] == "level"]})
        elif k == "calculationGroup":
            t["calculationGroup"] = {"precedence": p.get("precedence"), "calculationItems": [
                {"name": ci["name"], "expression": ci["value"] or ci["props"].get("expression", ""),
                 "ordinal": ci["props"].get("ordinal")}
                for ci in c["children"] if ci["kind"] == "calculationItem"]}
    return t


# ---------- 3b. PBIX DataModel via pbixray (optional) ------------------------

DT_MAP = {1: "automatic", 2: "string", 6: "int64", 8: "double", 9: "dateTime", 10: "decimal",
          11: "boolean", 17: "binary", 19: "unknown", 20: "variant"}
COLTYPE_MAP = {1: "data", 2: "calculated", 3: "rowNumber", 4: "calculatedTableColumn"}
PARTTYPE_MAP = {1: "query", 2: "calculated", 3: "none", 4: "m", 5: "entity", 6: "policyRange",
                7: "calculationGroup", 8: "inferred", 9: "parquet"}
MODE_MAP = {0: "import", 1: "directQuery", 2: "default", 3: "push", 4: "dual", 5: "directLake"}
XF_MAP = {1: "oneDirection", 2: "bothDirections", 3: "automatic"}
CARD_MAP = {0: "none", 1: "one", 2: "many"}
SUMM_MAP = {1: "default", 2: "none", 3: "sum", 4: "min", 5: "max", 6: "count", 7: "average", 8: "distinctCount"}
PERM_MAP = {1: "none", 2: "read", 3: "readRefresh", 4: "refresh", 5: "administrator"}


def model_from_sqlite(db_path):
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row

    def rows(table):
        try:
            return [dict(r) for r in con.execute("SELECT * FROM [%s]" % table)]
        except sqlite3.Error:
            return []

    tables = {r["ID"]: {"name": r["Name"], "description": r.get("Description"), "isHidden": bool(r.get("IsHidden")),
                        "columns": [], "measures": [], "partitions": [], "hierarchies": [],
                        "_cg": r.get("CalculationGroupID")} for r in rows("Table")
              if not ((r.get("SystemFlags") or 0) & 1) and not re.match(r"^[HRU]\$", r.get("Name") or "")}
    cols_by_id = {}
    for r in rows("Column"):
        ctype = COLTYPE_MAP.get(r.get("Type"), "data")
        name = r.get("ExplicitName") or r.get("InferredName")
        cols_by_id[r["ID"]] = (r["TableID"], name)
        if ctype == "rowNumber" or r["TableID"] not in tables:
            continue
        tables[r["TableID"]]["columns"].append({
            "_id": r["ID"], "name": name, "type": ctype,
            "dataType": DT_MAP.get(r.get("ExplicitDataType") or r.get("InferredDataType"), ""),
            "expression": r.get("Expression"), "sourceColumn": r.get("SourceColumn"),
            "isHidden": bool(r.get("IsHidden")), "formatString": r.get("FormatString"),
            "displayFolder": r.get("DisplayFolder"), "summarizeBy": SUMM_MAP.get(r.get("SummarizeBy")),
            "dataCategory": r.get("DataCategory"), "description": r.get("Description"),
            "_sortby": r.get("SortByColumnID")})
    for t in tables.values():
        for c in t["columns"]:
            sb = c.pop("_sortby", None)
            if sb and sb in cols_by_id:
                c["sortByColumn"] = cols_by_id[sb][1]
    ext = defaultdict(list)
    for r in rows("ExtendedProperty"):
        if r.get("ObjectType") == 4:
            ext[r["ObjectID"]].append({"name": r.get("Name"), "value": r.get("Value")})
    for t in tables.values():
        for c in t["columns"]:
            cid = c.pop("_id", None)
            if cid in ext:
                c["extendedProperties"] = ext[cid]
    for r in rows("Measure"):
        if r["TableID"] in tables:
            tables[r["TableID"]]["measures"].append({
                "name": r["Name"], "expression": r.get("Expression") or "", "formatString": r.get("FormatString"),
                "displayFolder": r.get("DisplayFolder"), "description": r.get("Description"),
                "isHidden": bool(r.get("IsHidden"))})
    for r in rows("Partition"):
        if r["TableID"] in tables:
            tables[r["TableID"]]["partitions"].append({
                "name": r["Name"], "mode": MODE_MAP.get(r.get("Mode"), "import"),
                "source": {"type": PARTTYPE_MAP.get(r.get("Type"), "m"), "expression": r.get("QueryDefinition") or ""}})
    hier = {}
    for r in rows("Hierarchy"):
        if r["TableID"] in tables:
            h = {"name": r["Name"], "levels": []}
            hier[r["ID"]] = h
            tables[r["TableID"]]["hierarchies"].append(h)
    for r in sorted(rows("Level"), key=lambda x: x.get("Ordinal") or 0):
        if r["HierarchyID"] in hier:
            hier[r["HierarchyID"]]["levels"].append({"name": r["Name"], "column": cols_by_id.get(r.get("ColumnID"), (0, None))[1]})
    cgs = {r["ID"]: r for r in rows("CalculationGroup")}
    items = defaultdict(list)
    for r in rows("CalculationItem"):
        items[r["CalculationGroupID"]].append({"name": r["Name"], "expression": r.get("Expression") or "", "ordinal": r.get("Ordinal")})
    for cg_id, cg in cgs.items():
        if cg["TableID"] in tables:
            tables[cg["TableID"]]["calculationGroup"] = {"precedence": cg.get("Precedence"), "calculationItems": items[cg_id]}
    rels = []
    for r in rows("Relationship"):
        ft, fc = cols_by_id.get(r.get("FromColumnID"), (None, None))
        tt, tc = cols_by_id.get(r.get("ToColumnID"), (None, None))
        rels.append({"name": r.get("Name"), "fromTable": tables.get(r.get("FromTableID"), {}).get("name"),
                     "fromColumn": fc, "toTable": tables.get(r.get("ToTableID"), {}).get("name"), "toColumn": tc,
                     "isActive": bool(r.get("IsActive", 1)),
                     "crossFilteringBehavior": XF_MAP.get(r.get("CrossFilteringBehavior"), "oneDirection"),
                     "fromCardinality": CARD_MAP.get(r.get("FromCardinality"), "many"),
                     "toCardinality": CARD_MAP.get(r.get("ToCardinality"), "one"),
                     "securityFilteringBehavior": {1: "oneDirection", 2: "bothDirections", 3: "none"}.get(r.get("SecurityFilteringBehavior"))})
    roles = {}
    for r in rows("Role"):
        roles[r["ID"]] = {"name": r["Name"], "modelPermission": PERM_MAP.get(r.get("ModelPermission"), "read"),
                          "tablePermissions": [], "members": []}
    for r in rows("TablePermission"):
        if r["RoleID"] in roles:
            roles[r["RoleID"]]["tablePermissions"].append({"name": tables.get(r["TableID"], {}).get("name"),
                                                           "filterExpression": r.get("FilterExpression")})
    for r in rows("RoleMembership"):
        if r.get("RoleID") in roles:
            roles[r["RoleID"]]["members"].append(r.get("MemberName"))
    exprs = [{"name": r["Name"], "kind": "m", "expression": r.get("Expression") or "", "description": r.get("Description")}
             for r in rows("Expression")]
    dss = [{"name": r.get("Name"), "connectionString": mask_secrets(r.get("ConnectionString") or ""), "type": r.get("Type")}
           for r in rows("DataSource")]
    mdl = rows("Model")
    con.close()
    for t in tables.values():
        t.pop("_cg", None)
    return {"tables": list(tables.values()), "relationships": rels, "roles": list(roles.values()),
            "expressions": exprs, "dataSources": dss, "culture": (mdl[0].get("Culture") if mdl else None)}


def model_from_pbix(path, notes):
    try:
        from pbixray import PBIXRay  # type: ignore
    except Exception:
        notes.append("MODEL NOT READ: this .pbix stores its semantic model (tables, measures, relationships AND all Power Query / "
                     "native SQL) in a compressed block. Fix it with ONE of these: (1) run  python -m pip install pbixray  "
                     "then re-run this tool, or (2) in Power BI Desktop use File > Export > Power BI template and run this tool "
                     "on the .pbit file. Run  python pbi_documenter.py --check  to see what is installed.")
        return None, {}
    px = PBIXRay(path)
    stats = {}
    try:
        st = px.statistics
        for r in st.to_dict("records"):
            stats[(r.get("TableName"), r.get("ColumnName"))] = r
    except Exception:
        pass
    # Preferred: raw TOM metadata (full fidelity) decoded by pbixray, read with stdlib sqlite3
    try:
        from pbixray.utils import get_data_slice  # type: ignore
        buf = get_data_slice(px._data_model, "metadata.sqlitedb")
        fd, tmp = tempfile.mkstemp(suffix=".sqlitedb")
        with os.fdopen(fd, "wb") as fh:
            fh.write(bytes(buf))
        try:
            return model_from_sqlite(tmp), stats
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
    except Exception as e:
        notes.append("pbixray low-level metadata read failed (%s); using pbixray summary API." % e)
    # Fallback: pbixray public API (less detail)
    model = {"tables": [], "relationships": [], "roles": [], "expressions": [], "dataSources": []}
    tbl = {}

    def T(name):
        if name not in tbl:
            tbl[name] = {"name": name, "columns": [], "measures": [], "partitions": [], "hierarchies": []}
            model["tables"].append(tbl[name])
        return tbl[name]
    try:
        for r in px.schema.to_dict("records"):
            T(r["TableName"])["columns"].append({"name": r["ColumnName"], "dataType": str(r.get("PandasDataType")), "type": "data"})
        for r in px.dax_columns.to_dict("records"):
            cols = T(r["TableName"])["columns"]
            for c in cols:
                if c["name"] == r["ColumnName"]:
                    c.update(type="calculated", expression=r["Expression"])
        for r in px.dax_measures.to_dict("records"):
            T(r["TableName"])["measures"].append({"name": r["Name"], "expression": r.get("Expression") or "",
                                                  "displayFolder": r.get("DisplayFolder"), "description": r.get("Description")})
        for r in px.power_query.to_dict("records"):
            T(r["TableName"])["partitions"].append({"name": r["TableName"], "mode": "import", "source": {"type": "m", "expression": r["Expression"]}})
        for r in px.dax_tables.to_dict("records"):
            T(r["TableName"])["partitions"].append({"name": r["TableName"], "mode": "import", "source": {"type": "calculated", "expression": r["Expression"]}})
        for r in px.relationships.to_dict("records"):
            card = str(r.get("Cardinality") or "M:1")
            model["relationships"].append({
                "fromTable": r.get("FromTableName"), "fromColumn": r.get("FromColumnName"),
                "toTable": r.get("ToTableName"), "toColumn": r.get("ToColumnName"), "isActive": bool(r.get("IsActive", 1)),
                "crossFilteringBehavior": "bothDirections" if "both" in str(r.get("CrossFilteringBehavior", "")).lower() else "oneDirection",
                "fromCardinality": "one" if card.startswith("1") else "many", "toCardinality": "many" if card.endswith("M") else "one"})
    except Exception as e:
        notes.append("pbixray summary API failed: %s" % e)
    return model, stats


# ---------- 3c. DataMashup (Power Query package) ----------------------------


def parse_datamashup(b):
    """Return OrderedDict {query_name: M expression} from a DataMashup blob."""
    out = OrderedDict()
    try:
        _ver, plen = struct.unpack_from("<II", b, 0)
        pkg = zipfile.ZipFile(io.BytesIO(b[8:8 + plen]))
        m = pkg.read("Formulas/Section1.m").decode("utf-8-sig", errors="replace")
    except Exception:
        return out
    pat = re.compile(r'(?m)^shared\s+(#"(?:[^"]|"")+"|[A-Za-z_][\w\.]*)\s*=\s*')
    hits = list(pat.finditer(m))
    for i, h in enumerate(hits):
        name = h.group(1)
        if name.startswith('#"'):
            name = name[2:-1].replace('""', '"')
        end = hits[i + 1].start() if i + 1 < len(hits) else len(m)
        expr = m[h.end():end].rstrip().rstrip(";").rstrip()
        out[name] = expr
    return out


# =============================================================================
# 4. Report loaders  (legacy Layout JSON  &  new PBIR folder format)
# =============================================================================

AGG_FN = {0: "Sum", 1: "Avg", 2: "Count", 3: "Min", 4: "Max", 5: "CountNonNull", 6: "Median",
          7: "StdDev", 8: "Variance"}
CMP_OP = {0: "=", 1: ">", 2: ">=", 3: "<", 4: "<="}
ARITH_OP = {0: "+", 1: "-", 2: "*", 3: "/"}
TIME_UNIT = {0: "Day", 1: "Week", 2: "Month", 3: "Year", 4: "Decade", 5: "Second", 6: "Minute", 7: "Hour"}


def clean_literal(v):
    if v is None:
        return "null"
    v = str(v)
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)[LDM]", v)
    if m:
        return m.group(1)
    m = re.fullmatch(r"datetime'([^']*)'", v)
    if m:
        return m.group(1).replace("T00:00:00", "")
    if len(v) >= 2 and v[0] == "'" and v[-1] == "'":
        return '"' + v[1:-1].replace("''", "'") + '"'
    return v


class QX:
    """Renders Power BI 'semantic query' expressions (filters/visual fields) to text."""

    def __init__(self, from_list=None):
        self.alias = {}
        self.subq = {}
        for f in from_list or []:
            if not isinstance(f, dict):
                continue
            if "Entity" in f:
                self.alias[f.get("Name")] = f["Entity"]
            elif isinstance(f.get("Expression"), dict) and "Subquery" in f["Expression"]:
                self.subq[f.get("Name")] = self.subquery_text(f["Expression"]["Subquery"].get("Query", {}))

    def entity(self, e):
        if not isinstance(e, dict):
            return None
        sr = e.get("SourceRef")
        if isinstance(sr, dict):
            return sr.get("Entity") or self.alias.get(sr.get("Source"), sr.get("Source"))
        return None

    def info(self, x):
        """Structured info about a field expression."""
        if not isinstance(x, dict):
            return {"kind": "?", "text": str(x)}
        if "Column" in x:
            c = x["Column"]
            ent, prop = self.entity(c.get("Expression", {})), c.get("Property")
            return {"kind": "Column", "entity": ent, "prop": prop, "text": "%s[%s]" % (q_table(ent), prop)}
        if "Measure" in x:
            c = x["Measure"]
            ent, prop = self.entity(c.get("Expression", {})), c.get("Property")
            return {"kind": "Measure", "entity": ent, "prop": prop, "text": "[%s]" % prop}
        if "Aggregation" in x:
            a = x["Aggregation"]
            inner = self.info(a.get("Expression", {}))
            fn = AGG_FN.get(a.get("Function"), "Agg%s" % a.get("Function"))
            d = dict(inner)
            d.update(kind="Aggregation", agg=fn, text="%s(%s)" % (fn, inner.get("text")))
            return d
        if "HierarchyLevel" in x:
            h = x["HierarchyLevel"]
            hier = h.get("Expression", {}).get("Hierarchy", {})
            hexp = hier.get("Expression", {})
            level = h.get("Level")
            if "PropertyVariationSource" in hexp:
                pvs = hexp["PropertyVariationSource"]
                ent, prop = self.entity(pvs.get("Expression", {})), pvs.get("Property")
                return {"kind": "Column", "entity": ent, "prop": prop, "auto_date": True,
                        "text": "%s[%s] \u203a %s" % (q_table(ent), prop, level)}
            ent = self.entity(hexp)
            return {"kind": "HierarchyLevel", "entity": ent, "hierarchy": hier.get("Hierarchy"), "level": level,
                    "prop": level, "text": "%s[%s] \u203a %s" % (q_table(ent), hier.get("Hierarchy"), level)}
        if "Hierarchy" in x:
            hier = x["Hierarchy"]
            ent = self.entity(hier.get("Expression", {}))
            return {"kind": "Hierarchy", "entity": ent, "hierarchy": hier.get("Hierarchy"),
                    "text": "%s[%s]" % (q_table(ent), hier.get("Hierarchy"))}
        if "NativeVisualCalculation" in x:
            v = x["NativeVisualCalculation"]
            return {"kind": "VisualCalc", "prop": v.get("Name"), "expression": v.get("Expression"),
                    "text": "VisualCalc %s = %s" % (v.get("Name"), short(v.get("Expression"), 200))}
        return {"kind": "Expr", "text": self.val(x)}

    def val(self, x):
        if not isinstance(x, dict):
            return str(x)
        for k in ("Column", "Measure", "Aggregation", "HierarchyLevel", "Hierarchy", "NativeVisualCalculation"):
            if k in x:
                return self.info(x)["text"]
        if "Literal" in x:
            return clean_literal(x["Literal"].get("Value"))
        if "Arithmetic" in x:
            a = x["Arithmetic"]
            return "(%s %s %s)" % (self.val(a.get("Left")), ARITH_OP.get(a.get("Operator"), "?"), self.val(a.get("Right")))
        if "DateSpan" in x:
            d = x["DateSpan"]
            return "DateSpan(%s, %s)" % (self.val(d.get("Expression")), TIME_UNIT.get(d.get("TimeUnit"), d.get("TimeUnit")))
        if "DateAdd" in x:
            d = x["DateAdd"]
            return "DateAdd(%s, %s %s)" % (self.val(d.get("Expression")), d.get("Amount"), TIME_UNIT.get(d.get("TimeUnit"), d.get("TimeUnit")))
        if "Now" in x:
            return "Now()"
        if "SelectRef" in x:
            return "[%s]" % x["SelectRef"].get("ExpressionName")
        if "Subquery" in x:
            return self.subquery_text(x["Subquery"].get("Query", {}))
        if "SourceRef" in x:
            return self.subq.get(x["SourceRef"].get("Source"), str(self.entity(x)))
        if "ScopedEval" in x:
            return "ScopedEval(%s)" % self.val(x["ScopedEval"].get("Expression"))
        if "Null" in x:
            return "null"
        k = next(iter(x.keys()), "?")
        return "%s(\u2026)" % k

    def cond(self, c):
        if not isinstance(c, dict):
            return str(c)
        if "And" in c:
            return "(%s AND %s)" % (self.cond(c["And"].get("Left")), self.cond(c["And"].get("Right")))
        if "Or" in c:
            return "(%s OR %s)" % (self.cond(c["Or"].get("Left")), self.cond(c["Or"].get("Right")))
        if "Not" in c:
            inner = c["Not"].get("Expression", {})
            if "In" in inner:
                return self.cond(inner).replace(" IN ", " NOT IN ", 1)
            if "Contains" in inner:
                return self.cond(inner).replace(" CONTAINS ", " DOES NOT CONTAIN ", 1)
            return "NOT (%s)" % self.cond(inner)
        if "Comparison" in c:
            k = c["Comparison"]
            return "%s %s %s" % (self.val(k.get("Left")), CMP_OP.get(k.get("ComparisonKind"), "?"), self.val(k.get("Right")))
        if "In" in c:
            i = c["In"]
            exprs = [self.val(e) for e in i.get("Expressions", [])]
            lhs = exprs[0] if len(exprs) == 1 else "(" + ", ".join(exprs) + ")"
            if "Values" in i:
                tuples = []
                for t in i.get("Values", []):
                    vals = [self.val(v) for v in t]
                    tuples.append(vals[0] if len(vals) == 1 else "(" + ", ".join(vals) + ")")
                shown = tuples[:25]
                more = " \u2026 +%d more" % (len(tuples) - 25) if len(tuples) > 25 else ""
                return "%s IN (%s%s)" % (lhs, ", ".join(shown), more)
            if "Table" in i:
                return "%s IN %s" % (lhs, self.val(i["Table"]))
            return "%s IN (\u2026)" % lhs
        for op, word in (("Contains", "CONTAINS"), ("StartsWith", "STARTS WITH"), ("EndsWith", "ENDS WITH")):
            if op in c:
                return "%s %s %s" % (self.val(c[op].get("Left")), word, self.val(c[op].get("Right")))
        if "Between" in c:
            b = c["Between"]
            return "%s BETWEEN %s AND %s" % (self.val(b.get("Expression")), self.val(b.get("LowerBound")), self.val(b.get("UpperBound")))
        if "Exists" in c:
            return "EXISTS(%s)" % self.val(c["Exists"].get("Expression"))
        return self.val(c)

    def subquery_text(self, q):
        inner = QX(q.get("From"))
        top = q.get("Top")
        sel = ", ".join(inner.val(s) for s in q.get("Select", []))
        order = ", ".join("%s %s" % (inner.val(o.get("Expression")), "DESC" if o.get("Direction") == 2 else "ASC")
                          for o in q.get("OrderBy", []))
        txt = "TOP %s %s" % (top, sel) if top else "(%s)" % sel
        return txt + (" BY " + order if order else "")


def filter_condition_text(filt):
    if not isinstance(filt, dict) or not filt.get("Where"):
        return ""
    qx = QX(filt.get("From"))
    return " AND ".join(qx.cond(w.get("Condition", {})) for w in filt.get("Where", []))


def obj_prop(objects, obj, prop):
    """Return raw expr dict of objects[obj][*].properties[prop] (first hit)."""
    if not isinstance(objects, dict):
        return None
    for entry in objects.get(obj, []) or []:
        p = (entry or {}).get("properties", {})
        if prop in p:
            return p[prop]
    return None


def literal_of(v):
    if isinstance(v, dict):
        e = v.get("expr", v)
        if isinstance(e, dict) and "Literal" in e:
            val = str(e["Literal"].get("Value"))
            if len(val) >= 2 and val[0] == "'" and val[-1] == "'":
                return val[1:-1].replace("''", "'")
            return clean_literal(val)
    return None


def bound_field_of(v):
    """If a formatting property is bound to a measure/field, return its text."""
    if isinstance(v, dict):
        e = v.get("expr", v)
        if isinstance(e, dict) and any(k in e for k in ("Measure", "Column", "Aggregation")):
            return QX().val(e)
    return None


HOWCREATED = {0: "Auto", 1: "User", 5: "Drillthrough", "Auto": "Auto", "User": "User", "Drillthrough": "Drillthrough",
              "Include": "Include", "Exclude": "Exclude", "Drill": "Drill"}
FILTER_TYPE = {"Categorical": "Basic", "Advanced": "Advanced", "TopN": "Top N", "RelativeDate": "Relative date",
               "RelativeTime": "Relative time", "Include": "Include (from visual)", "Exclude": "Exclude (from visual)",
               "Passthrough": "Passthrough", "Tuple": "Tuple", "VisualTopN": "Visual Top N"}


def parse_filter_list(flist, level, page=None, visual=None):
    out = []
    for f in flist or []:
        if not isinstance(f, dict):
            continue
        target = f.get("expression") or f.get("field") or {}
        fi = QX().info(target)
        cond = filter_condition_text(f.get("filter"))
        how = HOWCREATED.get(f.get("howCreated"), str(f.get("howCreated", "")))
        objs = f.get("objects", {})
        inverted = literal_of(obj_prop(objs, "general", "isInvertedSelectionMode")) == "true"
        single = literal_of(obj_prop(objs, "general", "requireSingleSelect")) == "true"
        lvl = "Drillthrough" if how == "Drillthrough" else level
        out.append({"level": lvl, "page": page, "visual": visual, "name": f.get("name"), "field": fi.get("text"),
                    "entity": fi.get("entity"), "prop": fi.get("prop"), "kind": fi.get("kind"),
                    "type": FILTER_TYPE.get(f.get("type"), f.get("type") or ""), "condition": cond,
                    "howCreated": how, "hidden": bool(f.get("isHiddenInViewMode")),
                    "locked": bool(f.get("isLockedInViewMode")), "inverted": inverted, "singleSelect": single,
                    "fi": fi})
    return out


def textbox_text(objects):
    paras = obj_prop(objects, "general", "paragraphs")
    if isinstance(paras, list):
        txt = []
        for p in paras:
            for r in (p or {}).get("textRuns", []):
                txt.append(str(r.get("value", "")))
        return short(" ".join(txt), 120)
    return None


def visual_title(objects, vcobjects, vtype):
    t = obj_prop(vcobjects, "title", "text")
    dyn = bound_field_of(t)
    if dyn:
        return "\u0192 " + dyn, True
    lit = literal_of(t)
    if lit:
        return lit, False
    if vtype == "textbox":
        tb = textbox_text(objects)
        if tb:
            return "Text: " + tb, False
    return None, False


def page_type_of(objects, binding, explicit_type=None):
    pit = (literal_of(obj_prop(objects, "pageInformation", "pageInformationType")) or "").lower()
    ps = (literal_of(obj_prop(objects, "pageSize", "type")) or "").lower()
    et = str(explicit_type or "").lower()
    bt = str(binding.get("type")).lower() if isinstance(binding, dict) else ""
    if "tooltip" in (pit, ps, et, bt):
        return "Tooltip"
    if "drillthrough" in (et, bt):
        return "Drillthrough"
    return "Standard"


def binding_fields(binding):
    if not isinstance(binding, dict):
        return []
    return [QX().info(p.get("fieldExpr", {})).get("text") for p in binding.get("parameters", []) if p.get("fieldExpr")]


def new_visual(**kw):
    v = {"name": None, "page": None, "type": "", "title": None, "dynamic_title": False, "x": 0, "y": 0, "z": 0,
         "w": 0, "h": 0, "hidden": False, "parent": None, "is_group": False, "fields": [], "filters": [],
         "objects": {}, "vcobjects": {}, "sync": None, "link": None, "slicer_state": ""}
    v.update(kw)
    return v


def visual_link(vcobjects):
    vl = (vcobjects or {}).get("visualLink")
    if not vl:
        return None
    props = {}
    for e in vl:
        props.update((e or {}).get("properties", {}))
    if literal_of(props.get("show")) == "false":
        return None
    typ = literal_of(props.get("type"))
    target = literal_of(props.get("bookmark")) or literal_of(props.get("navigationSection")) or \
        literal_of(props.get("drillthroughSection")) or literal_of(props.get("webUrl")) or \
        bound_field_of(props.get("webUrl")) or bound_field_of(props.get("navigationSection"))
    return {"type": typ, "target": target} if typ else None


def slicer_state(objects):
    f = obj_prop(objects, "general", "filter")
    if isinstance(f, dict) and "filter" in f:
        return filter_condition_text(f["filter"])
    return ""


def parse_bookmark_list(items, lookup, group=None, out=None):
    out = [] if out is None else out
    for b in items or []:
        if not isinstance(b, dict):
            continue
        if "children" in b:
            kids = [lookup(c) if isinstance(c, str) else c for c in b["children"]]
            parse_bookmark_list([k for k in kids if k], lookup, b.get("displayName") or b.get("name"), out)
            continue
        if "explorationState" not in b and lookup:
            full = lookup(b.get("name"))
            if full:
                b = full
        es = b.get("explorationState", {}) or {}
        opts = b.get("options", {}) or {}
        hidden = 0
        for sec in (es.get("sections") or {}).values():
            for vc in (sec.get("visualContainers") or {}).values():
                if ((vc.get("singleVisual") or {}).get("display") or {}).get("mode") == "hidden":
                    hidden += 1
            for g in (sec.get("visualContainerGroups") or {}).values():
                if g.get("isHidden"):
                    hidden += 1
        nfilt = len(((es.get("filters") or {}).get("byExpr")) or [])
        captures = []
        if not opts.get("suppressData"):
            captures.append("Data")
        if not opts.get("suppressDisplay"):
            captures.append("Display")
        if not opts.get("suppressActiveSection"):
            captures.append("Current page")
        out.append({"name": b.get("name"), "displayName": b.get("displayName") or b.get("name"), "group": group,
                    "page": es.get("activeSection"), "captures": ", ".join(captures) or "(nothing)",
                    "selected": len(opts.get("targetVisualNames") or []), "hidden_visuals": hidden,
                    "filters": nfilt})
    return out


def parse_model_extensions(exts):
    out = []
    for ext in exts or []:
        for ent in (ext or {}).get("entities", []) or []:
            for m in ent.get("measures", []) or []:
                out.append({"table": ent.get("name") or ent.get("extends"), "name": m.get("name"),
                            "expression": as_text(m.get("expression")), "formatString": m.get("formatString") or
                            ((m.get("formatInformation") or {}).get("formatString") if isinstance(m.get("formatInformation"), dict) else None),
                            "displayFolder": m.get("displayFolder"), "description": m.get("description")})
    return out


def report_from_layout(L, fmt="Legacy JSON (Report/Layout)"):
    cfg = jload(L.get("config"), {}) or {}
    rep = {"format": fmt, "filters": parse_filter_list(jload(L.get("filters"), []), "Report"), "pages": [],
           "bookmarks": parse_bookmark_list(cfg.get("bookmarks", []), None),
           "report_measures": parse_model_extensions(cfg.get("modelExtensions")),
           "custom_visuals": list(L.get("publicCustomVisuals") or []),
           "theme": ((cfg.get("themeCollection") or {}).get("baseTheme") or {}).get("name")}
    pods = {}
    for pod in L.get("pods", []) or []:
        params = jload(pod.get("parameters"), []) or []
        pods[pod.get("boundSection")] = {"type": "Drillthrough" if pod.get("type") == 1 else "Default", "parameters": params}
    for s in sorted(L.get("sections", []), key=lambda x: x.get("ordinal", 0)):
        scfg = jload(s.get("config"), {}) or {}
        pname = s.get("name")
        pod = pods.get(pname)
        sec_filters = jload(s.get("filters"), []) or []
        drill_bound = {f.get("name") for f in sec_filters if isinstance(f, dict) and f.get("howCreated") == 5}
        if pod and not any(pp.get("boundFilter") in drill_bound for pp in pod.get("parameters", []) if isinstance(pp, dict)):
            pod = None   # pods are only a drillthrough marker when bound to a drillthrough-created filter
        binding = scfg.get("pageBinding") or s.get("pageBinding") or pod
        page = {"name": pname, "displayName": s.get("displayName"), "ordinal": s.get("ordinal", 0),
                "width": s.get("width"), "height": s.get("height"), "hidden": scfg.get("visibility") == 1,
                "type": page_type_of(scfg.get("objects"), binding), "drill_fields": binding_fields(binding),
                "filters": parse_filter_list(jload(s.get("filters"), []), "Page", s.get("displayName")),
                "interactions": [{"source": r.get("source"), "target": r.get("target"),
                                  "type": {1: "Filter", 2: "Highlight", 3: "None"}.get(r.get("type"), str(r.get("type")))}
                                 for r in scfg.get("relationships", []) or []],
                "visuals": []}
        if page["type"] == "Standard" and any(f["level"] == "Drillthrough" for f in page["filters"]):
            page["type"] = "Drillthrough"
        for vc in s.get("visualContainers", []):
            vcfg = jload(vc.get("config"), {}) or {}
            pos = ((vcfg.get("layouts") or [{}])[0] or {}).get("position") or {}
            base = dict(name=vcfg.get("name"), page=s.get("displayName"),
                        x=pos.get("x", vc.get("x", 0)) or 0, y=pos.get("y", vc.get("y", 0)) or 0,
                        z=pos.get("z", vc.get("z", 0)) or 0, w=pos.get("width", vc.get("width", 0)) or 0,
                        h=pos.get("height", vc.get("height", 0)) or 0, parent=vcfg.get("parentGroupName"))
            if "singleVisualGroup" in vcfg:
                g = vcfg["singleVisualGroup"]
                page["visuals"].append(new_visual(type="group", title=g.get("displayName"), is_group=True,
                                                  hidden=bool(g.get("isHidden")), **base))
                continue
            sv = vcfg.get("singleVisual", {}) or {}
            vtype = sv.get("visualType", "unknown")
            objects, vco = sv.get("objects", {}) or {}, sv.get("vcObjects", {}) or {}
            title, dyn = visual_title(objects, vco, vtype)
            fields = []
            pq = sv.get("prototypeQuery") or {}
            qx = QX(pq.get("From"))
            sel = {it.get("Name"): it for it in pq.get("Select", []) or []}
            col_props = sv.get("columnProperties", {}) or {}
            used = set()
            for role, projs in (sv.get("projections") or {}).items():
                for p in projs or []:
                    item = sel.get(p.get("queryRef"))
                    fi = qx.info(item) if item else {"kind": "?", "text": p.get("queryRef")}
                    fi["role"] = role
                    fi["display"] = (col_props.get(p.get("queryRef")) or {}).get("displayName")
                    fields.append(fi)
                    used.add(p.get("queryRef"))
            for name, item in sel.items():
                if name not in used and not sv.get("projections"):
                    fi = qx.info(item)
                    fi["role"] = "-"
                    fields.append(fi)
            page["visuals"].append(new_visual(
                type=vtype, title=title, dynamic_title=dyn,
                hidden=((sv.get("display") or {}).get("mode") == "hidden"),
                fields=fields, objects=objects, vcobjects=vco, sync=sv.get("syncGroup"), link=visual_link(vco),
                filters=parse_filter_list(jload(vc.get("filters"), []), "Visual", s.get("displayName"), title or vname(vtype)),
                slicer_state=slicer_state(objects), **base))
        rep["pages"].append(page)
    return rep


def report_from_pbir(c, prefix):
    """PBIR (enhanced report format): <prefix>/report.json, pages/<p>/page.json, visuals/<v>/visual.json."""
    rj = c.json(prefix + "report.json", {}) or {}
    rep = {"format": "PBIR (enhanced report format)",
           "filters": parse_filter_list((rj.get("filterConfig") or {}).get("filters"), "Report"),
           "pages": [], "bookmarks": [], "report_measures": [],
           "custom_visuals": list(rj.get("publicCustomVisuals") or []),
           "theme": ((rj.get("themeCollection") or {}).get("baseTheme") or {}).get("name")}
    ext = c.json(prefix + "reportExtensions.json")
    if ext:
        rep["report_measures"] = parse_model_extensions([ext] if isinstance(ext, dict) else ext)
    order = ((c.json(prefix + "pages/pages.json", {}) or {}).get("pageOrder")) or []
    page_dirs = sorted({n[len(prefix + "pages/"):].split("/")[0] for n in c.names()
                        if n.startswith(prefix + "pages/") and n.endswith("/page.json")},
                       key=lambda p: order.index(p) if p in order else 9999)
    for i, pd in enumerate(page_dirs):
        pj = c.json("%spages/%s/page.json" % (prefix, pd), {}) or {}
        disp = pj.get("displayName") or pd
        binding = pj.get("pageBinding")
        page = {"name": pj.get("name", pd), "displayName": disp, "ordinal": i, "width": pj.get("width"),
                "height": pj.get("height"), "hidden": pj.get("visibility") == "HiddenInViewMode",
                "type": page_type_of(pj.get("objects"), binding, pj.get("type")), "drill_fields": binding_fields(binding),
                "filters": parse_filter_list((pj.get("filterConfig") or {}).get("filters"), "Page", disp),
                "interactions": [{"source": r.get("source"), "target": r.get("target"), "type": r.get("type")}
                                 for r in pj.get("visualInteractions", []) or []],
                "visuals": []}
        if page["type"] == "Standard" and any(f["level"] == "Drillthrough" for f in page["filters"]):
            page["type"] = "Drillthrough"
        vprefix = "%spages/%s/visuals/" % (prefix, pd)
        for vn in sorted({n[len(vprefix):].split("/")[0] for n in c.names() if n.startswith(vprefix) and n.endswith("/visual.json")}):
            vj = c.json(vprefix + vn + "/visual.json", {}) or {}
            pos = vj.get("position", {}) or {}
            base = dict(name=vj.get("name", vn), page=disp, x=pos.get("x", 0), y=pos.get("y", 0), z=pos.get("z", 0),
                        w=pos.get("width", 0), h=pos.get("height", 0), parent=vj.get("parentGroupName"),
                        hidden=bool(vj.get("isHidden")))
            if "visualGroup" in vj:
                page["visuals"].append(new_visual(type="group", title=vj["visualGroup"].get("displayName"), is_group=True, **base))
                continue
            v = vj.get("visual", {}) or {}
            vtype = v.get("visualType", "unknown")
            objects, vco = v.get("objects", {}) or {}, v.get("visualContainerObjects", {}) or {}
            title, dyn = visual_title(objects, vco, vtype)
            fields = []
            for role, rv in ((v.get("query") or {}).get("queryState") or {}).items():
                for p in (rv or {}).get("projections", []) or []:
                    fi = QX().info(p.get("field", {}))
                    fi["role"] = role
                    fi["display"] = p.get("displayName")
                    fields.append(fi)
            page["visuals"].append(new_visual(
                type=vtype, title=title, dynamic_title=dyn, fields=fields, objects=objects, vcobjects=vco,
                sync=v.get("syncGroup"), link=visual_link(vco), slicer_state=slicer_state(objects),
                filters=parse_filter_list((vj.get("filterConfig") or {}).get("filters"), "Visual", disp, title or vname(vtype)),
                **base))
        rep["pages"].append(page)
    # bookmarks
    bdir = prefix + "bookmarks/"
    files = {}
    for n in c.names():
        if n.startswith(bdir) and n.endswith(".bookmark.json"):
            bj = c.json(n, {}) or {}
            files[bj.get("name") or os.path.basename(n)[:-len(".bookmark.json")]] = bj
    meta = c.json(bdir + "bookmarks.json", {}) or {}
    items = meta.get("items") or [{"name": k} for k in files]
    rep["bookmarks"] = parse_bookmark_list(items, lambda name: files.get(name))
    return rep


# =============================================================================
# 5. Input detection  ->  (model, report, meta)
# =============================================================================


def load_input(path, notes):
    meta = {"file": os.path.abspath(path), "file_name": os.path.basename(path.rstrip("/\\")),
            "input_type": "", "model_source": "Not available", "report_source": "Not available",
            "connection": None, "stats": {}}
    model = report = None
    mashup = OrderedDict()
    ext = os.path.splitext(path)[1].lower()

    if os.path.isfile(path) and ext in (".pbix", ".pbit"):
        if not zipfile.is_zipfile(path):
            raise RuntimeError("File is not a readable zip package. It may be protected by a sensitivity label "
                               "(encrypted). Remove protection / export as .pbit and retry.")
        c = Container(path)
        meta["input_type"] = "Power BI template (.pbit)" if ext == ".pbit" else "Power BI report (.pbix)"
        # report
        if c.exists("Report/Layout"):
            report = report_from_layout(c.json("Report/Layout", {}) or {})
            meta["report_source"] = "Report/Layout (legacy JSON)"
        elif any(n.startswith("Report/definition/") for n in c.names()):
            report = report_from_pbir(c, "Report/definition/")
            meta["report_source"] = "Report/definition (PBIR)"
        # model
        if c.exists("DataModelSchema"):
            model = normalise_bim(c.json("DataModelSchema", {}) or {})
            meta["model_source"] = "DataModelSchema (full TOM JSON)"
        elif c.exists("DataModel"):
            model, meta["stats"] = model_from_pbix(path, notes)
            if model:
                meta["model_source"] = "DataModel (decoded with pbixray)"
        if c.exists("DataMashup"):
            mashup = parse_datamashup(c.read("DataMashup"))
        if c.exists("Connections"):
            con = c.json("Connections", {}) or {}
            for cn in con.get("Connections", []) or []:
                meta["connection"] = {"type": cn.get("ConnectionType"), "name": cn.get("Name"),
                                      "string": mask_secrets(cn.get("ConnectionString", "")),
                                      "dataset": cn.get("PbiModelDatabaseName") or cn.get("PbiServiceModelId")}
            if con.get("RemoteArtifacts"):
                meta["connection"] = meta["connection"] or {}
                meta["connection"]["remote"] = con.get("RemoteArtifacts")
        if model is None and meta.get("connection") and not c.exists("DataModel"):
            notes.append("This is a thin report (live connection to a published semantic model). "
                         "Only report-level content is documented; run the tool on the dataset's .pbix/.pbip for the model.")
        return model, report, mashup, meta

    if os.path.isfile(path) and ext == ".bim":
        meta["input_type"] = "Tabular model (.bim)"
        model = normalise_bim(jload(open(path, "rb").read(), {}) or {})
        meta["model_source"] = "model.bim"
        return model, None, mashup, meta

    # PBIP: .pbip file, project folder, *.Report or *.SemanticModel folder
    root = os.path.dirname(os.path.abspath(path)) if os.path.isfile(path) else os.path.abspath(path)
    meta["input_type"] = "Power BI project (.pbip)"
    stem = os.path.splitext(os.path.basename(path))[0] if os.path.isfile(path) else None
    report_dir = model_dir = None
    base = os.path.basename(root)
    if base.endswith(".Report"):
        report_dir, root = root, os.path.dirname(root)
    elif base.endswith(".SemanticModel") or base.endswith(".Dataset"):
        model_dir, root = root, os.path.dirname(root)
        report_dir = False   # model only
    subdirs = [d for d in os.listdir(root) if os.path.isdir(os.path.join(root, d))]
    if report_dir is None:
        cands = [d for d in subdirs if d.endswith(".Report")]
        if stem and stem + ".Report" in cands:
            cands = [stem + ".Report"]
        report_dir = os.path.join(root, cands[0]) if cands else None
    if report_dir and not model_dir:
        pbir = jload(open(os.path.join(report_dir, "definition.pbir"), "rb").read(), {}) if os.path.exists(os.path.join(report_dir, "definition.pbir")) else {}
        ref = (pbir or {}).get("datasetReference", {}) or {}
        if (ref.get("byPath") or {}).get("path"):
            cand = os.path.normpath(os.path.join(report_dir, ref["byPath"]["path"]))
            if os.path.isdir(cand):
                model_dir = cand
        elif ref.get("byConnection"):
            meta["connection"] = {"type": "byConnection", "string": mask_secrets(str(ref["byConnection"].get("connectionString", "")))}
    if not model_dir:
        cands = [d for d in subdirs if d.endswith(".SemanticModel") or d.endswith(".Dataset")]
        if stem and stem + ".SemanticModel" in cands:
            cands = [stem + ".SemanticModel"]
        model_dir = os.path.join(root, cands[0]) if cands else None
    if report_dir:
        rc = Container(report_dir)
        if rc.exists("report.json"):
            report = report_from_layout(rc.json("report.json", {}) or {}, "Legacy JSON (report.json)")
            meta["report_source"] = os.path.basename(report_dir) + "/report.json"
        elif any(n.startswith("definition/") for n in rc.names()):
            report = report_from_pbir(rc, "definition/")
            meta["report_source"] = os.path.basename(report_dir) + "/definition (PBIR)"
    if model_dir:
        mc = Container(model_dir)
        if mc.exists("model.bim"):
            model = normalise_bim(mc.json("model.bim", {}) or {})
            meta["model_source"] = os.path.basename(model_dir) + "/model.bim"
        elif any(n.startswith("definition/") and n.endswith(".tmdl") for n in mc.names()):
            model = model_from_tmdl(mc, "definition/")
            meta["model_source"] = os.path.basename(model_dir) + "/definition (TMDL)"
    if model is None and report is None:
        raise RuntimeError("Could not find a Power BI report or semantic model at: %s" % path)
    return model, report, mashup, meta


# =============================================================================
# 6. DAX analysis
# =============================================================================

ITERATORS = {"SUMX", "AVERAGEX", "MINX", "MAXX", "COUNTX", "COUNTAX", "PRODUCTX", "CONCATENATEX", "RANKX",
             "FILTER", "ADDCOLUMNS", "SUMMARIZE", "SUMMARIZECOLUMNS", "GENERATE", "GENERATEALL", "TOPN",
             "CROSSJOIN", "UNION", "EXCEPT", "INTERSECT", "NATURALINNERJOIN", "NATURALLEFTOUTERJOIN", "GROUPBY",
             "SELECTCOLUMNS", "MEDIANX", "PERCENTILEX.INC", "PERCENTILEX.EXC", "STDEVX.P", "STDEVX.S",
             "VARX.P", "VARX.S", "GEOMEANX", "WINDOW", "OFFSET", "INDEX", "RANK", "ROWNUMBER"}
TIME_INTEL = {"TOTALYTD", "TOTALQTD", "TOTALMTD", "DATESYTD", "DATESQTD", "DATESMTD", "SAMEPERIODLASTYEAR",
              "DATEADD", "PARALLELPERIOD", "PREVIOUSYEAR", "PREVIOUSQUARTER", "PREVIOUSMONTH", "PREVIOUSDAY",
              "NEXTYEAR", "NEXTQUARTER", "NEXTMONTH", "NEXTDAY", "DATESBETWEEN", "DATESINPERIOD",
              "OPENINGBALANCEYEAR", "OPENINGBALANCEQUARTER", "OPENINGBALANCEMONTH", "CLOSINGBALANCEYEAR",
              "CLOSINGBALANCEQUARTER", "CLOSINGBALANCEMONTH", "FIRSTDATE", "LASTDATE", "STARTOFYEAR",
              "STARTOFQUARTER", "STARTOFMONTH", "ENDOFYEAR", "ENDOFQUARTER", "ENDOFMONTH", "TOTALWTD", "DATESWTD"}
FILTER_MOD = {"ALL", "ALLEXCEPT", "ALLSELECTED", "ALLNOBLANKROW", "REMOVEFILTERS", "KEEPFILTERS", "ALLCROSSFILTERED"}
VIRTUAL_REL = {"USERELATIONSHIP", "CROSSFILTER", "TREATAS"}
DYNAMIC = {"SELECTEDVALUE", "ISFILTERED", "ISCROSSFILTERED", "HASONEVALUE", "HASONEFILTER", "ISINSCOPE",
           "VALUES", "SELECTEDMEASURE", "SELECTEDMEASURENAME", "SELECTEDMEASUREFORMATSTRING"}
JOIN_FUNCS = {"RELATED", "RELATEDTABLE", "LOOKUPVALUE", "NATURALINNERJOIN", "NATURALLEFTOUTERJOIN", "TREATAS",
              "USERELATIONSHIP", "CROSSFILTER", "GENERATE", "CROSSJOIN"}


def dax_clean(expr):
    """Remove comments and string literals (keeps length roughly). Returns (clean, strings)."""
    out, strings, i, n = [], [], 0, len(expr)
    while i < n:
        ch = expr[i]
        if ch == '"':
            j = i + 1
            buf = []
            while j < n:
                if expr[j] == '"':
                    if j + 1 < n and expr[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(expr[j])
                j += 1
            strings.append("".join(buf))
            out.append('""')
            i = j + 1
        elif expr.startswith("//", i) or expr.startswith("--", i):
            j = expr.find("\n", i)
            i = n if j < 0 else j
        elif expr.startswith("/*", i):
            j = expr.find("*/", i + 2)
            i = n if j < 0 else j + 2
        else:
            out.append(ch)
            i += 1
    return "".join(out), strings


REF_RE = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_\.]*))?\s*\[([^\]]+)\]")


def dax_analyze(expr, measure_names, table_cols, own_table=None, is_measure=True):
    """Return dict with functions, refs and a complexity score for one DAX expression."""
    expr = expr or ""
    clean, strings = dax_clean(expr)
    funcs = Counter(f.upper() for f in re.findall(r"\b([A-Za-z][A-Za-z0-9\.]*)\s*\(", clean))
    funcs.pop("VAR", None)
    col_refs, meas_refs = set(), set()
    for m in REF_RE.finditer(clean):
        tbl = (m.group(1) or "").replace("''", "'") or m.group(2)
        name = m.group(3).replace("]]", "]")
        if tbl and tbl.upper() not in ("VAR", "RETURN", "IN", "AND", "OR", "NOT"):
            col_refs.add((tbl, name))
        elif name in measure_names and (is_measure or name not in table_cols.get(own_table, set())):
            meas_refs.add(name)
        else:
            if own_table and name in table_cols.get(own_table, set()):
                col_refs.add((own_table, name))
            else:
                owners = [t for t, cs in table_cols.items() if name in cs]
                col_refs.add((owners[0] if len(owners) == 1 else "?", name))
    nvars = len(re.findall(r"(?i)\bVAR\b", clean))
    depth = cur = 0
    for ch in clean:
        if ch == "(":
            cur += 1
            depth = max(depth, cur)
        elif ch == ")":
            cur -= 1
    lines = len([l for l in expr.splitlines() if l.strip()]) or 1
    cnt = lambda S: sum(v for k, v in funcs.items() if k in S)
    score = 1.0 + 0.25 * len(funcs)
    score += 1.0 * (funcs.get("CALCULATE", 0) + funcs.get("CALCULATETABLE", 0))
    score += 1.0 * cnt(ITERATORS) + 0.75 * cnt(TIME_INTEL) + 0.75 * cnt(FILTER_MOD) + 1.5 * cnt(VIRTUAL_REL)
    score += 0.3 * nvars + 0.5 * max(0, depth - 3) + 0.5 * len(meas_refs) + lines / 15.0
    lvl, label = level_from_score(score)
    tags = []
    if cnt(TIME_INTEL):
        tags.append("Time intelligence")
    if cnt(VIRTUAL_REL):
        tags.append("Virtual relationship (" + ", ".join(sorted(k for k in funcs if k in VIRTUAL_REL)) + ")")
    if funcs.get("CALCULATE") or funcs.get("CALCULATETABLE"):
        tags.append("Filter-context change (CALCULATE)")
    if cnt(ITERATORS):
        tags.append("Iterator / table function")
    if any(k in funcs for k in ("SELECTEDVALUE", "ISFILTERED", "HASONEVALUE", "ISINSCOPE", "ISCROSSFILTERED")):
        tags.append("Selection-driven (slicer/scope aware)")
    if "SELECTEDMEASURE" in funcs or "SELECTEDMEASURENAME" in funcs:
        tags.append("Calculation-group logic")
    if "SWITCH" in funcs and re.search(r"(?i)SWITCH\s*\(\s*TRUE\s*\(\s*\)", clean):
        tags.append("SWITCH(TRUE()) branching")
    if any(re.fullmatch(r"#?[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?", s.strip()) for s in strings if s.strip().startswith("#")):
        tags.append("Returns colour codes (conditional-format measure)")
    if "FORMAT" in funcs:
        tags.append("Text formatting (FORMAT)")
    if "RANKX" in funcs or "TOPN" in funcs or "RANK" in funcs:
        tags.append("Ranking / Top N")
    if any(k in funcs for k in ("USERPRINCIPALNAME", "USERNAME", "USEROBJECTID", "CUSTOMDATA")):
        tags.append("User-aware (security)")
    if "IFERROR" in funcs or "ISERROR" in funcs:
        tags.append("Error trapping (IFERROR/ISERROR)")
    if any(k in funcs for k in ("WINDOW", "OFFSET", "INDEX")):
        tags.append("Window functions")
    if "LOOKUPVALUE" in funcs:
        tags.append("LOOKUPVALUE (join in DAX)")
    if "GENERATESERIES" in funcs:
        tags.append("What-if parameter (GENERATESERIES)")
    if "NAMEOF" in funcs:
        tags.append("Field parameter (NAMEOF)")
    perf = []
    if re.search(r"(?i)\bFILTER\s*\(\s*ALL\s*\(\s*'?[^,\[\)]+'?\s*\)", clean):
        perf.append("FILTER(ALL(<table>)) iterates whole table - filter a column instead")
    if "IFERROR" in funcs or "ISERROR" in funcs:
        perf.append("IFERROR/ISERROR are slow - use DIVIDE / defensive logic")
    if re.search(r"(?i)\bSUMX\s*\(\s*FILTER\s*\(", clean):
        perf.append("SUMX(FILTER(...)) - consider CALCULATE with column filters")
    if re.search(r"(?i)\bCOUNTROWS\s*\(\s*VALUES|\bCOUNTROWS\s*\(\s*DISTINCT", clean):
        perf.append("COUNTROWS(VALUES/DISTINCT) - DISTINCTCOUNT is simpler")
    return {"functions": funcs, "col_refs": col_refs, "meas_refs": meas_refs, "vars": nvars, "depth": depth,
            "lines": lines, "score": round(score, 1), "level": lvl, "label": label, "tags": tags, "perf": perf}


# =============================================================================
# 7. Power Query (M) analysis
# =============================================================================

M_CONNECTORS = OrderedDict([
    ("Sql.Database", "SQL Server / Azure SQL"), ("Sql.Databases", "SQL Server / Azure SQL"),
    ("Oracle.Database", "Oracle"), ("PostgreSQL.Database", "PostgreSQL"), ("MySQL.Database", "MySQL"),
    ("Teradata.Database", "Teradata"), ("DB2.Database", "IBM Db2"), ("SapHana.Database", "SAP HANA"),
    ("SapBusinessWarehouse.Cubes", "SAP BW"), ("Snowflake.Databases", "Snowflake"),
    ("GoogleBigQuery.Database", "Google BigQuery"), ("AmazonRedshift.Database", "Amazon Redshift"),
    ("Databricks.Catalogs", "Databricks"), ("Databricks.Query", "Databricks"),
    ("DatabricksMultiCloud.Catalogs", "Databricks"), ("AzureDataExplorer.Contents", "Azure Data Explorer"),
    ("AnalysisServices.Database", "Analysis Services"), ("AnalysisServices.Databases", "Analysis Services"),
    ("PowerBI.Dataflows", "Power BI Dataflow"), ("PowerPlatform.Dataflows", "Power Platform Dataflow"),
    ("Lakehouse.Contents", "Fabric Lakehouse"), ("Fabric.Warehouse", "Fabric Warehouse"),
    ("Excel.Workbook", "Excel workbook"), ("Csv.Document", "CSV / Text"), ("Json.Document", "JSON"),
    ("Xml.Tables", "XML"), ("Xml.Document", "XML"), ("Folder.Files", "Folder"), ("Folder.Contents", "Folder"),
    ("SharePoint.Files", "SharePoint folder"), ("SharePoint.Contents", "SharePoint folder"),
    ("SharePoint.Tables", "SharePoint list"), ("Web.Contents", "Web / API"), ("Web.Page", "Web page"),
    ("Web.BrowserContents", "Web page"), ("OData.Feed", "OData"), ("Odbc.DataSource", "ODBC"),
    ("Odbc.Query", "ODBC (native query)"), ("OleDb.DataSource", "OLE DB"), ("OleDb.Query", "OLE DB (native query)"),
    ("AzureStorage.Blobs", "Azure Blob Storage"), ("AzureStorage.DataLake", "Azure Data Lake Gen2"),
    ("AzureStorage.Tables", "Azure Table Storage"), ("Access.Database", "MS Access"),
    ("Salesforce.Data", "Salesforce"), ("Salesforce.Reports", "Salesforce"),
    ("CommonDataService.Database", "Dataverse"), ("Cds.Entities", "Dataverse"), ("Dataverse.Contents", "Dataverse"),
    ("Dynamics365BusinessCentral.ApiContentsWithOptions", "Business Central"),
    ("Exchange.Contents", "Exchange"), ("ActiveDirectory.Domains", "Active Directory"),
    ("Spark.Tables", "Spark"), ("Impala.Database", "Impala"), ("Hdfs.Files", "HDFS"),
    ("Essbase.Cubes", "Oracle Essbase"), ("Pdf.Tables", "PDF"), ("Python.Execute", "Python script"),
    ("R.Execute", "R script"), ("Table.FromRows", "Entered data (manual table)"),
])
DB_CONNECTORS = {"Sql.Database", "Oracle.Database", "PostgreSQL.Database", "MySQL.Database", "Teradata.Database",
                 "DB2.Database", "SapHana.Database", "AnalysisServices.Database", "AmazonRedshift.Database",
                 "Snowflake.Databases", "GoogleBigQuery.Database"}
M_FLAGS = OrderedDict([
    ("Table.NestedJoin", "Merge (join)"), ("Table.Join", "Merge (join)"), ("Table.FuzzyNestedJoin", "Fuzzy merge"),
    ("Table.Combine", "Append (union)"), ("Table.Group", "Group by"), ("Table.Pivot", "Pivot"),
    ("Table.Unpivot", "Unpivot"), ("Table.UnpivotOtherColumns", "Unpivot"), ("Table.AddColumn", "Custom column"),
    ("Table.SelectRows", "Row filter"), ("Table.Distinct", "Remove duplicates"), ("Table.ReplaceValue", "Replace values"),
    ("Table.Buffer", "Table.Buffer"), ("Table.TransformColumnTypes", "Type change"), ("Table.ExpandTableColumn", "Expand"),
    ("Table.Sort", "Sort"), ("Table.FillDown", "Fill down"), ("Table.SplitColumn", "Split column"),
    ("Value.NativeQuery", "Native query"), ("List.Generate", "List.Generate (loop)"), ("List.Accumulate", "List.Accumulate (loop)"),
])


def m_args(text, open_idx):
    """Split top-level arguments of a call starting at text[open_idx] == '('."""
    args, depth, cur, i, n = [], 0, [], open_idx, len(text)
    while i < n:
        ch = text[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            cur.append(text[i:j + 1])
            i = j + 1
            continue
        if ch in "([{":
            depth += 1
            if depth == 1:
                i += 1
                continue
        elif ch in ")]}":
            depth -= 1
            if depth == 0:
                args.append("".join(cur).strip())
                return args
        elif ch == "," and depth == 1:
            args.append("".join(cur).strip())
            cur = []
            i += 1
            continue
        cur.append(ch)
        i += 1
    args.append("".join(cur).strip())
    return args


def m_unquote(s):
    s = s.strip()
    if s.startswith('#"') and s.endswith('"'):
        return s[2:-1].replace('""', '"')
    if s.startswith('"') and s.endswith('"'):
        return s[1:-1].replace('""', '"')
    return s


def m_literal(arg, params):
    arg = (arg or "").strip()
    if not arg:
        return ""
    if arg.startswith('"'):
        return m_unquote(arg)
    m = re.search(r'"((?:[^"]|"")*)"', arg)
    if m and "(" in arg:
        return m.group(1).replace('""', '"')
    name = m_unquote(arg)
    if name in params:
        return "%s  (parameter %s)" % (params[name], name)
    return name


def m_clean(expr):
    out, i, n = [], 0, len(expr)
    while i < n:
        ch = expr[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if expr[j] == '"':
                    if j + 1 < n and expr[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(expr[i:j + 1])
            i = j + 1
        elif expr.startswith("//", i):
            j = expr.find("\n", i)
            i = n if j < 0 else j
        elif expr.startswith("/*", i):
            j = expr.find("*/", i + 2)
            i = n if j < 0 else j + 2
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def m_param_value(expr):
    m = re.match(r'(?s)\s*("(?:[^"]|"")*"|[-\d\.]+|true|false|#date\([^)]*\)|#datetime\([^)]*\))\s+meta\s*\[(.*?)\]', expr or "")
    if m and re.search(r"(?i)IsParameterQuery\s*=\s*true", m.group(2)):
        return m_unquote(m.group(1))
    return None


def m_split_top(text, sep="&"):
    """Split an M expression on a top-level operator (outside strings/brackets)."""
    parts, cur, depth, i, n = [], [], 0, 0, len(text)
    while i < n:
        ch = text[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            cur.append(text[i:j + 1])
            i = j + 1
            continue
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        elif ch == sep and depth == 0:
            parts.append("".join(cur))
            cur = []
            i += 1
            continue
        cur.append(ch)
        i += 1
    parts.append("".join(cur))
    return parts


def m_unescape(s):
    s = s.replace("#(cr,lf)", "\n").replace("#(lf)", "\n").replace("#(cr)", "").replace("#(tab)", "\t")
    return re.sub(r"#\(([0-9A-Fa-f]{4})\)", lambda m: chr(int(m.group(1), 16)), s)


def m_string_value(expr, params, steps, depth=0):
    """Resolve an M text expression: "select " & Param & " from x" -> SQL text (+ parameters used)."""
    out, used = [], []
    for part in m_split_top((expr or "").strip()):
        p = part.strip()
        if not p:
            continue
        if p.startswith('"') and p.endswith('"'):
            out.append(m_unescape(m_unquote(p)))
            continue
        name = m_unquote(p)
        if name in steps and depth < 6:
            sub, u = m_string_value(steps[name], params, steps, depth + 1)
            out.append(sub)
            used += u
        elif name in params:
            out.append(str(params[name]))
            used.append("%s = %s" % (name, params[name]))
        else:
            fm = re.match(r'(?s)(?:Text\.From|Number\.ToText|Date\.ToText|DateTime\.ToText|Text\.Combine)\s*\((.*)\)$', p)
            out.append("{%s}" % short(fm.group(1) if fm else p, 60))
            used.append("dynamic: " + short(p, 60))
    return "".join(out), used


NAV_RE = re.compile(r"\{\s*\[([^\[\]{}]*?)\]\s*\}")


def m_navigation(clean, params, db_src):
    """Database / schema / table navigation steps such as Source{[Schema="dbo",Item="Sales"]}[Data]."""
    objs, cur_db, cur_schema = [], (db_src or {}).get("database") or "", ""
    for m in NAV_RE.finditer(clean):
        fields = {}
        for fm in re.finditer(r'(\w+)\s*=\s*("(?:[^"]|"")*"|#"(?:[^"]|"")*"|[A-Za-z_][\w\.]*)', m.group(1)):
            fields[fm.group(1)] = m_literal(fm.group(2), params)
        kind = (fields.get("Kind") or "").strip()
        if "Item" in fields:
            objs.append({"database": cur_db, "schema": fields.get("Schema", ""), "object": fields["Item"],
                         "kind": kind or ("Table/View" if "Schema" in fields else "Item")})
        elif "Name" in fields:
            k = kind.lower()
            if k in ("database", "catalog"):
                cur_db = fields["Name"]
            elif k == "schema":
                cur_schema = fields["Name"]
            elif k in ("table", "view", "function", "sheet", "definedname", ""):
                objs.append({"database": cur_db, "schema": cur_schema, "object": fields["Name"], "kind": kind or "Item"})
    return objs


def m_analyze(expr, query_names, params, self_name=None):
    clean = m_clean(expr or "")
    res = {"sources": [], "steps": [], "flags": Counter(), "merges": [], "appends": [], "refs": set(), "native_sql": [], "nav": []}
    step_pat = re.compile(r'(?m)(?:^[ \t]*|\blet[ \t]+|,[ \t]*)(#"(?:[^"]|"")+"|[A-Za-z_][\w\.]*)[ \t]*=(?![=>])')
    steps = [(m_unquote(m.group(1)), m.end()) for m in step_pat.finditer(clean)
             if m_unquote(m.group(1)) not in ("Query", "Delimiter", "Encoding", "Columns", "QuoteStyle", "Kind",
                                               "HierarchicalNavigation", "CommandTimeout", "IncludeRelationshipColumns",
                                               "Implementation", "Version", "Headers", "Timeout", "Content",
                                               "RelativePath", "CreateNavigationProperties", "EnableFolding")]
    for idx, (sname, pos) in enumerate(steps):
        end = steps[idx + 1][1] if idx + 1 < len(steps) else len(clean)
        fm = re.search(r"\b([A-Z][A-Za-z0-9]*\.[A-Z][A-Za-z0-9]*)\s*\(", clean[pos:end])
        res["steps"].append("%s  \u2192  %s" % (sname, fm.group(1) if fm else "(expression)"))
    step_names = {s for s, _ in steps}
    step_expr = {}
    for idx, (sname, pos) in enumerate(steps):
        end = steps[idx + 1][1] if idx + 1 < len(steps) else len(clean)
        body = clean[pos:end]
        if idx + 1 < len(steps):
            body = body[: body.rfind(",")] if "," in body else body
        else:
            body = re.sub(r"(?s)\bin\b\s+[^\n]*$", "", body)
        step_expr[sname] = body.strip()
    db_src = None
    for m in re.finditer(r"\b([A-Z][A-Za-z0-9]*(?:\.[A-Z][A-Za-z0-9]*)+)\s*\(", clean):
        fn = m.group(1)
        if fn in M_FLAGS:
            res["flags"][M_FLAGS[fn]] += 1
        if fn in M_CONNECTORS:
            args = m_args(clean, m.end() - 1)
            src = {"connector": M_CONNECTORS[fn], "function": fn,
                   "location": m_literal(args[0], params) if args else "", "database": ""}
            if fn in DB_CONNECTORS and len(args) > 1 and not args[1].startswith("["):
                src["database"] = m_literal(args[1], params)
            if fn == "Table.FromRows" and "Binary.Decompress" not in clean:
                continue
            if args and ("Binary.FromText" in args[0] or "Binary.Decompress" in args[0]):
                continue   # embedded "Enter data" payload, not an external source
            if fn == "Table.FromRows":
                src["location"] = "(embedded in file)"
            res["sources"].append(src)
            if fn in DB_CONNECTORS or fn in ("Sql.Databases", "Odbc.DataSource", "Odbc.Query", "OleDb.DataSource", "OleDb.Query",
                                             "Databricks.Catalogs", "Databricks.Query", "DatabricksMultiCloud.Catalogs"):
                db_src = db_src or src
            for a in args:
                if a.startswith("["):
                    for fld in m_args(a, 0):
                        fm = re.match(r"(?s)\s*(Query|query)\s*=\s*(.+)$", fld)
                        if fm:
                            sql, used = m_string_value(fm.group(2), params, step_expr)
                            res["native_sql"].append({"sql": sql, "via": fn + " [Query=...]", "src": src, "params": used})
            if fn in ("Odbc.Query", "OleDb.Query") and len(args) > 1:
                sql, used = m_string_value(args[1], params, step_expr)
                res["native_sql"].append({"sql": sql, "via": fn, "src": src, "params": used})
        if fn == "Value.NativeQuery":
            args = m_args(clean, m.end() - 1)
            if len(args) > 1:
                sql, used = m_string_value(args[1], params, step_expr)
                res["native_sql"].append({"sql": sql, "via": "Value.NativeQuery", "src": None, "params": used})
        if fn in ("Table.NestedJoin", "Table.Join", "Table.FuzzyNestedJoin"):
            a = m_args(clean, m.end() - 1)
            if len(a) >= 4:
                kind = a[5] if fn != "Table.Join" and len(a) > 5 else (a[4] if fn == "Table.Join" and len(a) > 4 else "JoinKind.Inner" if fn == "Table.Join" else "JoinKind.LeftOuter")
                res["merges"].append({"left": m_unquote(a[0]), "left_keys": a[1], "right": m_unquote(a[2]),
                                      "right_keys": a[3], "kind": kind.replace("JoinKind.", ""), "function": fn})
        if fn == "Table.Combine":
            a = m_args(clean, m.end() - 1)
            if a:
                inner = a[0].strip().lstrip("{").rstrip("}")
                res["appends"].append([m_unquote(x.strip()) for x in inner.split(",") if x.strip()])
    for ns in res["native_sql"]:
        if ns["src"] is None:
            ns["src"] = db_src or {"connector": "(upstream query)", "function": "", "location": "", "database": ""}
    res["nav"] = m_navigation(clean, params, db_src)
    for q in query_names:
        if q == self_name or q in step_names:
            continue
        pat = r'#"%s"' % re.escape(q.replace('"', '""')) if not re.fullmatch(r"[A-Za-z_][\w]*", q) else r"(?<![\w\.#\"])%s(?![\w\"])" % re.escape(q)
        if re.search(pat, clean):
            res["refs"].add(q)
    return res


# =============================================================================
# 7b. Native SQL analysis (pure Python; uses 'sqlglot' for formatting if installed)
# =============================================================================

SQL_CLAUSES = re.compile(r"\b(SELECT|FROM|WHERE|GROUP\s+BY|HAVING|ORDER\s+BY|QUALIFY|LIMIT|OFFSET|FETCH|OPTION|INTO|WINDOW)\b", re.I)
SQL_SETOPS = re.compile(r"\b(UNION\s+ALL|UNION|EXCEPT|INTERSECT|MINUS)\b", re.I)
SQL_JOIN = re.compile(r"\b((?:NATURAL\s+)?(?:INNER\s+|CROSS\s+|LEFT\s+(?:OUTER\s+|SEMI\s+|ANTI\s+)?|RIGHT\s+(?:OUTER\s+)?|"
                      r"FULL\s+(?:OUTER\s+)?)?(?:HASH\s+|LOOP\s+|MERGE\s+)?JOIN|CROSS\s+APPLY|OUTER\s+APPLY)\b", re.I)
SQL_IDENT = r"(?:\x01\d+\x02|[A-Za-z_#@][\w$#@]*)"
SQL_CHAIN = re.compile(r"%s(?:\s*\.\s*(?:%s)?)*" % (SQL_IDENT, SQL_IDENT))
SQL_RESERVED = {"ON", "WHERE", "JOIN", "INNER", "LEFT", "RIGHT", "FULL", "OUTER", "CROSS", "GROUP", "ORDER", "HAVING",
                "UNION", "EXCEPT", "INTERSECT", "MINUS", "WITH", "AS", "USING", "SELECT", "FROM", "LIMIT", "OFFSET",
                "FETCH", "OPTION", "QUALIFY", "WINDOW", "NATURAL", "APPLY", "OUTER", "END", "AND", "OR", "NOT", "IS",
                "NULL", "IN", "BY", "INTO", "WHEN", "THEN", "ELSE", "CASE", "OVER", "PARTITION", "SEMI", "ANTI",
                "HASH", "LOOP", "MERGE", "TABLESAMPLE", "PIVOT", "UNPIVOT", "FOR", "DESC", "ASC", "LIKE", "BETWEEN"}
SQL_DATEPARTS = {"YEAR", "YY", "YYYY", "QUARTER", "QQ", "Q", "MONTH", "MM", "M", "DAYOFYEAR", "DY", "Y", "DAY", "DD", "D",
                 "WEEK", "WK", "WW", "WEEKDAY", "DW", "HOUR", "HH", "MINUTE", "MI", "N", "SECOND", "SS", "S",
                 "MILLISECOND", "MS", "ISO_WEEK", "ISOWK", "DATE", "INT", "VARCHAR", "NVARCHAR", "DECIMAL", "NUMERIC",
                 "FLOAT", "BIGINT", "CHAR", "DATETIME", "DATETIME2", "BIT", "MONEY", "TRUE", "FALSE", "CURRENT_DATE",
                 "CURRENT_TIMESTAMP", "SYSDATE", "GETDATE"}
SQL_AGG = {"SUM", "COUNT", "AVG", "MIN", "MAX", "COUNT_BIG", "STRING_AGG", "LISTAGG", "STDEV", "STDEVP", "VAR",
           "VARP", "MEDIAN", "ARRAY_AGG", "GROUP_CONCAT", "APPROX_COUNT_DISTINCT"}
SQL_DIALECT = {"Sql.Database": "tsql", "Sql.Databases": "tsql", "Oracle.Database": "oracle", "PostgreSQL.Database": "postgres",
               "MySQL.Database": "mysql", "Snowflake.Databases": "snowflake", "GoogleBigQuery.Database": "bigquery",
               "AmazonRedshift.Database": "redshift", "Databricks.Catalogs": "databricks", "Databricks.Query": "databricks",
               "DatabricksMultiCloud.Catalogs": "databricks", "Teradata.Database": "teradata", "SapHana.Database": None}


class SqlText:
    """Masks string literals, quoted identifiers and comments so keyword scanning is safe."""

    def __init__(self, sql):
        self.store, out, i, n = [], [], 0, len(sql)
        while i < n:
            ch = sql[i]
            if sql.startswith("--", i):
                j = sql.find("\n", i)
                i = n if j < 0 else j
                out.append(" ")
                continue
            if sql.startswith("/*", i):
                j = sql.find("*/", i + 2)
                i = n if j < 0 else j + 2
                out.append(" ")
                continue
            if ch in "'\"[`":
                close = "]" if ch == "[" else ch
                j = i + 1
                while j < n:
                    if sql[j] == close:
                        if j + 1 < n and sql[j + 1] == close:
                            j += 2
                            continue
                        break
                    j += 1
                self.store.append(sql[i:j + 1])
                out.append("\x01%d\x02" % (len(self.store) - 1))
                i = j + 1
                continue
            out.append(ch)
            i += 1
        self.text = "".join(out)

    def restore(self, s):
        return re.sub(r"\x01(\d+)\x02", lambda m: self.store[int(m.group(1))], s or "")

    def ident(self, s):
        """Restore and strip [ ] " ` from an identifier chain -> 'dbo.Sales'."""
        parts = []
        for p in re.split(r"\s*\.\s*", (s or "").strip()):
            p = self.restore(p)
            if len(p) >= 2 and p[0] in "[\"`" and p[-1] in "]\"`":
                p = p[1:-1]
            parts.append(p)
        return ".".join(parts)


def _depths(t):
    d, out = 0, []
    for ch in t:
        if ch == ")":
            d -= 1
        out.append(d)
        if ch == "(":
            d += 1
    return out


def _top(regex, t):
    dep = _depths(t)
    return [m for m in regex.finditer(t) if dep[m.start()] == 0]


def _match_paren(t, i):
    d = 0
    for j in range(i, len(t)):
        if t[j] == "(":
            d += 1
        elif t[j] == ")":
            d -= 1
            if d == 0:
                return j
    return len(t) - 1


def _split_commas(t):
    parts, d, cur = [], 0, []
    for ch in t:
        if ch == "(":
            d += 1
        elif ch == ")":
            d -= 1
        if ch == "," and d == 0:
            parts.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    parts.append("".join(cur))
    return [p for p in parts if p.strip()]


def _split_and(t):
    """Split a condition on top-level AND (keeps BETWEEN x AND y together)."""
    dep = _depths(t)
    parts, last, pending_between = [], 0, False
    for m in re.finditer(r"\b(BETWEEN|AND)\b", t, re.I):
        if dep[m.start()] != 0:
            continue
        if m.group(1).upper() == "BETWEEN":
            pending_between = True
        elif pending_between:
            pending_between = False
        else:
            parts.append(t[last:m.start()])
            last = m.end()
    parts.append(t[last:])
    return [p.strip() for p in parts if p.strip()]


def _strip_parens(t):
    t = t.strip()
    while t.startswith("(") and _match_paren(t, 0) == len(t) - 1:
        t = t[1:-1].strip()
    return t


class SqlAnalysis:
    def __init__(self, sql, dialect=None):
        self.sql = sql or ""
        self.dialect = dialect
        self.st = SqlText(self.sql)
        self.tables, self.joins, self.columns, self.filters = [], [], [], []
        self.group_by, self.having, self.order_by, self.ctes, self.setops = [], [], [], [], []
        self.procs, self.temp_tables, self.statements, self.hints, self.issues = [], [], [], [], []
        self.subqueries = self.case_count = self.window_count = 0
        self.derived_cols = {}
        self.attr_refs = []
        self._scopes = []
        self.distinct = self.select_star = False
        self.top = None
        self.functions = Counter()
        self.params = sorted(set(re.findall(r"(?<![@\w])@[A-Za-z_]\w*|(?<![:\w]):[A-Za-z_]\w*|\{[^}]+\}", self.st.text)))
        self.params = [self.st.restore(p) for p in self.params if not p.upper().startswith("@@")]
        try:
            self._run()
        except Exception as e:  # never let a weird SQL stop the documentation
            self.issues.append(("Info", "SQL could only be partially analysed (%s)" % e))
        self._score()

    # ------------------------------------------------------------------
    def _run(self):
        t = self.st.text
        stmts = [s for s in re.split(r";|^\s*GO\s*$", t, flags=re.I | re.M) if s.strip()]
        for s in stmts:
            s = s.strip()
            head = s.split(None, 1)[0].upper() if s.split() else ""
            if head in ("EXEC", "EXECUTE", "CALL"):
                m = SQL_CHAIN.match(s.split(None, 1)[1].strip()) if len(s.split(None, 1)) > 1 else None
                name = self.st.ident(m.group(0)) if m else "?"
                self.procs.append(name)
                self.statements.append("EXEC " + name)
                continue
            self.statements.append(head)
            if head in ("CREATE", "INSERT", "SELECT", "WITH", "UPDATE", "DELETE", "MERGE", "DECLARE", "SET", "DROP", "TRUNCATE", "IF", "BEGIN"):
                for m in re.finditer(r"\b(?:INTO|TABLE)\s+(#{1,2}[\w]+|@\w+)", s, re.I):
                    if m.group(1) not in self.temp_tables:
                        self.temp_tables.append(m.group(1))
            if head in ("SELECT", "WITH"):
                self._block(s, "Main query", True)
            else:
                m = re.search(r"\b(WITH|SELECT)\b", s, re.I)
                if m:
                    self._block(s[m.start():], "Statement: " + head, False)
        for f in re.findall(r"\b([A-Za-z_][A-Za-z0-9_]*)\s*\(", t):
            if f.upper() not in SQL_RESERVED and f.upper() not in ("VALUES", "EXISTS", "TOP", "NOLOCK", "AS"):
                self.functions[f.upper()] += 1
        self.case_count = len(re.findall(r"\bCASE\b", t, re.I))
        self.window_count = len(re.findall(r"\bOVER\s*\(", t, re.I))
        self._resolve_ambiguous()
        self._findings()
        self._sqlglot_crosscheck()

    def _resolve_ambiguous(self):
        """Unqualified column with several tables in the block: assign it if exactly one candidate is known to have it."""
        known = defaultdict(set)
        for r in self.attr_refs:
            if r["table"] != "?":
                known[r["column"].lower()].add(r["table"].lower())
        for r in self.attr_refs:
            if r["table"] == "?":
                hits = [c for c in r["cands"] if c.lower() in known.get(r["column"].lower(), set())]
                if len(hits) == 1:
                    r["table"] = hits[0]
                    r["detail"] += "  (table inferred)"

    def _block(self, t, name, outer, capture=None):
        t = _strip_parens(t)
        if re.match(r"WITH\b", t, re.I):
            t = re.sub(r"^WITH\s+(RECURSIVE\s+)?", "", t, flags=re.I)
            while True:
                m = re.match(r"\s*(%s)\s*(\([^)]*\))?\s*AS\s*(?:(?:NOT\s+)?MATERIALIZED\s*)?\(" % SQL_IDENT, t, re.I)
                if not m:
                    break
                cname = self.st.ident(m.group(1))
                start = m.end() - 1
                end = _match_paren(t, start)
                self.ctes.append(cname)
                self._block(t[start + 1:end], "CTE " + cname, False, capture=cname.lower())
                t = t[end + 1:].lstrip()
                if t.startswith(","):
                    t = t[1:]
                else:
                    break
        ops = _top(SQL_SETOPS, t)
        if ops:
            pieces, last = [], 0
            for m in ops:
                pieces.append(t[last:m.start()])
                self.setops.append(re.sub(r"\s+", " ", m.group(1).upper()))
                last = m.end()
            pieces.append(t[last:])
            for i, p in enumerate(pieces):
                self._select(p, "%s (part %d)" % (name, i + 1), outer and i == 0, capture if i == 0 else None)
            return
        self._select(t, name, outer, capture)

    def _select(self, t, name, outer, capture=None):
        t = _strip_parens(t)
        cl = _top(SQL_CLAUSES, t)
        pos = OrderedDict()
        for i, m in enumerate(cl):
            key = re.sub(r"\s+", " ", m.group(1).upper())
            end = cl[i + 1].start() if i + 1 < len(cl) else len(t)
            if key not in pos:
                pos[key] = t[m.end():end]
        sel = pos.get("SELECT", "")
        if outer and pos.get("INTO"):
            self.temp_tables.append(self.st.ident(pos["INTO"].strip().split()[0]))
        m = re.match(r"\s*(DISTINCT|ALL)\b", sel, re.I)
        if m:
            if m.group(1).upper() == "DISTINCT":
                self.distinct = self.distinct or outer
                if not outer:
                    self.issues.append(("Info", "DISTINCT inside %s" % name))
            sel = sel[m.end():]
        m = re.match(r"\s*TOP\s*(\(?\s*[\w@]+\s*\)?)\s*(PERCENT)?(\s+WITH\s+TIES)?", sel, re.I)
        if m:
            if outer:
                self.top = m.group(1).strip("() ")
            sel = sel[m.end():]
        aliases = self._from(pos.get("FROM", ""), name)
        join_conds = list(self._last_conds)
        single = list(aliases.values())[0] if len(set(aliases.values())) == 1 else None
        block_tables = list(dict.fromkeys(aliases.values()))
        self._scopes.append(aliases)
        outnames = set()
        for item in _split_commas(sel):
            c = self._column(item, aliases, single, name)
            outnames.add(c["name"].lower())
            direct = c["kind"] == "Direct column"
            if c["kind"] == "All columns (*)":
                qual = item.strip()[:-2].strip() if item.strip().endswith(".*") else None
                tbl = self._resolve(self.st.ident(qual)) if qual else (single or "?")
                self.attr_refs.append({"table": tbl, "column": "*", "usage": "Selected (all columns *)", "block": name,
                                       "detail": "SELECT *", "out": None, "cands": block_tables})
            else:
                for tbl, col in self._refs(c["_expr_masked"], aliases, single):
                    self.attr_refs.append({"table": tbl, "column": col,
                                           "usage": "Selected" if direct else "Used in calculation",
                                           "block": name, "out": c["name"] if outer else None,
                                           "detail": ("as " + c["name"]) if direct else "%s = %s" % (c["name"], short(c["expression"], 90)),
                                           "cands": block_tables})
        for cond, label in join_conds:
            for tbl, col in self._refs(cond, aliases, single):
                self.attr_refs.append({"table": tbl, "column": col, "usage": "Join key", "block": name, "out": None,
                                       "detail": "%s ON %s" % (label, short(self._clean(cond), 90)), "cands": block_tables})
        for clause, usage in (("WHERE", "Filter (WHERE)"), ("HAVING", "Filter (HAVING)"), ("QUALIFY", "Filter (QUALIFY)"),
                              ("GROUP BY", "Group by"), ("ORDER BY", "Sort")):
            if pos.get(clause):
                parts = _split_and(pos[clause]) if clause in ("WHERE", "HAVING", "QUALIFY") else _split_commas(pos[clause])
                for part in parts:
                    for tbl, col in self._refs(part, aliases, single, outnames if clause == "ORDER BY" else ()):
                        self.attr_refs.append({"table": tbl, "column": col, "usage": usage, "block": name, "out": None,
                                               "detail": short(self._clean(part), 90), "cands": block_tables})
        for item in _split_commas(sel):
            self._subqueries_in(item, name)
            if outer:
                self.columns.append(self._column(item, aliases, single, name))
            elif capture:
                c = self._column(item, aliases, single, name)
                self.derived_cols.setdefault(capture, {})[c["name"].lower()] = c
            elif item.strip() == "*" or item.strip().endswith(".*"):
                self.select_star = True
        if pos.get("WHERE"):
            self._subqueries_in(pos["WHERE"], name)
            for c in _split_and(pos["WHERE"]):
                self.filters.append({"block": name, "type": "WHERE", "condition": self._clean(c)})
        if pos.get("GROUP BY"):
            self.group_by += ["%s: %s" % (name, self._clean(x)) for x in _split_commas(pos["GROUP BY"])]
        if pos.get("HAVING"):
            for c in _split_and(pos["HAVING"]):
                self.filters.append({"block": name, "type": "HAVING", "condition": self._clean(c)})
        if pos.get("ORDER BY") and outer:
            self.order_by += [self._clean(x) for x in _split_commas(pos["ORDER BY"])]
        if pos.get("QUALIFY"):
            self.filters.append({"block": name, "type": "QUALIFY", "condition": self._clean(pos["QUALIFY"])})
        self._scopes.pop()

    def _resolve(self, q):
        """alias -> table name, searching the current then outer (correlated) scopes."""
        for sc in reversed(self._scopes):
            if q.lower() in sc:
                return sc[q.lower()]
        return q

    def _mask_subq(self, t):
        out, i = [], 0
        for m in re.finditer(r"\(\s*(SELECT|WITH)\b", t, re.I):
            if m.start() < i:
                continue
            end = _match_paren(t, m.start())
            out.append(t[i:m.start()] + "()")
            i = end + 1
        out.append(t[i:])
        return "".join(out)

    SKIP_WORDS = {"TOP", "DISTINCT", "ROWS", "RANGE", "UNBOUNDED", "PRECEDING", "FOLLOWING", "CURRENT", "ROW", "INTERVAL",
                  "TIMESTAMP", "EXISTS", "ANY", "SOME", "ALL", "ESCAPE", "COLLATE", "NULLS", "FIRST", "LAST", "WITHIN",
                  "FILTER", "NOLOCK", "PERCENT", "TIES", "ONLY", "NEXT", "DATE", "TIME", "ZONE", "AT", "SEPARATOR"}

    def _refs(self, text, aliases, single, skip_names=()):
        """Column references in an expression -> [(table, column)]."""
        t = self._mask_subq(text)
        out = []
        pat = r"(%s(?:\s*\.\s*%s)*)\s*\.\s*(%s|\*)" % (SQL_IDENT, SQL_IDENT, SQL_IDENT)
        for m in re.finditer(pat, t):
            if re.match(r"\s*\(", t[m.end():]):
                continue   # schema.function(
            q = self.st.ident(m.group(1))
            col = "*" if m.group(2) == "*" else self.st.ident(m.group(2))
            out.append((self._resolve(q), col))
        rest = re.sub(pat, lambda m: " " * len(m.group(0)), t)
        for m in re.finditer(SQL_IDENT, rest):
            tok = m.group(0)
            up = tok.upper()
            if up in SQL_RESERVED or up in SQL_AGG or up in SQL_DATEPARTS or up in self.SKIP_WORDS:
                continue
            if tok[0] in "@:#" or re.match(r"\s*\(", rest[m.end():]):
                continue
            if tok.startswith("\x01") and self.st.restore(tok)[:1] in ("'", "N"):
                continue
            if m.start() > 0 and rest[m.start() - 1] in ".0123456789":
                continue
            name = self.st.ident(tok)
            if name.lower() in skip_names or name.lower() in aliases:
                continue
            out.append((single or "?", name))
        return out

    def _subqueries_in(self, t, name):
        for m in re.finditer(r"\(\s*(SELECT|WITH)\b", t, re.I):
            start = m.start()
            if _depths(t)[start] != 0:
                continue
            end = _match_paren(t, start)
            self.subqueries += 1
            self._block(t[start + 1:end], "%s > subquery %d" % (name, self.subqueries), False)

    def _clean(self, t):
        return re.sub(r"\s+", " ", self.st.restore(t)).strip()

    def _alias_and_hints(self, rest):
        hints = []
        for hm in re.finditer(r"\bWITH\s*\(([^)]*)\)", rest, re.I):
            hints.append(hm.group(1).strip().upper())
        rest = re.sub(r"\bWITH\s*\([^)]*\)", " ", rest, flags=re.I)
        rest = re.sub(r"^\s*AS\b", " ", rest, flags=re.I).strip()
        m = re.match(SQL_IDENT, rest)
        alias = None
        if m and m.group(0).upper() not in SQL_RESERVED:
            alias = self.st.ident(m.group(0))
        return alias, hints

    def _from(self, ft, name):
        aliases = OrderedDict()
        self._last_conds = []
        if not ft.strip():
            return aliases
        dep = _depths(ft)
        cuts = [(m.start(), m.end(), re.sub(r"\s+", " ", m.group(1).upper())) for m in SQL_JOIN.finditer(ft) if dep[m.start()] == 0]
        cuts += [(i, i + 1, ",") for i, ch in enumerate(ft) if ch == "," and dep[i] == 0]
        cuts.sort()
        segs, last, jt = [], 0, "FROM"
        for s0, e0, kind in cuts:
            segs.append((jt, ft[last:s0]))
            jt, last = kind, e0
        segs.append((jt, ft[last:]))
        left_names, conds = [], []
        for jt, seg in segs:
            seg = seg.strip()
            if not seg:
                continue
            cond = ""
            om = [m for m in re.finditer(r"\b(ON|USING)\b", seg, re.I) if _depths(seg)[m.start()] == 0]
            if om:
                cond = seg[om[0].end():]
                if om[0].group(1).upper() == "USING":
                    cond = "USING " + cond
                seg = seg[:om[0].start()]
            if seg.startswith("("):
                end = _match_paren(seg, 0)
                inner = seg[1:end]
                alias, hints = self._alias_and_hints(seg[end + 1:])
                display = alias or "(subquery)"
                if re.match(r"\s*(SELECT|WITH)\b", inner, re.I):
                    self.subqueries += 1
                    self._block(inner, "%s > derived table %s" % (name, alias or self.subqueries), False,
                                capture=(alias or "").lower() or None)
                kind = "Derived table (subquery)"
            else:
                m = SQL_CHAIN.match(seg)
                raw = m.group(0) if m else seg.split()[0] if seg.split() else "?"
                rest = seg[m.end():] if m else ""
                kind = "Table/View"
                if rest.strip().startswith("("):
                    kind = "Table-valued function"
                    rest = rest[_match_paren(rest, rest.index("(")) + 1:]
                display = self.st.ident(raw)
                alias, hints = self._alias_and_hints(rest)
                if display.split(".")[-1].lower() in [c.lower() for c in self.ctes]:
                    kind = "CTE"
                elif display.startswith("#") or display.startswith("@"):
                    kind = "Temp table / variable"
                parts = display.split(".")
                obj = parts[-1]
                schema = parts[-2] if len(parts) >= 2 else ""
                db = parts[-3] if len(parts) >= 3 else ""
                server = parts[-4] if len(parts) >= 4 else ""
                self.tables.append({"name": display, "server": server, "database": db, "schema": schema, "object": obj,
                                    "alias": alias or "", "kind": kind, "block": name, "join": jt, "hints": ", ".join(hints)})
                if hints:
                    self.hints += hints
            key = alias or display
            aliases[key.lower()] = display
            if seg.startswith("("):
                alias = None   # derived table: alias already used as its display name
            if not alias and display:
                aliases[display.split(".")[-1].lower()] = display
            if jt != "FROM":
                jtype = {"JOIN": "INNER JOIN", ",": "Comma join (implicit - condition in WHERE)"}.get(jt, jt)
                keys = []
                for km in re.finditer(r"(%s(?:\s*\.\s*%s)+)\s*=\s*(%s(?:\s*\.\s*%s)+)" % (SQL_IDENT, SQL_IDENT, SQL_IDENT, SQL_IDENT), cond):
                    keys.append("%s = %s" % (self.st.ident(km.group(1)), self.st.ident(km.group(2))))
                self.joins.append({"block": name, "type": jtype, "left": ", ".join(left_names),
                                   "right": "%s%s" % (display, (" AS " + alias) if alias else ""),
                                   "condition": self._clean(cond), "keys": "; ".join(keys), "alias": alias or display})
                self._subqueries_in(cond, name)
                conds.append((cond, "%s %s" % (jtype, display)))
            left_names.append("%s%s" % (display, (" " + alias) if alias else ""))
        self._last_conds = conds
        return aliases

    def _column(self, item, aliases, single, block):
        raw = item.strip()
        alias, expr = None, raw
        m = re.search(r"\bAS\s+(%s)\s*$" % SQL_IDENT, raw, re.I)
        if m and _depths(raw)[m.start()] == 0:
            alias, expr = self.st.ident(m.group(1)), raw[:m.start()]
        else:
            m2 = re.match(r"^(%s)\s*=(?!=)\s*(.+)$" % SQL_IDENT, raw, re.S)
            m3 = re.match(r"^(.*[\w\)\x02])\s+(%s)$" % SQL_IDENT, raw, re.S)
            if m2:   # T-SQL style:  Alias = expression
                alias, expr = self.st.ident(m2.group(1)), m2.group(2)
            elif m3 and m3.group(2).upper() not in SQL_RESERVED and _depths(raw)[m3.start(2)] == 0 \
                    and (not re.search(r"\bCASE\b", m3.group(1), re.I) or re.search(r"\bEND$", m3.group(1), re.I)):
                alias, expr = self.st.ident(m3.group(2)), m3.group(1)
        expr_s = expr.strip()
        up = expr_s.upper()
        if expr_s == "*" or expr_s.endswith(".*"):
            kind = "All columns (*)"
            self.select_star = True
        elif re.search(r"\bOVER\s*\(", up):
            kind = "Window calculation"
        elif re.match(r"^CASE\b", up) or re.search(r"\bCASE\b", up):
            kind = "CASE logic"
        elif any(re.search(r"\b%s\s*\(" % a, up) for a in SQL_AGG):
            kind = "Aggregate"
        elif SQL_CHAIN.fullmatch(expr_s):
            kind = "Direct column"
        elif re.fullmatch(r"\x01\d+\x02|-?\d+(\.\d+)?|NULL", expr_s, re.I):
            kind = "Constant"
        else:
            kind = "Calculated"
        srcs = []
        for cm in re.finditer(r"(%s)\s*\.\s*(%s|\*)" % (SQL_IDENT, SQL_IDENT), expr_s):
            q, col = self.st.ident(cm.group(1)), self.st.ident(cm.group(2))
            tbl = aliases.get(q.lower(), q)
            srcs.append("%s.%s" % (tbl, col))
        if not srcs and single and kind not in ("Constant",):
            for cm in re.finditer(SQL_IDENT, expr_s):
                tok = cm.group(0)
                if tok.upper() in SQL_RESERVED or tok.upper() in SQL_AGG or tok.upper() in SQL_DATEPARTS or re.match(r"\s*\(", expr_s[cm.end():]) or tok.startswith("@"):
                    continue
                if tok.startswith("\x01") and self.st.restore(tok).startswith("'"):
                    continue
                srcs.append("%s.%s" % (single, self.st.ident(tok)))
        if not alias:
            alias = self.st.ident(expr_s).split(".")[-1] if kind == "Direct column" else "(unnamed)"
        return {"name": alias, "kind": kind, "expression": self._clean(expr_s), "sources": ", ".join(dict.fromkeys(srcs)),
                "block": block, "_expr_masked": expr_s}

    # ------------------------------------------------------------------
    def _findings(self):
        I = self.issues
        if self.select_star:
            I.append(("Low", "SELECT * - pulls every column; list only the columns the model needs (smaller model, stable schema)"))
        if any("NOLOCK" in h for h in self.hints) or re.search(r"READ\s+UNCOMMITTED", self.st.text, re.I):
            I.append(("Medium", "NOLOCK / READ UNCOMMITTED - can return dirty or duplicate rows"))
        if self.distinct:
            I.append(("Low", "SELECT DISTINCT on the outer query - often hides duplicate rows created by a join; check join keys"))
        if any(j["type"].startswith("Comma") for j in self.joins):
            I.append(("Low", "Old-style comma joins - join conditions live in WHERE; rewrite with explicit JOIN ... ON"))
        if any(j["type"] in ("CROSS JOIN",) for j in self.joins):
            I.append(("Medium", "CROSS JOIN - produces every combination of rows; confirm this is intended"))
        for f in self.filters:
            if re.search(r"\b(YEAR|MONTH|DAY|DATEPART|CONVERT|CAST|UPPER|LOWER|LTRIM|RTRIM|TRIM|ISNULL|COALESCE|FORMAT|SUBSTRING|LEFT|RIGHT|TO_CHAR|TRUNC)\s*\(\s*[\w\[\]\"\.]+\.", f["condition"], re.I):
                I.append(("Low", "Function wrapped around a column in %s (%s) - prevents index use" % (f["type"], short(f["condition"], 70))))
            if re.search(r"'\d{4}-\d{2}-\d{2}|'\d{1,2}/\d{1,2}/\d{2,4}'|'\d{8}'", f["condition"]):
                I.append(("Low", "Hard-coded date in filter (%s) - consider a Power Query parameter / relative date" % short(f["condition"], 70)))
        left_aliases = {j["alias"].lower() for j in self.joins if j["type"].startswith("LEFT")}
        for f in self.filters:
            if f["type"] != "WHERE":
                continue
            for a in left_aliases:
                if re.search(r"(?<![\w\.])%s\s*\.\s*[\w\[\]\"]+" % re.escape(a), f["condition"], re.I) and not re.search(r"\bIS\s+(NOT\s+)?NULL\b", f["condition"], re.I) \
                        and not re.search(r"\bOR\b", f["condition"], re.I):
                    I.append(("Medium", "LEFT JOIN to '%s' is turned into an INNER JOIN by WHERE %s - move the condition into the ON clause if unmatched rows must be kept" % (a, short(f["condition"], 60))))
        if self.order_by and not self.top:
            I.append(("Info", "ORDER BY in an import query has no effect on the model - remove to save database work"))
        if self.procs:
            I.append(("Medium", "Stored procedure call (%s) - its logic is NOT visible in Power BI; document it from the database" % ", ".join(self.procs)))
        if self.temp_tables or len([s for s in self.statements if s]) > 1:
            I.append(("Low", "Multi-statement batch / temp tables (%s) - cannot fold, harder to maintain; consider a database view" % ", ".join(self.temp_tables) if self.temp_tables else "Multi-statement batch"))
        if len(self.joins) > 8:
            I.append(("Low", "%d joins in one query - consider a database view or splitting into dimension queries" % len(self.joins)))
        if "UNION" in self.setops:
            I.append(("Info", "UNION (without ALL) removes duplicates - use UNION ALL if duplicates are impossible (faster)"))
        if any(p.startswith("{") for p in self.params):
            I.append(("Info", "SQL text is built dynamically from Power Query values - documented with {placeholders}"))

    def _sqlglot_crosscheck(self):
        try:
            import sqlglot  # type: ignore
            from sqlglot import exp  # type: ignore
        except Exception:
            return
        try:
            known = {t["name"].lower() for t in self.tables}
            ctes = {c.lower() for c in self.ctes}
            for tree in sqlglot.parse(self.sql, read=self.dialect):
                if tree is None:
                    continue
                for tb in tree.find_all(exp.Table):
                    parts = [p for p in (tb.catalog, tb.db, tb.name) if p]
                    nm = ".".join(parts)
                    if nm and nm.lower() not in known and tb.name.lower() not in ctes and tb.name:
                        known.add(nm.lower())
                        self.tables.append({"name": nm, "server": "", "database": tb.catalog or "", "schema": tb.db or "",
                                            "object": tb.name, "alias": tb.alias or "", "kind": "Table/View", "block": "(sqlglot)",
                                            "join": "", "hints": ""})
        except Exception:
            pass

    def _score(self):
        lines = len([l for l in self.sql.splitlines() if l.strip()]) or 1
        s = 1 + 1.0 * len(self.joins) + 1.5 * self.subqueries + 1.0 * len(self.ctes) + 0.5 * self.case_count + \
            1.0 * self.window_count + 1.0 * len(self.setops) + 0.5 * bool(self.group_by) + lines / 20.0 + \
            0.1 * len(self.functions) + 2.0 * len(self.procs) + 1.0 * len(self.temp_tables)
        self.score = round(s, 1)
        self.level, self.label = level_from_score(s, (3, 6, 10, 16))

    # ------------------------------------------------------------------
    def pass_through(self, src, depth=0):
        """True if src is passed through CTEs/derived tables unchanged (no calculation on the way)."""
        if depth > 6 or "." not in src:
            return True
        tbl, col = src.rsplit(".", 1)
        d = self.derived_cols.get(tbl.lower())
        if not d or col.lower() not in d:
            return True
        c = d[col.lower()]
        return c["kind"] == "Direct column" and all(self.pass_through(x.strip(), depth + 1) for x in c["sources"].split(",") if x.strip())

    def base_sources(self, src, depth=0):
        """Resolve 'cte.col' / 'subquery.col' down to physical table columns."""
        if depth > 6 or "." not in src:
            return [src]
        tbl, col = src.rsplit(".", 1)
        d = self.derived_cols.get(tbl.lower())
        if not d or col.lower() not in d:
            return [src]
        out = []
        for s2 in [x.strip() for x in d[col.lower()]["sources"].split(",") if x.strip()]:
            out += self.base_sources(s2, depth + 1)
        return out or ["(calculated in %s: %s)" % (tbl, short(d[col.lower()]["expression"], 60))]

    def summary(self):
        if self.procs and not self.tables:
            return "Executes stored procedure %s - the logic lives in the database." % ", ".join(self.procs)
        is_main = lambda b: b == "Main query" or b.startswith("Main query (part")
        main = [t for t in self.tables if is_main(t["block"]) and t["join"] == "FROM"]
        out = []
        ncol = len(self.columns)
        if main:
            out.append("Returns %s from %s" % (("%d column(s)" % ncol) if ncol else "rows",
                                               ", ".join("%s%s" % (t["name"], (" (%s)" % t["alias"]) if t["alias"] else "") for t in main)))
        for j in [j for j in self.joins if is_main(j["block"])][:8]:
            out.append("%s %s%s" % (j["type"], j["right"], (" ON " + short(j["condition"], 80)) if j["condition"] else ""))
        w = [f["condition"] for f in self.filters if is_main(f["block"]) and f["type"] == "WHERE"]
        if w:
            out.append("filtered where " + " AND ".join(short(x, 60) for x in w[:4]) + (" …" if len(w) > 4 else ""))
        g = [x.split(": ", 1)[1] for x in self.group_by if is_main(x.split(": ", 1)[0])]
        if g:
            out.append("grouped by " + ", ".join(g[:6]))
        if self.ctes:
            out.append("built on CTE(s): " + ", ".join(self.ctes))
        if self.setops:
            out.append("combined with " + ", ".join(dict.fromkeys(self.setops)))
        if self.subqueries:
            out.append("%d subquery(ies)" % self.subqueries)
        return "; ".join(out) + "." if out else "(could not summarise)"


def format_sql(sql, dialect=None):
    try:
        import sqlglot  # type: ignore
        return sqlglot.transpile(sql, read=dialect, write=dialect, pretty=True)[0] if sql.strip() else sql
    except Exception:
        pass
    if "\n" in sql.strip() and len(sql.strip().splitlines()) > 2:
        return sql.strip()   # already laid out by its author
    st = SqlText(sql)
    t = st.text
    t = re.sub(r"\s+\b(FROM|WHERE|GROUP\s+BY|HAVING|ORDER\s+BY|UNION(?:\s+ALL)?|(?:INNER\s+|LEFT\s+(?:OUTER\s+)?|RIGHT\s+(?:OUTER\s+)?|FULL\s+(?:OUTER\s+)?|CROSS\s+)?JOIN)\b",
               lambda m: "\n" + m.group(1).upper(), t, flags=re.I)
    t = re.sub(r"\s+\b(AND|OR)\b", lambda m: "\n  " + m.group(1).upper(), t)
    return st.restore(t).strip()


# =============================================================================
# 8b. Performance: Performance Analyzer import + optimisation plan
# =============================================================================


def _iso_ms(x):
    if x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    try:
        s = str(x).replace("Z", "+00:00")
        m = re.match(r"(.*\.\d{6})\d*(.*)$", s)     # trim >6 fractional digits
        if m:
            s = m.group(1) + m.group(2)
        return _dt.datetime.fromisoformat(s).timestamp() * 1000.0
    except Exception:
        return None


def parse_perf_json(path):
    """Power BI Desktop > Performance analyzer > Export  ->  {visualId/title: timings}."""
    with open(path, "rb") as fh:
        data = jload(fh.read(), {}) or {}
    events = data.get("events", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
    byid = {e.get("id"): e for e in events if isinstance(e, dict) and e.get("id")}

    def dur(e):
        a, b = _iso_ms(e.get("start")), _iso_ms(e.get("end"))
        return max(0.0, b - a) if a is not None and b is not None else 0.0
    vis = {}
    for e in events:
        if isinstance(e, dict) and e.get("name") == "Visual Container Lifecycle":
            m = e.get("metrics", {}) or {}
            vis[e.get("id")] = {"visualId": m.get("visualId"), "title": m.get("visualTitle"), "type": m.get("visualType"),
                                "total": dur(e), "dax": 0.0, "qdur": 0.0, "dq": 0.0, "render": 0.0, "rows": None, "query": ""}
    for e in events:
        if not isinstance(e, dict):
            continue
        root, hops = e.get("parentId"), 0
        while root and root not in vis and hops < 8:
            root = (byid.get(root) or {}).get("parentId")
            hops += 1
        if root not in vis:
            continue
        nm, v = e.get("name", ""), vis[root]
        if nm == "Execute DAX Query":
            v["dax"] += dur(e)
        elif nm in ("Execute Direct Query", "Execute DirectQuery"):
            v["dq"] += dur(e)
        elif nm == "Render":
            v["render"] += dur(e)
        elif nm == "Query":
            m = e.get("metrics", {}) or {}
            v["query"] = m.get("QueryText") or v["query"]
            if m.get("RowCount") is not None:
                v["rows"] = m.get("RowCount")
            v["qdur"] += dur(e)
    out = {}
    for v in vis.values():
        if not v["dax"]:
            v["dax"] = max(0.0, v["qdur"] - v["dq"])   # older exports only have the Query event
        v["other"] = max(0.0, v["total"] - v["dax"] - v["render"] - v["dq"])
        for key in (v["visualId"], v["title"]):
            if key and (key not in out or v["total"] > out[key]["total"]):
                out[key] = v
    return out


PERF_PENALTY = {"High": 15, "Medium": 7, "Low": 3}


def perf_priority(impact, effort):
    if impact == "High" and effort in ("Low", "Medium"):
        return "P1 - do first"
    if impact == "High" or (impact == "Medium" and effort == "Low"):
        return "P2 - next"
    return "P3 - when time allows"


# =============================================================================
# 8. Analyzer  ->  documentation dict
# =============================================================================

VISUAL_NAMES = {
    "actionButton": "Button", "areaChart": "Area chart", "barChart": "Stacked bar chart", "basicShape": "Shape",
    "card": "Card", "cardVisual": "Card (new)", "multiRowCard": "Multi-row card", "clusteredBarChart": "Clustered bar chart",
    "clusteredColumnChart": "Clustered column chart", "columnChart": "Stacked column chart", "donutChart": "Donut chart",
    "filledMap": "Filled map", "funnel": "Funnel", "gauge": "Gauge", "hundredPercentStackedAreaChart": "100% stacked area",
    "hundredPercentStackedBarChart": "100% stacked bar", "hundredPercentStackedColumnChart": "100% stacked column",
    "image": "Image", "kpi": "KPI", "lineChart": "Line chart", "lineClusteredColumnComboChart": "Line & clustered column",
    "lineStackedColumnComboChart": "Line & stacked column", "map": "Map", "azureMap": "Azure map", "pieChart": "Pie chart",
    "pivotTable": "Matrix", "ribbonChart": "Ribbon chart", "scatterChart": "Scatter chart", "shape": "Shape",
    "slicer": "Slicer", "advancedSlicerVisual": "Button slicer", "listSlicer": "List slicer", "textSlicer": "Text slicer",
    "stackedAreaChart": "Stacked area chart", "tableEx": "Table", "textbox": "Text box", "treemap": "Treemap",
    "waterfallChart": "Waterfall", "decompositionTreeVisual": "Decomposition tree", "keyDriversVisual": "Key influencers",
    "qnaVisual": "Q&A", "scriptVisual": "R script visual", "pythonVisual": "Python visual", "shapeMap": "Shape map",
    "bookmarkNavigator": "Bookmark navigator", "pageNavigator": "Page navigator", "group": "Group",
    "aiNarratives": "Smart narrative", "rdlVisual": "Paginated report visual", "scorecard": "Metrics/Scorecard",
    "esriVisual": "ArcGIS map", "PowerApps_PBI_CV_ED74DF5A_6FC1_4D04_A2F4_8D2EA4CCDD42": "Power Apps",
}
STANDARD = set(VISUAL_NAMES) | {"unknown", "dataTable", "referenceLabel", "trendLine"}
DECORATIVE = {"textbox", "image", "shape", "basicShape", "actionButton", "pageNavigator", "bookmarkNavigator", "group"}
SLICERS = {"slicer", "advancedSlicerVisual", "listSlicer", "textSlicer", "buttonSlicer"}


def vname(t):
    if t in VISUAL_NAMES:
        return VISUAL_NAMES[t]
    if re.search(r"[0-9A-F]{20,}|PBI_CV_", t or ""):
        base = re.sub(r"[0-9A-F_]{20,}.*$", "", t).replace("PBI_CV_", "")
        return "Custom: " + (camel_words(base) or t)
    return camel_words(t)


class Analyzer:
    def __init__(self, model, report, mashup, meta, opts, notes):
        self.model = model or {"tables": [], "relationships": [], "roles": [], "expressions": [], "dataSources": []}
        self.has_model = model is not None
        self.report = report
        self.mashup = mashup or OrderedDict()
        self.meta = meta
        self.opts = opts
        self.notes = notes
        self.red = Redactor(opts.redact)
        self.findings = []
        self.sections = []

    # ---------------------------------------------------------------- helpers
    def find(self, sev, area, finding, obj, rec):
        self.findings.append({"Severity": sev, "Area": area, "Finding": finding, "Object": obj, "Recommendation": rec})

    def add(self, sid, title, group, intro, rows, columns=None, code=()):
        if columns is None:
            columns = list(rows[0].keys()) if rows else []
        self.sections.append({"id": sid, "title": title, "group": group, "intro": intro, "columns": columns,
                              "rows": rows, "code": list(code)})

    # ---------------------------------------------------------------- run
    def run(self):
        self.prepare_model()
        self.analyze_queries()
        self.analyze_dax()
        self.analyze_report()
        self.model_sections()
        self.report_sections()
        self.unused_and_findings()
        self.perf_plan()
        return self.assemble()

    # ---------------------------------------------------------------- model prep
    def prepare_model(self):
        tabs = self.model.get("tables", [])
        self.auto_date = [t for t in tabs if is_auto_date(t.get("name"))]
        self.tables = [t for t in tabs if self.opts.include_auto_date or not is_auto_date(t.get("name"))]
        self.tindex = {t["name"]: t for t in tabs}
        self.table_cols = {t["name"]: {c.get("name") for c in t.get("columns", []) or []} for t in tabs}
        self.measures = []  # list of dicts {table,name,expression,...,origin}
        for t in tabs:
            for m in t.get("measures", []) or []:
                self.measures.append(dict(m, table=t["name"], origin="Model", expression=as_text(m.get("expression"))))
        if self.report:
            for m in self.report.get("report_measures", []):
                self.measures.append(dict(m, origin="Report-level (thin report)"))
        self.mnames = {m["name"] for m in self.measures}
        self.mindex = {m["name"]: m for m in self.measures}
        self.rels = [r for r in self.model.get("relationships", []) or []
                     if self.opts.include_auto_date or not (is_auto_date(r.get("toTable")) or is_auto_date(r.get("fromTable")))]
        self.fieldparam_tables, self.calcgroup_tables, self.calc_tables, self.whatif_tables = set(), set(), set(), set()
        for t in tabs:
            if t.get("calculationGroup"):
                self.calcgroup_tables.add(t["name"])
            for p in t.get("partitions", []) or []:
                src = p.get("source", {}) or {}
                if src.get("type") == "calculated":
                    self.calc_tables.add(t["name"])
                    ex = as_text(src.get("expression"))
                    if re.search(r"(?i)\bNAMEOF\s*\(", ex):
                        self.fieldparam_tables.add(t["name"])
                    if re.search(r"(?i)\bGENERATESERIES\s*\(", ex):
                        self.whatif_tables.add(t["name"])
            for c in t.get("columns", []) or []:
                for e in c.get("extendedProperties", []) or []:
                    if e.get("name") == "ParameterMetadata":
                        self.fieldparam_tables.add(t["name"])
        related = set()
        for r in self.model.get("relationships", []) or []:
            related.add(r.get("fromTable"))
            related.add(r.get("toTable"))
        self.related = related
        self.measure_tables = {t["name"] for t in tabs if t.get("measures") and t["name"] not in related and
                               len([c for c in t.get("columns", []) or [] if not c.get("isHidden")]) <= 1}
        self.disconnected = {t["name"] for t in self.tables if t["name"] not in related and t["name"] not in
                             self.measure_tables | self.calcgroup_tables | self.fieldparam_tables}

    def table_role(self, name):
        if is_auto_date(name):
            return "Auto date/time"
        if name in self.calcgroup_tables:
            return "Calculation group"
        if name in self.fieldparam_tables:
            return "Field parameter"
        if name in self.whatif_tables:
            return "What-if parameter"
        if name in self.measure_tables:
            return "Measure table"
        many = any(r.get("fromTable") == name and r.get("fromCardinality", "many") == "many" for r in self.rels)
        one = any(r.get("toTable") == name and r.get("toCardinality", "one") == "one" for r in self.rels)
        if many and one:
            many_n = len([r for r in self.rels if r.get("fromTable") == name])
            return "Dimension (snowflaked)" if many_n == 1 else "Fact / Bridge"
        if many:
            return "Fact"
        if one:
            return "Dimension"
        if name in self.disconnected:
            return "Disconnected"
        return "Other"

    # ---------------------------------------------------------------- Power Query
    def analyze_queries(self):
        q = OrderedDict()   # name -> {expr, kind, table, mode}
        for t in self.model.get("tables", []) or []:
            if not self.opts.include_auto_date and is_auto_date(t["name"]):
                continue
            for p in t.get("partitions", []) or []:
                src = p.get("source", {}) or {}
                if src.get("type") in ("m", "query", None) or (src.get("expression") and src.get("type") not in ("calculated", "calculationGroup")):
                    name = t["name"] if len(t.get("partitions", [])) == 1 else "%s [%s]" % (t["name"], p.get("name"))
                    q[name] = {"expr": as_text(src.get("expression") or src.get("query")), "kind": "Loaded table",
                               "table": t["name"], "mode": p.get("mode", "import")}
        params = {}
        for e in self.model.get("expressions", []) or []:
            ex = as_text(e.get("expression"))
            pv = m_param_value(ex)
            kind = "Parameter" if pv is not None else (
                "Function" if re.match(r"(?s)\s*(let\s+\w+\s*=\s*)?\(.*?\)\s*(as\s+\w+\s*)?=>", ex) else "Not loaded / staging")
            if pv is not None:
                params[e["name"]] = pv
            q.setdefault(e["name"], {"expr": ex, "kind": kind, "table": None, "mode": None})
        for name, ex in self.mashup.items():
            pv = m_param_value(ex)
            if pv is not None:
                params[name] = pv
            if name not in q:
                kind = "Parameter" if pv is not None else (
                    "Function" if re.match(r"(?s)\s*\(.*?\)\s*(as\s+\w+\s*)?=>", ex) else
                    ("Loaded table" if name in self.tindex else "Not loaded / staging"))
                q[name] = {"expr": ex, "kind": kind, "table": name if name in self.tindex else None, "mode": None}
        self.params = params
        self.queries = q
        names = list(q.keys())
        for name, d in q.items():
            d["an"] = m_analyze(d["expr"], names, params, name) if d["kind"] != "Parameter" else \
                {"sources": [], "steps": [], "flags": Counter(), "merges": [], "appends": [], "refs": set(), "native_sql": [], "nav": []}
            for ns in d["an"]["native_sql"]:
                ns["an"] = SqlAnalysis(ns["sql"], SQL_DIALECT.get((ns["src"] or {}).get("function")))
        # physical database objects per query (navigation + native SQL)
        self.query_objects = {}
        for name, d in q.items():
            objs = []
            dbs = [s_ for s_ in d["an"]["sources"] if s_["function"] in DB_CONNECTORS or "Database" in s_["function"]]
            first = dbs[0] if dbs else (d["an"]["sources"][0] if d["an"]["sources"] else {})
            for nv in d["an"]["nav"]:
                objs.append({"query": name, "connector": first.get("connector", ""), "server": first.get("location", ""),
                             "database": nv["database"] or first.get("database", ""), "schema": nv["schema"],
                             "object": nv["object"], "kind": nv["kind"], "how": "Navigation (query can fold)", "alias": ""})
            for ns in d["an"]["native_sql"]:
                src = ns["src"] or {}
                for t in ns["an"].tables:
                    if t["kind"] in ("CTE",):
                        continue
                    objs.append({"query": name, "connector": src.get("connector", ""), "server": t["server"] or src.get("location", ""),
                                 "database": t["database"] or src.get("database", ""), "schema": t["schema"], "object": t["object"],
                                 "kind": t["kind"], "how": "Native SQL - %s (%s)" % ({",": "FROM (comma join)"}.get(t["join"], t["join"] or "FROM"), t["block"]), "alias": t["alias"],
                                 "hints": t.get("hints", "")})
                for pr in ns["an"].procs:
                    objs.append({"query": name, "connector": src.get("connector", ""), "server": src.get("location", ""),
                                 "database": src.get("database", ""), "schema": ".".join(pr.split(".")[:-1]), "object": pr.split(".")[-1],
                                 "kind": "Stored procedure", "how": "Native SQL - EXEC", "alias": ""})
            self.query_objects[name] = objs
        # resolve upstream sources through query references
        def upstream(n, seen=None):
            seen = seen or set()
            if n in seen or n not in q:
                return []
            seen.add(n)
            out = list(q[n]["an"]["sources"])
            for r in q[n]["an"]["refs"]:
                out += upstream(r, seen)
            return out
        self.upstream = {n: upstream(n) for n in q}

        def upstream_objs(n, seen=None):
            seen = seen or set()
            if n in seen or n not in q:
                return []
            seen.add(n)
            out = list(self.query_objects.get(n, []))
            for r in q[n]["an"]["refs"]:
                out += upstream_objs(r, seen)
            return out
        self.table_objects = {}
        for n, d in q.items():
            if d.get("table"):
                self.table_objects.setdefault(d["table"], []).extend(upstream_objs(n))
        self.table_sources = {}
        for n, d in q.items():
            if d.get("table"):
                self.table_sources.setdefault(d["table"], []).extend(self.upstream[n])

    # ---------------------------------------------------------------- DAX
    def analyze_dax(self):
        for m in self.measures:
            m["an"] = dax_analyze(m["expression"], self.mnames, self.table_cols, m.get("table"), True)
        # dependency graph
        self.mdeps = {m["name"]: m["an"]["meas_refs"] for m in self.measures}
        self.mrev = defaultdict(set)
        for a, deps in self.mdeps.items():
            for d in deps:
                self.mrev[d].add(a)

        def closure(n, stack=()):
            if n in stack:
                return set(), 0
            deps, depth = set(), 0
            for d in self.mdeps.get(n, ()):
                sub, sd = closure(d, stack + (n,))
                deps |= {d} | sub
                depth = max(depth, sd + 1)
            return deps, depth
        for m in self.measures:
            allm, depth = closure(m["name"])
            m["all_deps"], m["dep_depth"] = allm, depth
            cols = set(m["an"]["col_refs"])
            for d in allm:
                if d in self.mindex:
                    cols |= self.mindex[d]["an"]["col_refs"]
            m["lineage_cols"] = cols
        self.calc_cols = []
        for t in self.model.get("tables", []) or []:
            for c in t.get("columns", []) or []:
                if c.get("type") == "calculated" or (c.get("expression") and c.get("type") not in ("calculatedTableColumn",)):
                    if not self.opts.include_auto_date and is_auto_date(t["name"]):
                        continue
                    an = dax_analyze(as_text(c.get("expression")), self.mnames, self.table_cols, t["name"], False)
                    self.calc_cols.append((t, c, an))
        self.calc_items = []
        for t in self.model.get("tables", []) or []:
            for ci in (t.get("calculationGroup") or {}).get("calculationItems", []) or []:
                self.calc_items.append((t, ci, dax_analyze(as_text(ci.get("expression")), self.mnames, self.table_cols, t["name"])))
        self.rls = []
        for r in self.model.get("roles", []) or []:
            for tp in r.get("tablePermissions", []) or []:
                fx = as_text(tp.get("filterExpression"))
                self.rls.append((r, tp, dax_analyze(fx, self.mnames, self.table_cols, tp.get("name"))))
        # used-elsewhere references
        self.dax_col_refs = set()
        for m in self.measures:
            self.dax_col_refs |= m["an"]["col_refs"]
        for _t, _c, an in self.calc_cols + self.calc_items + [(None, None, x[2]) for x in self.rls]:
            self.dax_col_refs |= an["col_refs"]
        self.dax_meas_refs = set()
        for _t, _c, an in self.calc_cols + self.calc_items + [(None, None, x[2]) for x in self.rls]:
            self.dax_meas_refs |= an["meas_refs"]
        for m in self.measures:
            self.dax_meas_refs |= m["an"]["meas_refs"]

    # ---------------------------------------------------------------- report
    def hier_col(self, entity, hierarchy, level):
        t = self.tindex.get(entity) or {}
        for h in t.get("hierarchies", []) or []:
            if h.get("name") == hierarchy:
                for l in h.get("levels", []):
                    if l.get("name") == level:
                        return l.get("column")
        return level

    def field_key(self, fi):
        """Returns ('M', name) / ('C', table, col) usage key."""
        k = fi.get("kind")
        if k == "Measure" or (fi.get("prop") in self.mnames and k not in ("Column", "Aggregation", "HierarchyLevel")):
            return ("M", fi.get("prop"))
        if k in ("Column", "Aggregation"):
            return ("C", fi.get("entity"), fi.get("prop"))
        if k == "HierarchyLevel":
            return ("C", fi.get("entity"), self.hier_col(fi.get("entity"), fi.get("hierarchy"), fi.get("level")))
        return None

    def analyze_report(self):
        self.used_measures, self.used_cols = Counter(), Counter()
        self.visual_rows, self.field_rows, self.filter_rows, self.vis_list = [], [], [], []
        if not self.report:
            return
        rep = self.report
        all_filters = list(rep.get("filters", []))
        bookmark_names = {b["name"]: b["displayName"] for b in rep.get("bookmarks", [])}
        page_names = {p["name"]: p["displayName"] for p in rep.get("pages", [])}
        self.bookmark_triggers = defaultdict(list)
        custom = set(rep.get("custom_visuals") or [])
        for p in rep.get("pages", []):
            all_filters += p["filters"]
            vis = [v for v in p["visuals"] if not v["is_group"]]
            groups = {v["name"]: v for v in p["visuals"] if v["is_group"]}
            # overlaps
            overlaps = defaultdict(list)
            data_vis = [v for v in vis if v["type"] not in DECORATIVE]
            for i, a in enumerate(data_vis):
                for b in data_vis[i + 1:]:
                    ix = max(0, min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]))
                    iy = max(0, min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]))
                    smaller = min(a["w"] * a["h"], b["w"] * b["h"]) or 1
                    if ix * iy / smaller > 0.3:
                        overlaps[a["name"]].append(b)
                        overlaps[b["name"]].append(a)
            p["n_custom_inter"] = len(p.get("interactions") or [])
            for v in vis:
                hidden = v["hidden"] or (v["parent"] in groups and groups[v["parent"]]["hidden"])
                label = v["title"] or vname(v["type"])
                all_filters += v["filters"]
                score, why = 1.0, []
                data_fields = [f for f in v["fields"]]
                meas_used, cols_used = [], []
                for f in data_fields:
                    key = self.field_key(f)
                    if key and key[0] == "M":
                        self.used_measures[key[1]] += 1
                        meas_used.append(key[1])
                    elif key:
                        self.used_cols[(key[1], key[2])] += 1
                        cols_used.append(key)
                    self.field_rows.append({"Page": p["displayName"], "Visual": label, "Visual type": vname(v["type"]),
                                            "Role (well)": f.get("role"), "Field": f.get("text"),
                                            "Display name": f.get("display") or "",
                                            "Field kind": "Measure" if key and key[0] == "M" else f.get("kind"),
                                            "Aggregation": f.get("agg") or ""})
                # filters usage
                for fl in v["filters"]:
                    key = self.field_key(fl["fi"])
                    if key and key[0] == "M":
                        self.used_measures[key[1]] += 1
                    elif key:
                        self.used_cols[(key[1], key[2])] += 1
                n = len(data_fields)
                if n > 2:
                    score += 0.5 * (n - 2)
                    why.append("%d fields" % n)
                mscore = 0
                for mn in set(meas_used):
                    mm = self.mindex.get(mn)
                    if mm:
                        mscore += max(0, mm["an"]["score"] - 2) * 0.3
                if mscore:
                    score += min(mscore, 6)
                    hi = [mn for mn in set(meas_used) if self.mindex.get(mn) and self.mindex[mn]["an"]["level"] >= 4]
                    if hi:
                        why.append("complex measures: " + ", ".join("[%s]" % x for x in hi[:4]))
                work = []
                vf = [f for f in v["filters"] if f["condition"]]
                for f in vf:
                    if f["kind"] == "Measure" or f["prop"] in self.mnames:
                        score += 2
                        work.append("Measure used as visual filter: %s %s" % (f["field"], short(f["condition"], 80)))
                    elif "Top N" in f["type"] or "TOP " in f["condition"]:
                        score += 2
                        work.append("Top N filter: " + short(f["condition"], 90))
                    else:
                        score += 1
                if vf:
                    why.append("%d visual-level filter(s)" % len(vf))
                for f in vf:
                    if f["entity"] in self.calcgroup_tables:
                        score += 2
                        work.append("Calculation group item forced by visual filter: " + short(f["condition"], 90))
                    elif f["entity"] in self.fieldparam_tables:
                        score += 1
                        work.append("Field parameter fixed by visual filter: " + short(f["condition"], 90))
                    elif f["entity"] in self.disconnected:
                        score += 1
                        work.append("Filter on disconnected table (logic handled in measures): " + short(f["condition"], 90))
                for obj in (v["objects"], v["vcobjects"]):
                    sj = json.dumps(obj)
                    for mm in re.finditer(r'"Measure":\s*\{"Expression":\s*\{"SourceRef":\s*\{"(?:Entity|Source)":\s*"[^"]*"\}\},\s*"Property":\s*"((?:[^"\\]|\\.)*)"', sj):
                        self.used_measures[json.loads('"%s"' % mm.group(1))] += 1
                    for mm in re.finditer(r'"Column":\s*\{"Expression":\s*\{"SourceRef":\s*\{"Entity":\s*"((?:[^"\\]|\\.)*)"\}\},\s*"Property":\s*"((?:[^"\\]|\\.)*)"', sj):
                        self.used_cols[(json.loads('"%s"' % mm.group(1)), json.loads('"%s"' % mm.group(2)))] += 1
                cf = self.cond_format(v["objects"])
                if cf:
                    score += 1.5 * min(len(cf), 4)
                    work.append("Conditional formatting / data-bound formatting: " + "; ".join(cf[:4]) + (" \u2026" if len(cf) > 4 else ""))
                dynp = self.cond_format(v["vcobjects"])
                if v["dynamic_title"] or dynp:
                    score += 1
                    work.append("Dynamic title/format bound to field: " + (v["title"] if v["dynamic_title"] else "; ".join(dynp[:3])))
                if v["type"] in ("scriptVisual", "pythonVisual"):
                    score += 3
                    work.append("R/Python script visual (needs gateway/personal mode; no cross-filter out)")
                elif v["type"] in custom or v["type"] not in STANDARD:
                    score += 2
                    work.append("Custom visual (%s)" % vname(v["type"]))
                if hidden:
                    score += 1.5
                    work.append("Hidden by default (shown via bookmark/selection pane)")
                if overlaps.get(v["name"]):
                    score += 1
                    work.append("Overlaps with: " + ", ".join((o["title"] or vname(o["type"])) for o in overlaps[v["name"]][:3]) +
                                " (layered/toggled design)")
                ents = {f.get("entity") for f in data_fields}
                if ents & self.fieldparam_tables:
                    score += 2
                    work.append("Field parameter (dynamic axis/measure switching): " + ", ".join(sorted(ents & self.fieldparam_tables)))
                if ents & self.calcgroup_tables:
                    score += 2
                    work.append("Calculation group: " + ", ".join(sorted(ents & self.calcgroup_tables)))
                if v["type"] in SLICERS and ents & (self.disconnected | self.whatif_tables):
                    score += 1.5
                    work.append("Slicer on disconnected/what-if table (drives measures via SELECTEDVALUE)")
                vc = [f for f in data_fields if f.get("kind") == "VisualCalc"]
                if vc:
                    score += 2 * len(vc)
                    work.append("Visual calculation(s): " + "; ".join(f["text"] for f in vc[:3]))
                if any(f.get("kind") == "HierarchyLevel" or f.get("auto_date") for f in data_fields) and \
                        len([f for f in data_fields if f.get("kind") in ("HierarchyLevel",) or f.get("auto_date")]) > 1:
                    score += 0.5
                    why.append("drill-down hierarchy")
                if v["sync"]:
                    score += 1
                    work.append("Synced slicer (group '%s')" % (v["sync"].get("groupName") or ""))
                if any(str(f.get("role", "")).lower() in ("smallmultiple", "small multiples") for f in data_fields):
                    score += 1
                    why.append("small multiples")
                tooltip = literal_of(obj_prop(v["vcobjects"], "visualTooltip", "type")) or literal_of(obj_prop(v["objects"], "tooltips", "type"))
                if tooltip and tooltip.lower() == "reportpage":
                    score += 1
                    work.append("Report-page tooltip")
                if v["link"]:
                    tgt = v["link"]["target"]
                    if v["link"]["type"] == "Bookmark":
                        self.bookmark_triggers[tgt].append(label)
                        tgt = bookmark_names.get(tgt, tgt)
                    elif tgt in page_names:
                        tgt = page_names[tgt]
                    work.append("Action: %s \u2192 %s" % (v["link"]["type"], tgt or ""))
                if v["type"] in DECORATIVE and not data_fields:
                    score = 0.5 if not work else score
                lvl, lab = level_from_score(score, (2, 4, 7, 11))
                logic = self.visual_logic(v, data_fields, vf)
                row = OrderedDict([
                    ("Page", p["displayName"]), ("Visual", label), ("Type", vname(v["type"])),
                    ("Hidden", "Yes" if hidden else ""), ("Fields", len(data_fields)),
                    ("Measures used", ", ".join("[%s]" % x for x in dict.fromkeys(meas_used))),
                    ("Columns used", ", ".join("%s[%s]" % (q_table(c[1]), c[2]) for c in dict.fromkeys(cols_used))),
                    ("Logic summary", logic), ("Visual filters", len(vf)),
                    ("Slicer selection", v["slicer_state"]),
                    ("Workarounds / techniques", "\n".join(work)),
                    ("Position (x,y,w,h)", "%d,%d,%d,%d" % (v["x"], v["y"], v["w"], v["h"])),
                ])
                if not self.opts.no_visual_rating:
                    row["Complexity score"] = round(score, 1)
                    row["Complexity"] = "%s %s" % (stars(lvl), lab)
                    row["Why"] = "; ".join(why)
                self.visual_rows.append(row)
                self.vis_list.append((p, v, score, lvl, work))
        self.all_filters = all_filters
        for b in rep.get("bookmarks", []):
            b["triggered_by"] = ", ".join(self.bookmark_triggers.get(b["name"], []))
            b["page"] = page_names.get(b["page"], ("(page not found: %s)" % b["page"]) if b["page"] else "")
        for f in rep.get("filters", []):
            key = self.field_key(f["fi"])
            if key and key[0] == "M":
                self.used_measures[key[1]] += 1
            elif key:
                self.used_cols[(key[1], key[2])] += 1
        for p in rep.get("pages", []):
            for f in p["filters"]:
                key = self.field_key(f["fi"])
                if key and key[0] == "M":
                    self.used_measures[key[1]] += 1
                elif key:
                    self.used_cols[(key[1], key[2])] += 1

    @staticmethod
    def cond_format(objects):
        out = []
        if not isinstance(objects, dict):
            return out
        for obj, entries in objects.items():
            for e in entries or []:
                for prop, val in ((e or {}).get("properties") or {}).items():
                    if obj == "general" and prop in ("filter", "selfFilter"):
                        continue   # slicer saved state, reported separately
                    s = json.dumps(val)
                    if any(k in s for k in ('"Measure"', '"Aggregation"', '"Conditional"', '"FillRule"', '"Column"')):
                        kind = "rules" if ('"Conditional"' in s or '"FillRule"' in s) else "field value"
                        fld = re.search(r'"Property":\s*"([^"]+)"', s)
                        out.append("%s.%s (%s%s)" % (obj, prop, kind, (": " + fld.group(1)) if fld else ""))
        return list(dict.fromkeys(out))

    def visual_logic(self, v, fields, vf):
        if v["type"] in ("textbox", "image", "shape", "basicShape") and not fields:
            return "Decorative / static content"
        if v["type"] == "actionButton" and not fields:
            return "Navigation / action button"
        vals = [f["text"] for f in fields if (self.field_key(f) or ("",))[0] == "M" or f.get("kind") in ("Aggregation", "VisualCalc")]
        dims = [f["text"] for f in fields if f not in [] and f["text"] not in vals]
        parts = []
        if v["type"] in SLICERS:
            parts.append("Slicer on " + ", ".join(dims or vals))
        else:
            if vals:
                parts.append("Shows " + ", ".join(vals[:6]) + (" \u2026" if len(vals) > 6 else ""))
            if dims:
                parts.append("by " + ", ".join(dims[:6]) + (" \u2026" if len(dims) > 6 else ""))
        if vf:
            parts.append("where " + " AND ".join(short(f["condition"], 80) for f in vf[:3]))
        return " ".join(parts)

    # ---------------------------------------------------------------- sections: model
    def model_sections(self):
        R = self.red
        # --- Data sources
        src_rows = []
        seen = set()
        for qn, d in self.queries.items():
            for s in d["an"]["sources"]:
                key = (s["connector"], s["location"], s["database"], qn)
                if key in seen:
                    continue
                seen.add(key)
                src_rows.append(OrderedDict([("Query", qn), ("Loaded to table", d.get("table") or ""),
                                             ("Connector", s["connector"]), ("M function", s["function"]),
                                             ("Server / path / URL", R(s["location"], "source")),
                                             ("Database", R(s["database"], "db")),
                                             ("Storage mode", d.get("mode") or ""),
                                             ("Native SQL", "Yes" if d["an"]["native_sql"] else "")]))
        for ds in self.model.get("dataSources", []) or []:
            if not (ds.get("connectionString") or ds.get("connectionDetails")):
                continue
            src_rows.append(OrderedDict([("Query", "(legacy data source) " + str(ds.get("name"))), ("Loaded to table", ""),
                                         ("Connector", "Provider data source" if ds.get("type") in (None, "", 1, "structured") else str(ds.get("type"))), ("M function", ""),
                                         ("Server / path / URL", R(mask_secrets(str(ds.get("connectionString") or ds.get("connectionDetails") or "")), "source")),
                                         ("Database", ""), ("Storage mode", ""), ("Native SQL", "")]))
        if self.meta.get("connection") and (self.meta["connection"].get("type") or self.meta["connection"].get("string")):
            c = self.meta["connection"]
            src_rows.append(OrderedDict([("Query", "(report connection)"), ("Loaded to table", ""),
                                         ("Connector", str(c.get("type"))), ("M function", ""),
                                         ("Server / path / URL", R(c.get("string", ""), "source")),
                                         ("Database", R(str(c.get("dataset") or ""), "db")), ("Storage mode", "Live connection"),
                                         ("Native SQL", "")]))
        self.src_rows = src_rows
        self.add("sources", "Data sources", "Data & Power Query",
                 "Every physical source found in Power Query (M), resolved through parameters and query references.",
                 src_rows)
        # --- Parameters
        prow = [OrderedDict([("Parameter", k), ("Current value", R(v, "value"))]) for k, v in self.params.items()]
        if prow:
            self.add("parameters", "Power Query parameters", "Data & Power Query",
                     "Parameters (IsParameterQuery = true) - typically used for environment switching or incremental refresh.", prow)
        # --- Queries
        qrows = []
        for qn, d in self.queries.items():
            an = d["an"]
            qrows.append(OrderedDict([
                ("Query", qn), ("Kind", d["kind"]), ("Loads to table", d.get("table") or ""),
                ("Storage mode", d.get("mode") or ""),
                ("Sources", "; ".join(sorted({"%s: %s" % (s["connector"], R(s["location"], "source")) for s in self.upstream.get(qn, [])}))),
                ("References queries", ", ".join(sorted(an["refs"]))),
                ("Steps", len(an["steps"])),
                ("Transformations", ", ".join("%s x%d" % (k, v) if v > 1 else k for k, v in an["flags"].items())),
                ("Applied steps", "\n".join(an["steps"])),
                ("Database objects", ", ".join(dict.fromkeys(".".join(x for x in (o["schema"], o["object"]) if x) for o in self.query_objects.get(qn, [])))),
                ("Native SQL", "\n\n".join(ns["sql"] for ns in an["native_sql"])),
                ("M code", mask_secrets(d["expr"])),
            ]))
        self.add("queries", "Power Query (M) queries", "Data & Power Query",
                 "All queries with their applied steps, transformations, native SQL and full M code.",
                 qrows, code=("Applied steps", "Native SQL", "M code"))
        self.sql_sections()
        # --- Tables
        trows = []
        for t in self.tables:
            parts = t.get("partitions", []) or []
            modes = sorted({p.get("mode", "import") for p in parts}) or ["-"]
            ptypes = sorted({(p.get("source") or {}).get("type", "m") for p in parts})
            calc_expr = "\n".join(as_text((p.get("source") or {}).get("expression")) for p in parts
                                  if (p.get("source") or {}).get("type") == "calculated")
            srcs = sorted({"%s: %s" % (s["connector"], R(s["location"], "source")) for s in self.table_sources.get(t["name"], [])})
            cols = t.get("columns", []) or []
            st = self.meta.get("stats") or {}
            size = sum((st.get((t["name"], c.get("name"))) or {}).get("DataSize", 0) or 0 for c in cols) if st else None
            trows.append(OrderedDict([
                ("Table", t["name"]), ("Role", self.table_role(t["name"])),
                ("Storage mode", ", ".join(modes)), ("Partition type", ", ".join(ptypes)),
                ("Columns", len(cols)), ("Calculated columns", len([c for c in cols if c.get("type") == "calculated"])),
                ("Measures", len(t.get("measures", []) or [])), ("Hierarchies", len(t.get("hierarchies", []) or [])),
                ("Hidden", "Yes" if t.get("isHidden") else ""), ("Source(s)", "\n".join(srcs)),
                ("Source objects", ", ".join(dict.fromkeys(".".join(x for x in (o["schema"], o["object"]) if x)
                                                           for o in self.table_objects.get(t["name"], []) if o["kind"] != "Derived table (subquery)"))),
                ("Description", t.get("description") or ""),
                ("Calculated table DAX", calc_expr),
            ] + ([("Data size (KB)", round(size / 1024, 1))] if size is not None else [])))
        self.add("tables", "Tables", "Semantic model",
                 "Tables with their role in the star schema, storage mode and upstream source.", trows,
                 code=("Calculated table DAX",))
        # --- Columns
        crows = []
        st = self.meta.get("stats") or {}
        for t in self.tables:
            for c in t.get("columns", []) or []:
                if c.get("type") == "rowNumber":
                    continue
                key = (t["name"], c.get("name"))
                row = OrderedDict([
                    ("Table", t["name"]), ("Column", c.get("name")),
                    ("Type", {"calculated": "Calculated (DAX)", "calculatedTableColumn": "Calc-table column"}.get(c.get("type"), "Data")),
                    ("Data type", c.get("dataType") or ""), ("Source column", c.get("sourceColumn") or ""),
                    ("Hidden", "Yes" if c.get("isHidden") else ""), ("Format", c.get("formatString") or ""),
                    ("Sort by", c.get("sortByColumn") or ""), ("Summarize by", c.get("summarizeBy") or ""),
                    ("Data category", c.get("dataCategory") or ""), ("Display folder", c.get("displayFolder") or ""),
                    ("Used in visuals/filters", self.used_cols.get(key, 0)),
                    ("Description", c.get("description") or ""),
                    ("DAX expression", as_text(c.get("expression")) if c.get("type") == "calculated" else ""),
                ])
                if st and key in st:
                    row["Cardinality"] = st[key].get("Cardinality")
                    row["Size (KB)"] = round((st[key].get("DataSize") or 0) / 1024, 1)
                crows.append(row)
        self.add("columns", "Columns", "Semantic model", "All columns incl. calculated columns and their DAX.", crows,
                 code=("DAX expression",))
        # --- Measures
        mrows = []
        for m in self.measures:
            an = m["an"]
            upstream = sorted({t for t, _c in m["lineage_cols"] if t and t != "?"})
            srcs = sorted({"%s: %s" % (s["connector"], R(s["location"], "source")) for t in upstream for s in self.table_sources.get(t, [])})
            mrows.append(OrderedDict([
                ("Table", m.get("table") or ""), ("Measure", m["name"]), ("Origin", m.get("origin")),
                ("Display folder", m.get("displayFolder") or ""), ("Format", m.get("formatString") or ""),
                ("Hidden", "Yes" if m.get("isHidden") else ""),
                ("Complexity", "%s %s" % (stars(an["level"]), an["label"])), ("Score", an["score"]),
                ("DAX", m["expression"]),
                ("Patterns", "\n".join(an["tags"])),
                ("Depends on measures", ", ".join("[%s]" % x for x in sorted(an["meas_refs"]))),
                ("Dependency depth", m["dep_depth"]),
                ("Used by measures", ", ".join("[%s]" % x for x in sorted(self.mrev.get(m["name"], ())))),
                ("Columns (full lineage)", ", ".join("%s[%s]" % (q_table(t), c) for t, c in sorted(m["lineage_cols"], key=lambda x: (str(x[0]), str(x[1]))))),
                ("Upstream tables", ", ".join(upstream)), ("Upstream sources", "\n".join(srcs)),
                ("Used in visuals/filters", self.used_measures.get(m["name"], 0)),
                ("Performance notes", "\n".join(an["perf"])),
                ("Description", m.get("description") or ""),
            ]))
        self.add("measures", "Measures (DAX)", "Semantic model",
                 "Every measure with complexity rating, detected patterns, dependency chain and source-to-measure lineage.",
                 mrows, code=("DAX",))
        # --- Relationships
        rrows = []
        for r in self.rels:
            fc, tc = r.get("fromCardinality", "many"), r.get("toCardinality", "one")
            card = {"manymany": "Many-to-many (*:*)", "manyone": "Many-to-one (*:1)", "oneone": "One-to-one (1:1)",
                    "onemany": "One-to-many (1:*)"}.get(str(fc) + str(tc), "%s:%s" % (fc, tc))
            both = str(r.get("crossFilteringBehavior", "")).lower() == "bothdirections"
            active = r.get("isActive", True) not in (False, "false", 0)
            used_ur = any("USERELATIONSHIP" in m["an"]["functions"] and r.get("fromColumn") in m["expression"] and r.get("toColumn") in m["expression"] for m in self.measures)
            rrows.append(OrderedDict([
                ("From (many side)", "%s[%s]" % (q_table(r.get("fromTable")), r.get("fromColumn"))),
                ("To (one side)", "%s[%s]" % (q_table(r.get("toTable")), r.get("toColumn"))),
                ("Cardinality", card), ("Cross-filter", "Both" if both else "Single"),
                ("Active", "Yes" if active else "No"),
                ("Activated by USERELATIONSHIP", "Yes" if (not active and used_ur) else ""),
                ("Security filter", r.get("securityFilteringBehavior") or ""),
                ("Join meaning", "Filters flow %s %s" % (
                    "both ways between" if both else "from %s to" % r.get("toTable"),
                    ("%s and %s" % (r.get("fromTable"), r.get("toTable"))) if both else r.get("fromTable"))),
            ]))
            if both:
                self.find("Medium", "Model", "Bi-directional relationship", "%s \u2194 %s" % (r.get("fromTable"), r.get("toTable")),
                          "Use single direction; enable bi-directional only inside specific measures with CROSSFILTER(...,BOTH). "
                          "Bi-directional filters can create ambiguity and slow queries.")
            if card.startswith("Many-to-many"):
                self.find("Medium", "Model", "Many-to-many relationship", "%s - %s" % (r.get("fromTable"), r.get("toTable")),
                          "Validate totals; consider a bridge table with unique keys.")
            if card.startswith("One-to-one"):
                self.find("Low", "Model", "One-to-one relationship", "%s - %s" % (r.get("fromTable"), r.get("toTable")),
                          "Consider merging the two tables in Power Query.")
            if not active and not used_ur:
                self.find("Low", "Model", "Inactive relationship not used by any measure",
                          "%s[%s] \u2192 %s[%s]" % (r.get("fromTable"), r.get("fromColumn"), r.get("toTable"), r.get("toColumn")),
                          "Remove it or document why it exists.")
        self.add("relationships", "Relationships (model joins)", "Joins & logic",
                 "Physical relationships = the joins the engine applies automatically. 'From' is the many side.", rrows)
        # --- Power Query merges
        jrows = []
        for qn, d in self.queries.items():
            for mg in d["an"]["merges"]:
                jrows.append(OrderedDict([("Query", qn), ("Layer", "Power Query"), ("Type", "Merge (%s)" % mg["function"]),
                                          ("Left", mg["left"]), ("Left keys", mg["left_keys"]), ("Right", mg["right"]),
                                          ("Right keys", mg["right_keys"]), ("Join kind", mg["kind"])]))
            for ap in d["an"]["appends"]:
                jrows.append(OrderedDict([("Query", qn), ("Layer", "Power Query"), ("Type", "Append (UNION ALL)"),
                                          ("Left", ", ".join(ap)), ("Left keys", ""), ("Right", ""), ("Right keys", ""),
                                          ("Join kind", "Union")]))
        for qn, d in self.queries.items():
            for ns in d["an"]["native_sql"]:
                for j in ns["an"].joins:
                    jrows.append(OrderedDict([("Query", qn), ("Layer", "Native SQL (database)"), ("Type", j["type"]),
                                              ("Left", j["left"]), ("Left keys", j["keys"]), ("Right", j["right"]),
                                              ("Right keys", ""), ("Join kind", j["condition"])]))
        for m in self.measures:
            jf = sorted(k for k in m["an"]["functions"] if k in JOIN_FUNCS)
            if jf:
                jrows.append(OrderedDict([("Query", "[%s]" % m["name"]), ("Layer", "DAX measure"), ("Type", ", ".join(jf)),
                                          ("Left", m.get("table") or ""), ("Left keys", ""),
                                          ("Right", ", ".join(sorted({t for t, _ in m["an"]["col_refs"] if t and t != "?" and t != m.get("table")}))),
                                          ("Right keys", ""), ("Join kind", "Virtual relationship / lookup")]))
        for t, c, an in self.calc_cols:
            jf = sorted(k for k in an["functions"] if k in JOIN_FUNCS)
            if jf:
                jrows.append(OrderedDict([("Query", "%s[%s]" % (q_table(t["name"]), c.get("name"))), ("Layer", "DAX calc column"),
                                          ("Type", ", ".join(jf)), ("Left", t["name"]), ("Left keys", ""),
                                          ("Right", ", ".join(sorted({x for x, _ in an["col_refs"] if x and x not in ("?", t["name"])}))),
                                          ("Right keys", ""), ("Join kind", "Lookup")]))
        self.add("joins", "Joins in Power Query & DAX", "Joins & logic",
                 "Joins that happen outside model relationships: Power Query merges/appends and DAX lookups / virtual relationships "
                 "(RELATED, LOOKUPVALUE, TREATAS, USERELATIONSHIP, CROSSFILTER, NATURAL*JOIN).", jrows)
        # --- hierarchies
        hrows = [OrderedDict([("Table", t["name"]), ("Hierarchy", h.get("name")),
                              ("Levels", " \u203a ".join("%s (%s)" % (l.get("name"), l.get("column")) for l in h.get("levels", [])))])
                 for t in self.tables for h in t.get("hierarchies", []) or []]
        if hrows:
            self.add("hierarchies", "Hierarchies", "Semantic model", "User-defined drill hierarchies.", hrows)
        # --- calc groups
        cgrows = [OrderedDict([("Calculation group", t["name"]), ("Item", ci.get("name")), ("Ordinal", ci.get("ordinal")),
                               ("Precedence", (t.get("calculationGroup") or {}).get("precedence")),
                               ("Complexity", "%s %s" % (stars(an["level"]), an["label"])), ("DAX", as_text(ci.get("expression")))])
                  for t, ci, an in self.calc_items]
        if cgrows:
            self.add("calcgroups", "Calculation groups", "Joins & logic",
                     "Calculation items rewrite measures at query time (SELECTEDMEASURE()).", cgrows, code=("DAX",))
        # --- RLS
        rlsrows = [OrderedDict([("Role", r.get("name")), ("Permission", r.get("modelPermission")), ("Table", tp.get("name")),
                                ("Members (in file)", ", ".join(x for x in (r.get("members") or []) if x)),
                                ("User-aware", "Yes" if any(k in an["functions"] for k in ("USERPRINCIPALNAME", "USERNAME", "USEROBJECTID", "CUSTOMDATA")) else ""),
                                ("Filter DAX", as_text(tp.get("filterExpression")))])
                   for r, tp, an in self.rls]
        for r in self.model.get("roles", []) or []:
            if not r.get("tablePermissions"):
                rlsrows.append(OrderedDict([("Role", r.get("name")), ("Permission", r.get("modelPermission")), ("Table", "(none)"),
                                            ("Members (in file)", ""), ("User-aware", ""), ("Filter DAX", "")]))
        if rlsrows:
            self.add("rls", "Row-level security (roles)", "Joins & logic", "Security roles and their DAX row filters.",
                     rlsrows, code=("Filter DAX",))

    def sql_sections(self):
        R = self.red
        orows = []
        for qn, objs in self.query_objects.items():
            for o in objs:
                orows.append(OrderedDict([("Query", qn), ("Loads to table", self.queries[qn].get("table") or ""),
                                          ("Connector", o["connector"]), ("Server", R(o["server"], "source")),
                                          ("Database", R(o["database"], "db")), ("Schema", o["schema"]), ("Object", o["object"]),
                                          ("Object type", o["kind"]), ("Alias", o["alias"]), ("Accessed via", o["how"]),
                                          ("Table hints", o.get("hints", ""))]))
        if orows:
            self.add("db_objects", "Source database objects (schema / table)", "Data & Power Query",
                     "Every database object (schema.table / view / procedure / Excel sheet) read by Power Query - from navigation "
                     "steps in Transform Data and from the FROM/JOIN clauses of native SQL.", orows)
        srows, jrows, crows, frows = [], [], [], []
        for qn, d in self.queries.items():
            for i, ns in enumerate(d["an"]["native_sql"], 1):
                a, src = ns["an"], ns["src"] or {}
                label = qn if len(d["an"]["native_sql"]) == 1 else "%s (#%d)" % (qn, i)
                phys = [t for t in a.tables if t["kind"] not in ("CTE",)]
                srows.append(OrderedDict([
                    ("Query", label), ("Loads to table", d.get("table") or ""), ("Connector", src.get("connector", "")),
                    ("Server", R(src.get("location", ""), "source")), ("Database", R(src.get("database", ""), "db")),
                    ("Passed via", ns["via"]), ("Statement(s)", ", ".join(dict.fromkeys(a.statements))),
                    ("Complexity", "%s %s" % (stars(a.level), a.label)), ("Score", a.score),
                    ("Logic summary", a.summary()),
                    ("Tables / views", ", ".join(dict.fromkeys(t["name"] for t in phys))),
                    ("Joins", len(a.joins)), ("CTEs", ", ".join(a.ctes)), ("Subqueries", a.subqueries),
                    ("Output columns", len(a.columns)),
                    ("Filters (WHERE / HAVING)", "\n".join("[%s] %s: %s" % (f["block"], f["type"], f["condition"]) for f in a.filters)),
                    ("Group by", "\n".join(a.group_by)), ("Order by", ", ".join(a.order_by)),
                    ("Set operations", ", ".join(a.setops)), ("CASE expressions", a.case_count),
                    ("Window functions", a.window_count),
                    ("Functions used", ", ".join("%s x%d" % (k, v) if v > 1 else k for k, v in a.functions.most_common(25))),
                    ("Parameters / dynamic parts", "\n".join(list(dict.fromkeys(ns["params"] + a.params)))),
                    ("Issues", "\n".join("[%s] %s" % x for x in a.issues)),
                    ("SQL (formatted)", format_sql(ns["sql"], SQL_DIALECT.get(src.get("function")))),
                ]))
                for j in a.joins:
                    jrows.append(OrderedDict([("Query", label), ("Where in SQL", j["block"]), ("Join type", j["type"]),
                                              ("Left side", j["left"]), ("Right side", j["right"]), ("Join keys", j["keys"]),
                                              ("Full ON condition", j["condition"])]))
                for c in a.columns:
                    base = []
                    for s_ in [x.strip() for x in c["sources"].split(",") if x.strip()]:
                        base += a.base_sources(s_)
                    crows.append(OrderedDict([("Query", label), ("Output column", c["name"]), ("Logic type", c["kind"]),
                                              ("SQL expression", c["expression"]), ("Direct source", c["sources"]),
                                              ("Base table column(s)", ", ".join(dict.fromkeys(base)))]))
                for f in a.filters:
                    frows.append(OrderedDict([("Query", label), ("Where in SQL", f["block"]), ("Clause", f["type"]),
                                              ("Condition", f["condition"])]))
                pvals = [u.split(" = ", 1)[1] for u in ns["params"] if " = " in u]
                a.issues = [x for x in a.issues if not (x[1].startswith("Hard-coded date") and any(v and v in x[1] for v in pvals))]
                srows[-1]["Issues"] = "\n".join("[%s] %s" % x for x in a.issues)
                for sev, txt in a.issues:
                    self.find(sev if sev != "Info" else "Info", "SQL", txt, label,
                              "Review the native query (see 'Native SQL queries').")
        self.sql_catalogue()
        if srows:
            self.add("native_sql", "Native SQL queries", "Data & Power Query",
                     "Each SQL statement written inside Transform Data (Sql.Database [Query=], Value.NativeQuery, ODBC/OLE DB), "
                     "decomposed into tables, joins, filters, grouping, columns and logic, with a complexity rating and review notes.",
                     srows, code=("SQL (formatted)",))
            self.add("sql_columns", "Native SQL - output columns & lineage", "Data & Power Query",
                     "Every column returned by native SQL: its expression, logic type and the base table columns it comes from "
                     "(resolved through CTEs and derived tables).", crows)
            if jrows:
                self.add("sql_joins", "Native SQL - joins", "Joins & logic",
                         "Joins written inside native SQL, with join keys and the full ON condition.", jrows)
            if frows:
                self.add("sql_filters", "Native SQL - filters", "Filters",
                         "WHERE / HAVING / QUALIFY conditions applied in the database before data reaches Power BI.", frows)

    def sql_catalogue(self):
        """One entry per physical table found in native SQL, with every attribute (column) the SQL uses from it."""
        R = self.red
        cat = OrderedDict()

        def entry(db, schema, obj, kind, src):
            k = ((db or "").lower(), (schema or "").lower(), (obj or "").lower())
            if k not in cat:
                cat[k] = {"db": db or "", "schema": schema or "", "object": obj, "kind": kind, "server": src.get("location", ""),
                          "connector": src.get("connector", ""), "queries": [], "aliases": [], "hints": [], "attrs": OrderedDict()}
            return cat[k]

        def add_attr(e, col, usage, qlabel, block, detail, model=None, out=None):
            a = e["attrs"].setdefault(col.lower(), {"name": col, "usage": [], "out": [], "model": [], "queries": [], "blocks": [], "details": []})
            for key, val in (("usage", usage), ("queries", qlabel), ("blocks", block), ("details", detail), ("model", model), ("out", out)):
                if val and val not in a[key]:
                    a[key].append(val)

        for qn, d in self.queries.items():
            mt = self.tindex.get(d.get("table") or "") or {}
            model_by_src = {}
            for c in mt.get("columns", []) or []:
                if c.get("type") not in ("calculated", "rowNumber"):
                    model_by_src[(c.get("sourceColumn") or c.get("name") or "").lower()] = "%s[%s]" % (q_table(mt["name"]), c.get("name"))
            nsl = d["an"]["native_sql"]
            for i, ns in enumerate(nsl, 1):
                a, src = ns["an"], ns["src"] or {}
                label = qn if len(nsl) == 1 else "%s (#%d)" % (qn, i)
                nonphys = set(a.derived_cols) | {c.lower() for c in a.ctes}
                name_map = {}
                for t in a.tables:
                    if t["kind"] == "CTE":
                        continue
                    e = entry(t["database"] or src.get("database", ""), t["schema"], t["object"], t["kind"], src)
                    for key, val in (("queries", label), ("aliases", t["alias"]), ("hints", t.get("hints"))):
                        if val and val not in e[key]:
                            e[key].append(val)
                    name_map.setdefault(t["name"].lower(), e)
                    name_map.setdefault(t["object"].lower(), e)
                for r in a.attr_refs:
                    tl = r["table"].lower()
                    if tl in nonphys or tl.split(".")[-1] in nonphys:
                        continue
                    e = name_map.get(tl) or name_map.get(tl.split(".")[-1])
                    if e is None:
                        if r["table"] == "?":
                            e = entry("", "", "(column not qualified - table unclear)", "Unresolved", src)
                            if label not in e["queries"]:
                                e["queries"].append(label)
                        else:
                            continue
                    model = None
                    if r["usage"] == "Selected" and r.get("out"):
                        model = model_by_src.get(r["out"].lower())
                    add_attr(e, r["column"], r["usage"], label, r["block"], r["detail"], model, r.get("out") if r["usage"] == "Selected" else None)
                # outer output columns -> base table columns (through CTEs / derived tables)
                for c in a.columns:
                    for s_ in [x.strip() for x in c["sources"].split(",") if x.strip()]:
                        direct = c["kind"] == "Direct column" and a.pass_through(s_)
                        for b in a.base_sources(s_):
                            if "." not in b or b.startswith("("):
                                continue
                            tbl, col = b.rsplit(".", 1)
                            e = name_map.get(tbl.lower()) or name_map.get(tbl.lower().split(".")[-1])
                            if e is None:
                                continue
                            add_attr(e, col, "Returned to Power BI" if direct else "Feeds calculated output",
                                     label, c["block"], None, model_by_src.get(c["name"].lower()), c["name"])
                # SELECT * from a single table: the model's columns are the attributes fetched
                has_star = any(r["column"] == "*" for r in a.attr_refs)
                phys = {t["name"].lower() for t in a.tables if t["kind"] != "CTE"}
                if has_star and len(phys) == 1:
                    e = name_map[list(phys)[0]]
                    for c in mt.get("columns", []) or []:
                        if c.get("type") not in ("calculated", "rowNumber"):
                            add_attr(e, c.get("sourceColumn") or c.get("name"), "Selected via SELECT * (taken from model columns)",
                                     label, "Main query", None, "%s[%s]" % (q_table(mt["name"]), c.get("name")))
        rows = []
        for e in cat.values():
            attrs = []
            for a in e["attrs"].values():
                attrs.append(OrderedDict([("Attribute", a["name"]), ("How it is used", ", ".join(a["usage"])),
                                          ("Returned as", ", ".join(a["out"])), ("Lands in model column", ", ".join(a["model"])),
                                          ("Query", ", ".join(a["queries"])), ("Where in SQL", ", ".join(a["blocks"])),
                                          ("Details", "\n".join(a["details"][:6]))]))
            attrs.sort(key=lambda x: (x["Attribute"] == "*", x["Attribute"].lower()))
            rows.append(OrderedDict([
                ("Database", R(e["db"], "db")), ("Schema", e["schema"]), ("Table / view", e["object"]), ("Object type", e["kind"]),
                ("Attributes", len([a for a in attrs if a["Attribute"] != "*"])),
                ("Attribute details", attrs),
                ("Used by queries", ", ".join(e["queries"])), ("Aliases in SQL", ", ".join(e["aliases"])),
                ("Table hints", ", ".join(e["hints"])), ("Connector", e["connector"]), ("Server", R(e["server"], "source")),
            ]))
        rows.sort(key=lambda r: (r["Object type"] == "Unresolved", str(r["Database"]).lower(), r["Schema"].lower(), r["Table / view"].lower()))
        self.sql_catalogue_rows = rows
        if rows:
            self.add("sql_tables", "SQL tables & attributes", "Data & Power Query",
                     "Every distinct table / view referenced in native SQL (across all queries). Expand a table to see each attribute "
                     "(column) the SQL takes from it, how it is used (selected, join key, filter, group by, sort, calculation), "
                     "the name it is returned as and the model column it lands in.", rows)

    # ---------------------------------------------------------------- sections: report
    # ---------------------------------------------------------------- page purpose
    V_KPI = {"card", "cardVisual", "multiRowCard", "kpi", "gauge", "scorecard"}
    V_TREND = {"lineChart", "areaChart", "stackedAreaChart", "hundredPercentStackedAreaChart", "ribbonChart"}
    V_COMBO = {"lineClusteredColumnComboChart", "lineStackedColumnComboChart"}
    V_COMPARE = {"barChart", "clusteredBarChart", "columnChart", "clusteredColumnChart", "hundredPercentStackedBarChart",
                 "hundredPercentStackedColumnChart", "pieChart", "donutChart", "treemap", "funnel"}
    V_TABLE = {"tableEx", "pivotTable", "table", "matrix"}
    V_MAP = {"map", "filledMap", "azureMap", "shapeMap", "esriVisual"}
    V_AI = {"decompositionTreeVisual", "keyDriversVisual", "qnaVisual", "aiNarratives"}
    DATE_RE = re.compile(r"(?i)date|month|year|quarter|week|day|period|time|fiscal|yyyy|mm\b")

    def fname(self, f):
        if f.get("display"):
            return f["display"]
        k = f.get("kind")
        if k == "Aggregation":
            return "%s of %s" % (f.get("agg", "").replace("CountNonNull", "Count").replace("Avg", "Average"), f.get("prop"))
        if k == "HierarchyLevel":
            return f.get("level") or f.get("prop") or f.get("text")
        if k == "VisualCalc":
            return f.get("prop") or "visual calculation"
        return f.get("prop") or f.get("text") or "?"

    def is_value(self, f):
        key = self.field_key(f)
        return (key and key[0] == "M") or f.get("kind") in ("Aggregation", "VisualCalc")

    @staticmethod
    def join_words(items, n=4):
        items = list(dict.fromkeys(i for i in items if i and re.search(r"\w", str(i))))
        if not items:
            return ""
        more = len(items) - n
        items = items[:n]
        txt = items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]
        return txt + (" (+%d more)" % more if more > 0 else "")

    def visual_question(self, v, vals, dims):
        t = v["type"]
        V, D = self.join_words(vals, 3), self.join_words(dims, 2)
        if not vals and not dims:
            return None
        timeish = any(self.DATE_RE.search(d) for d in dims)
        if t in self.V_KPI:
            return "What is the current %s?" % V if V else None
        if t in self.V_TREND or (t in self.V_COMBO and timeish):
            return "How does %s trend over %s?" % (V, D or "time")
        if t in self.V_COMBO:
            return "How do %s compare across %s?" % (V, D)
        if t in self.V_COMPARE:
            if timeish:
                return "How does %s change across %s?" % (V, D)
            return "Which %s has the highest / lowest %s?" % (D, V) if D else "How is %s split?" % V
        if t in self.V_TABLE:
            return "What are the detailed %s figures for each %s?" % (V or "record", D or "row") if V else "Which %s records match the current selection?" % D
        if t in self.V_MAP:
            return "Where (by %s) is %s highest?" % (D or "location", V or "activity")
        if t == "scatterChart":
            return "How do %s relate to each other across %s?" % (V, D or "items")
        if t == "waterfallChart":
            return "What drives the change in %s across %s?" % (V, D)
        if t in self.V_AI:
            return "Which factors (%s) explain %s?" % (D or "dimensions", V or "the result")
        if t in SLICERS:
            return None
        return "What does %s look like by %s?" % (V, D) if V and D else None

    def page_narratives(self):
        rep = self.report
        rows = []
        page_names = {p["name"]: p["displayName"] for p in rep["pages"]}
        bm_names = {b["name"]: b["displayName"] for b in rep.get("bookmarks", [])}
        by_page = defaultdict(list)
        for p, v, sc, lvl, work in self.vis_list:
            by_page[p["name"]].append((v, sc, work))
        rep_filters = [f for f in rep.get("filters", []) if f["condition"]]
        for p in rep["pages"]:
            items = by_page.get(p["name"], [])
            data = [(v, sc, w) for v, sc, w in items if v["type"] not in DECORATIVE and v["type"] not in SLICERS]
            slicers = [v for v, _s, _w in items if v["type"] in SLICERS]
            texts = [v["title"][6:] for v, _s, _w in items if v["type"] == "textbox" and (v["title"] or "").startswith("Text: ")]
            cat = Counter()
            kpis, dims, questions, titles = [], [], [], []
            for v, _sc, _w in data:
                t = v["type"]
                cat["KPI cards" if t in self.V_KPI else "trend charts" if t in self.V_TREND else
                    "comparison charts" if t in self.V_COMPARE | self.V_COMBO else "tables / matrices" if t in self.V_TABLE else
                    "maps" if t in self.V_MAP else "AI / driver visuals" if t in self.V_AI else "other visuals"] += 1
                vals = [self.fname(f) for f in v["fields"] if self.is_value(f)]
                dd = [self.fname(f) for f in v["fields"] if not self.is_value(f) and str(f.get("role", "")).lower() not in ("tooltips", "tooltip")]
                kpis += vals
                dims += dd
                q = self.visual_question(v, vals, dd)
                if q:
                    questions.append(q)
                if v["title"] and not v["title"].startswith("Text: "):
                    titles.append(v["title"].lstrip("\u0192 "))
            kc, dc = Counter(kpis), Counter(dims)
            top_k = [k for k, _ in kc.most_common(6)]
            top_d = [k for k, _ in dc.most_common(6)]
            n = len(data)
            slicer_fields = [self.join_words([self.fname(f) for f in v["fields"]], 2) + (" (synced)" if v["sync"] else "") for v in slicers]
            nav = []
            for v, _s, _w in items:
                if v["link"]:
                    tgt = v["link"]["target"]
                    tgt = bm_names.get(tgt, page_names.get(tgt, tgt))
                    nav.append("%s \u2192 %s" % (v["link"]["type"], tgt) if tgt else v["link"]["type"])
            # ---- purpose
            subj = self.join_words(top_k, 3) or "the data"
            by = (" by " + self.join_words(top_d, 3)) if top_d else ""
            if p["type"] == "Tooltip":
                purpose = "Tooltip page - pops up when users hover over a data point elsewhere, showing %s%s for that point." % (subj, by)
            elif p["type"] == "Drillthrough":
                df = p.get("drill_fields") or [f["field"] for f in p["filters"] if f["level"] == "Drillthrough"]
                purpose = "Drill-through detail page - users right-click a %s on another page and choose 'Drill through' to see %s%s for that item." % (
                    self.join_words([x.split("[")[-1].rstrip("]") for x in df], 3) or "data point", subj, by)
            elif n == 0 and nav:
                purpose = "Landing / navigation page - guides users to the other pages of the report."
            elif n == 0:
                purpose = "Information page (text / images only) - e.g. cover, instructions or definitions."
            elif cat["AI / driver visuals"]:
                purpose = "Root-cause / driver analysis - explains what drives %s%s." % (subj, by)
            elif cat["KPI cards"] >= 3 or (cat["KPI cards"] and cat["KPI cards"] / float(n) >= 0.3):
                purpose = "Executive overview / KPI scorecard - headline %s with supporting breakdowns%s." % (subj, by)
            elif cat["tables / matrices"] / float(n) >= 0.5:
                purpose = "Detailed / operational listing - row-level %s%s for follow-up and export." % (subj, by)
            elif cat["maps"] / float(n) >= 0.34:
                purpose = "Geographic analysis of %s%s." % (subj, by)
            elif cat["trend charts"] / float(n) >= 0.4:
                purpose = "Trend analysis - how %s moves over time%s." % (subj, by)
            else:
                purpose = "Analytical breakdown - compares %s%s." % (subj, by)
            if p["hidden"] and p["type"] == "Standard":
                purpose += " (Hidden page - not visible in the page tabs; reached via buttons/bookmarks or left over.)"
            # ---- description
            parts = []
            parts.append("'%s' is a %s page%s%s." % (p["displayName"], p["type"].lower(), " (hidden)" if p["hidden"] else "",
                                                       (" of %sx%s px" % (int(p.get("width") or 0), int(p.get("height") or 0))) if p.get("width") else ""))
            if texts:
                parts.append("On-page text/heading: \"%s\"." % short(" | ".join(texts), 200))
            if n:
                parts.append("It contains %d data visual(s): %s." % (n, ", ".join("%d %s" % (c, k) for k, c in cat.most_common())))
            if titles:
                parts.append("Visual titles: %s." % self.join_words(titles, 8))
            if top_k:
                parts.append("Main measures shown: %s." % self.join_words(top_k, 8))
                descs = ["%s = %s" % (k, self.mindex[k].get("description")) for k in top_k if k in self.mindex and self.mindex[k].get("description")]
                if descs:
                    parts.append("Business definitions: %s." % "; ".join(short(x, 110) for x in descs[:3]))
            if top_d:
                parts.append("They are broken down by %s." % self.join_words(top_d, 8))
            if slicer_fields:
                parts.append("Users can filter the page with %d slicer(s): %s." % (len(slicer_fields), self.join_words(slicer_fields, 8)))
            pf = [f for f in p["filters"] if f["condition"] and f["level"] == "Page"]
            if pf:
                parts.append("The page is pre-filtered to: %s." % "; ".join(short("%s" % f["condition"], 90) for f in pf[:5]))
            if rep_filters:
                parts.append("Report-wide filters also apply: %s." % "; ".join(short(f["condition"], 90) for f in rep_filters[:4]))
            hidden_f = [f for f in p["filters"] if f["hidden"] and f["condition"]]
            if hidden_f:
                parts.append("Note: %d of these filters are hidden from users." % len(hidden_f))
            if nav:
                parts.append("Interactivity: %s." % self.join_words(nav, 6))
            tip = [v for v, _s, w in items if any("Report-page tooltip" in x for x in w)]
            if tip:
                parts.append("%d visual(s) use a report-page tooltip for extra detail on hover." % len(tip))
            wk = Counter()
            for _v, _s, w in items:
                for x in w:
                    wk[x.split(":")[0].split(" (")[0]] += 1
            wk.pop("Action", None)
            if wk:
                parts.append("Techniques used: %s." % ", ".join("%s (%d)" % (k, c) for k, c in wk.most_common(6)))
            if p.get("n_custom_inter"):
                parts.append("Visual interactions were customised %d time(s) (some visuals do not cross-filter others)." % p["n_custom_inter"])
            rows.append(OrderedDict([
                ("Page", p["displayName"]), ("Page type", p["type"]), ("Purpose", purpose),
                ("Description", " ".join(parts)),
                ("Key questions answered", "\n".join("\u2022 " + q for q in list(dict.fromkeys(questions))[:10])),
                ("Main measures / KPIs", self.join_words(top_k, 10)), ("Breakdowns (dimensions)", self.join_words(top_d, 10)),
                ("User filters (slicers)", ", ".join(slicer_fields)),
                ("Navigation & interactivity", "\n".join(dict.fromkeys(nav))),
            ]))
        self.page_purpose_rows = rows
        self.add("page_purpose", "Page purpose & description", "Report",
                 "What each page is designed for, inferred from its visuals, measures, breakdowns, slicers, filters, headings and "
                 "navigation. Auto-generated from report metadata - review and refine the wording before publishing.", rows)

    def report_sections(self):
        if not self.report:
            return
        rep = self.report
        self.page_narratives()
        prows = []
        vis_by_page = defaultdict(list)
        for p, v, s, lvl, _w in self.vis_list:
            vis_by_page[p["name"]].append((v, s, lvl))
        for p in rep["pages"]:
            vs = vis_by_page.get(p["name"], [])
            data = [x for x in vs if x[0]["type"] not in DECORATIVE]
            row = OrderedDict([
                ("#", p["ordinal"] + 1 if isinstance(p.get("ordinal"), int) else ""), ("Page", p["displayName"]),
                ("Page type", p["type"]), ("Hidden", "Yes" if p["hidden"] else ""),
                ("Size", "%sx%s" % (int(p.get("width") or 0), int(p.get("height") or 0))),
                ("Visuals (data)", len(data)), ("Visuals (decorative)", len(vs) - len(data)),
                ("Page filters", len([f for f in p["filters"] if f["level"] == "Page"])),
                ("Drillthrough fields", ", ".join(p.get("drill_fields") or [f["field"] for f in p["filters"] if f["level"] == "Drillthrough"])),
                ("Customised interactions", p.get("n_custom_inter", 0)),
            ])
            if not self.opts.no_visual_rating and vs:
                avg = sum(x[1] for x in data) / len(data) if data else 0
                lvl, lab = level_from_score(avg + 0.08 * len(data), (2, 4, 7, 11))
                row["Page complexity"] = "%s %s" % (stars(lvl), lab)
            prows.append(row)
            if len(data) > 20:
                self.find("Medium", "Performance", "Page has %d data visuals" % len(data), p["displayName"],
                          "Each visual sends its own query. Aim for < 15-20; use drillthrough, tooltips or bookmarks to split content.")
            if p["hidden"] and p["type"] == "Standard":
                self.find("Low", "Report", "Hidden standard page", p["displayName"],
                          "Hidden pages that are not drillthrough/tooltip targets are often leftovers - remove or document their purpose.")
        self.add("pages", "Report pages", "Report", "Pages with type, size, visual counts and filters.", prows)
        self.add("visuals", "Visuals", "Report",
                 "Every visual with its fields, plain-English logic summary, workarounds/techniques detected and an optional complexity rating.",
                 self.visual_rows, code=("Workarounds / techniques",))
        self.add("visual_fields", "Visual field wells", "Report", "Field-by-field mapping of what is placed in each visual well.",
                 self.field_rows)
        # filters
        frows = []
        order = {"Report": 0, "Page": 1, "Drillthrough": 2, "Visual": 3, "Slicer": 4}
        for f in self.all_filters:
            if f["level"] == "Visual" and not self.opts.all_filters and not f["condition"] and f["howCreated"] == "Auto" \
                    and not f["hidden"] and not f["locked"]:
                continue   # auto-created, no condition -> noise
            notes = []
            if f["inverted"]:
                notes.append("Inverted selection (all except)")
            if f["singleSelect"]:
                notes.append("Single select required")
            frows.append(OrderedDict([("Level", f["level"]), ("Page", f["page"] or "(all pages)"), ("Visual", f["visual"] or ""),
                                      ("Field", f["field"]), ("Field kind", "Measure" if (f["kind"] == "Measure" or f["prop"] in self.mnames) else f["kind"]),
                                      ("Filter type", f["type"]),
                                      ("Condition applied", f["condition"] or "(no condition - filter card only)"),
                                      ("Created", f["howCreated"]), ("Hidden in view", "Yes" if f["hidden"] else ""),
                                      ("Locked", "Yes" if f["locked"] else ""), ("Notes", "; ".join(notes))]))
        for p, v, _s, _l, _w in self.vis_list:
            if v["type"] in SLICERS:
                frows.append(OrderedDict([("Level", "Slicer"), ("Page", p["displayName"]), ("Visual", v["title"] or vname(v["type"])),
                                          ("Field", ", ".join(f["text"] for f in v["fields"])), ("Field kind", "Column"),
                                          ("Filter type", "Slicer" + (" (synced: %s)" % v["sync"].get("groupName") if v["sync"] else "")),
                                          ("Condition applied", v["slicer_state"] or "(no saved selection)"), ("Created", "User"),
                                          ("Hidden in view", "Yes" if v["hidden"] else ""), ("Locked", ""), ("Notes", "")]))
        frows.sort(key=lambda r: (order.get(r["Level"], 9), str(r["Page"]), str(r["Visual"])))
        self.filter_section_rows = frows
        self.add("filters", "Filters (all levels)", "Filters",
                 "Report-level, page-level, drillthrough, visual-level filters and slicers - with the exact condition applied. "
                 "Auto-created empty visual filters are skipped (use --all-filters to include them).", frows)
        for lvl in ("Report", "Page", "Drillthrough", "Visual", "Slicer"):
            sub = [r for r in frows if r["Level"] == lvl]
            if sub:
                self.add("filters_" + lvl.lower(), "%s-level filters" % lvl if lvl != "Slicer" else "Slicers", "Filters",
                         "Filters applied at %s level." % lvl.lower(), sub)
        if rep.get("bookmarks"):
            brows = [OrderedDict([("Bookmark", b["displayName"]), ("Group", b.get("group") or ""), ("Target page", b.get("page") or ""),
                                  ("Captures", b["captures"]),
                                  ("Applies to", "Selected visuals (%d)" % b["selected"] if b["selected"] else "All visuals"),
                                  ("Hidden visuals in state", b["hidden_visuals"]), ("Filters captured", b["filters"]),
                                  ("Triggered by button(s)", b.get("triggered_by") or "")]) for b in rep["bookmarks"]]
            self.add("bookmarks", "Bookmarks", "Report",
                     "Bookmarks and what they toggle - bookmarks that hide/show visuals are a common 'toggle' workaround.", brows)

    # ---------------------------------------------------------------- findings
    def unused_and_findings(self):
        urows = []
        if self.report and self.has_model:
            for m in self.measures:
                if m["origin"] != "Model":
                    continue
                if self.used_measures.get(m["name"]) or m["name"] in self.dax_meas_refs:
                    continue
                urows.append(OrderedDict([("Object type", "Measure"), ("Table", m.get("table")), ("Name", m["name"]),
                                          ("Hidden", "Yes" if m.get("isHidden") else "")]))
            rel_cols = set()
            for r in self.model.get("relationships", []) or []:
                rel_cols.add((r.get("fromTable"), r.get("fromColumn")))
                rel_cols.add((r.get("toTable"), r.get("toColumn")))
            sort_cols = {(t["name"], c.get("sortByColumn")) for t in self.tables for c in t.get("columns", []) or [] if c.get("sortByColumn")}
            hier_cols = {(t["name"], l.get("column")) for t in self.tables for h in t.get("hierarchies", []) or [] for l in h.get("levels", [])}
            for t in self.tables:
                if t["name"] in self.calcgroup_tables | self.fieldparam_tables:
                    continue
                for c in t.get("columns", []) or []:
                    key = (t["name"], c.get("name"))
                    if c.get("type") == "rowNumber" or key in rel_cols or key in sort_cols or key in hier_cols:
                        continue
                    if self.used_cols.get(key) or key in self.dax_col_refs or ("?", c.get("name")) in self.dax_col_refs:
                        continue
                    urows.append(OrderedDict([("Object type", "Column"), ("Table", t["name"]), ("Name", c.get("name")),
                                              ("Hidden", "Yes" if c.get("isHidden") else "")]))
            if urows:
                self.add("unused", "Possibly unused objects", "Insights",
                         "Not used by any visual, filter, relationship, sort-by, hierarchy, measure, calculated column or RLS rule in THIS report. "
                         "If the semantic model is shared, other reports may still use them - verify before deleting.", urows)
                nm = len([u for u in urows if u["Object type"] == "Measure"])
                nc = len(urows) - nm
                self.find("Low", "Model", "%d measures and %d columns look unused" % (nm, nc), "see 'Possibly unused objects'",
                          "Removing unused columns shrinks the model and speeds up refresh (check other reports first).")
        if self.auto_date:
            self.find("Medium", "Model", "Auto date/time is ON (%d hidden date tables)" % len([t for t in self.auto_date if t["name"].startswith("LocalDateTable_")]),
                      "LocalDateTable_*", "Turn off File > Options > Current file > Data load > Auto date/time and use one marked Date table.")
        nofmt = [m["name"] for m in self.measures if not m.get("formatString") and m["origin"] == "Model"]
        if nofmt:
            self.find("Low", "DAX", "%d measures have no format string" % len(nofmt), ", ".join(nofmt[:8]) + (" \u2026" if len(nofmt) > 8 else ""),
                      "Set format strings so every visual shows consistent units.")
        nodesc = [m["name"] for m in self.measures if not m.get("description")]
        if nodesc and self.measures:
            self.find("Info", "Governance", "%d of %d measures have no description" % (len(nodesc), len(self.measures)), "",
                      "Descriptions surface as tooltips in the field list and in Copilot - add business definitions.")
        for m in self.measures:
            an = m["an"]
            if an["level"] >= 5:
                self.find("Medium", "DAX", "Very complex measure (score %s)" % an["score"], "[%s]" % m["name"],
                          "Split into base measures, use VAR/RETURN for readability, add a description of the business rule.")
            for p in an["perf"]:
                self.find("Low", "Performance", p, "[%s]" % m["name"], "Rewrite for better query performance.")
            if m["dep_depth"] >= 5:
                self.find("Low", "DAX", "Deep measure chain (depth %d)" % m["dep_depth"], "[%s]" % m["name"],
                          "Long chains are hard to debug; document the chain (see lineage columns).")
        calc_cols = [(t, c) for t, c, _ in self.calc_cols]
        if len(calc_cols) >= 5:
            self.find("Low", "Model", "%d calculated columns" % len(calc_cols), ", ".join("%s[%s]" % (t["name"], c["name"]) for t, c in calc_cols[:6]),
                      "Where the logic does not need DAX context, push it to Power Query or the source (better compression, faster refresh).")
        for d in sorted(self.disconnected):
            if d in self.whatif_tables:
                continue
            self.find("Info", "Model", "Table has no relationships", d,
                      "Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing.")
        for qn, d in self.queries.items():
            for s in d["an"]["sources"]:
                loc = s.get("location") or ""
                if re.match(r"^[A-Za-z]:\\|^\\\\", loc) or "Users\\" in loc:
                    self.find("Medium", "Data", "Local / network file path in source", qn,
                              "Local paths break scheduled refresh in the Service. Move the file to SharePoint/OneDrive or use a gateway + parameter.")
                if s["function"] in DB_CONNECTORS and "(parameter" not in loc and loc:
                    self.find("Info", "Data", "Server name hard-coded", qn,
                              "Use Power Query parameters for server/database to switch Dev/Test/Prod easily.")
            if d["an"]["native_sql"] and len(d["an"]["steps"]) > 3:
                self.find("Info", "Data", "Power Query steps after a native SQL query", qn,
                          "Steps after a native query usually do not fold back to the database. Keep transformations in the SQL, "
                          "or use Value.NativeQuery(..., [EnableFolding=true]) where the connector supports it.")
            if d["an"]["flags"].get("Table.Buffer"):
                self.find("Info", "Data", "Table.Buffer used", qn, "Only helps in specific scenarios; can increase memory use during refresh.")
        modes = {p.get("mode", "import") for t in self.tables for p in t.get("partitions", []) or []}
        if len({m for m in modes if m in ("import", "directQuery", "dual", "directLake")}) > 1:
            self.find("Info", "Model", "Composite model (%s)" % ", ".join(sorted(modes)), "",
                      "Check relationships between storage modes (limited relationships) and aggregation tables.")
        if self.report:
            hidden_vis = [x for x in self.vis_list if "Hidden by default (shown via bookmark/selection pane)" in x[4]]
            if hidden_vis:
                self.find("Info", "Report", "%d hidden visuals (bookmark toggle pattern)" % len(hidden_vis),
                          ", ".join("%s / %s" % (p["displayName"], v["title"] or vname(v["type"])) for p, v, *_ in hidden_vis[:5]),
                          "Hidden visuals still run queries in some cases and are hard to maintain - consider field parameters or the new button slicer.")
            implicit = [(p, v) for p, v, *_ in self.vis_list if any(f.get("kind") == "Aggregation" for f in v["fields"])]
            if implicit:
                self.find("Low", "DAX", "%d visuals use implicit measures (auto-aggregated columns)" % len(implicit),
                          ", ".join("%s / %s" % (p["displayName"], v["title"] or vname(v["type"])) for p, v in implicit[:5]),
                          "Create explicit measures (e.g. Total X = SUM(T[X])) so logic is reusable, documented and works with calculation groups.")
            customs = sorted({vname(v["type"]) for _p, v, *_ in self.vis_list if v["type"] not in STANDARD})
            if customs:
                self.find("Info", "Governance", "Custom visuals used", ", ".join(customs),
                          "Confirm they are certified / approved by your tenant admin (Admin portal > Organizational visuals).")
            locked = [f for f in self.all_filters if f["hidden"] or f["locked"]]
            if locked:
                self.find("Info", "Report", "%d hidden or locked filters" % len(locked), "see 'Filters (all levels)'",
                          "Hidden filters silently restrict data - make sure they are documented for users.")
            if not self.opts.no_visual_rating:
                for p, v, s, lvl, work in self.vis_list:
                    if lvl >= 5:
                        self.find("Medium", "Report", "Very complex visual (score %.1f)" % s, "%s / %s" % (p["displayName"], v["title"] or vname(v["type"])),
                                  "Simplify: move logic into well-named measures, reduce visual-level filters/conditional rules, document the workaround.")
        sev = {"High": 0, "Medium": 1, "Low": 2, "Info": 3}
        self.findings.sort(key=lambda f: (sev.get(f["Severity"], 9), f["Area"]))
        if self.findings:
            self.add("findings", "Findings & recommendations", "Insights",
                     "Automatic best-practice review with a mitigation for each item.", self.findings)

    # ---------------------------------------------------------------- performance plan
    def perf_plan(self):
        P = []
        st = self.meta.get("stats") or {}
        perf = self.meta.get("perf") or {}

        def add(area, obj, evidence, rec, impact, effort):
            P.append(OrderedDict([("Priority", perf_priority(impact, effort)), ("Area", area), ("Object", obj),
                                  ("What we found", evidence), ("Optimisation technique", rec),
                                  ("Expected impact", impact), ("Effort", effort)]))

        def csize(t, c):
            r = st.get((t, c)) or {}
            return sum((r.get(k) or 0) for k in ("DataSize", "Dictionary", "HashIndex"))

        # ---------------- data source & native SQL
        heavy_sql = []
        for qn, d in self.queries.items():
            for ns in d["an"]["native_sql"]:
                a = ns["an"]
                heavy_sql.append((a.score, qn))
                for sev, txt in a.issues:
                    t = txt.lower()
                    if t.startswith("select *"):
                        add("Data source & native SQL", qn, "SELECT * returns every column of the source table(s)",
                            "List only the columns the model uses (see 'SQL tables & attributes'). Fewer columns = less data over the "
                            "network, faster refresh and a smaller model.", "Medium", "Low")
                    elif "function wrapped around a column" in t:
                        add("Data source & native SQL", qn, txt.split(" - ")[0],
                            "Make the predicate 'sargable': compare the raw column to a range, e.g. YEAR(d)=2024  ->  d >= '2024-01-01' "
                            "AND d < '2025-01-01'. Lets the database use indexes / partition elimination.", "High", "Low")
                    elif "distinct on the outer" in t:
                        add("Data source & native SQL", qn, "SELECT DISTINCT on the final result",
                            "Check the join grain - DISTINCT usually hides a fan-out join. Fix the join and drop DISTINCT (saves a sort).",
                            "Medium", "Low")
                    elif t.startswith("union (without all)"):
                        add("Data source & native SQL", qn, "UNION removes duplicates (extra sort)", "Use UNION ALL when the parts cannot overlap.", "Low", "Low")
                    elif t.startswith("order by"):
                        add("Data source & native SQL", qn, "ORDER BY in an import query", "Remove it - the model does not keep row order.", "Low", "Low")
                    elif "stored procedure" in t or "multi-statement" in t:
                        add("Data source & native SQL", qn, txt.split(" - ")[0],
                            "Stored procedures / temp-table batches never fold and block incremental refresh. Replace with a view or a "
                            "persisted table (or a dataflow) and select from it.", "Medium", "Medium")
                    elif "joins in one query" in t:
                        add("Data source & native SQL", qn, txt.split(" - ")[0],
                            "Materialise the result in the warehouse (indexed view / table) or load dimensions separately and relate them "
                            "in the model (star schema). Make sure every join key is indexed.", "Medium", "Medium")
                for j in a.joins:
                    if re.search(r"\b(CAST|CONVERT|LTRIM|RTRIM|TRIM|UPPER|LOWER|ISNULL|COALESCE|SUBSTRING|LEFT|RIGHT)\s*\(", j["condition"], re.I):
                        add("Data source & native SQL", qn, "Join on a calculated expression: %s" % short(j["condition"], 80),
                            "Join on raw, same-typed, indexed key columns (fix data types at source / add a persisted computed column).",
                            "High", "Medium")
                    if re.search(r"\bOR\b", j["condition"], re.I):
                        add("Data source & native SQL", qn, "OR inside a join condition: %s" % short(j["condition"], 80),
                            "OR in ON clauses usually forces scans; split into UNION ALL of two joins or pre-compute a single key.",
                            "Medium", "Medium")
                for f in a.filters:
                    if re.search(r"LIKE\s+N?'%", f["condition"], re.I):
                        add("Data source & native SQL", qn, "Leading-wildcard LIKE: %s" % short(f["condition"], 80),
                            "LIKE '%x' cannot use an index; filter on a code/flag column instead.", "Medium", "Low")
                if a.subqueries >= 3:
                    add("Data source & native SQL", qn, "%d nested subqueries" % a.subqueries,
                        "Rewrite as CTEs / joins (or a view) and check the execution plan.", "Medium", "Medium")
        for sc, qn in sorted(heavy_sql, reverse=True)[:3]:
            if sc >= 6:
                add("Data source & native SQL", qn, "One of the heaviest native queries (complexity score %.1f)" % sc,
                    "Run it in SSMS / your SQL tool with SET STATISTICS IO, TIME ON and the actual execution plan; add missing "
                    "indexes or move it into a database view owned by the data team.", "Medium", "Medium")
        # ---------------- Power Query / refresh
        func_queries = {n for n, d in self.queries.items() if d["kind"] == "Function"}
        for qn, d in self.queries.items():
            an = d["an"]
            if an["native_sql"] and len(an["steps"]) > 3:
                add("Power Query (refresh)", qn, "%d applied steps after a native SQL query" % (len(an["steps"]) - 2),
                    "Steps after a native query do not fold, so Power BI does the work in memory. Move these transformations into "
                    "the SQL, or use Value.NativeQuery(..., [EnableFolding=true]).", "Medium", "Low")
            if an["merges"]:
                for mg in an["merges"]:
                    add("Power Query (refresh)", qn, "Merge %s with %s (%s join)" % (mg["left"], mg["right"], mg["kind"]),
                        "If both sides come from the same database, do the join in SQL / a view so it folds. If the merge only "
                        "brings in descriptive columns, keep the tables separate and use a model relationship instead.", "Medium", "Medium")
            if an["flags"].get("Table.Buffer"):
                add("Power Query (refresh)", qn, "Table.Buffer used", "Remove unless measured to help - it stops folding and holds the table in memory.", "Low", "Low")
            for fq in func_queries:
                if re.search(r"each\s+(#\"%s\"|%s)\s*\(" % (re.escape(fq), re.escape(fq)), d["expr"] or ""):
                    add("Power Query (refresh)", qn, "Custom function '%s' invoked row by row" % fq,
                        "Row-by-row function calls (often one web/database call per row) are the #1 cause of slow refresh. Replace "
                        "with a single set-based query or a merge.", "High", "Medium")
            if len(an["steps"]) > 30:
                add("Power Query (refresh)", qn, "%d applied steps" % len(an["steps"]),
                    "Consolidate steps (one type-change, one rename) and push logic to the source.", "Low", "Medium")
            for s_ in an["sources"]:
                if s_["connector"] in ("Excel workbook", "CSV / Text", "Folder", "SharePoint folder") and d.get("table"):
                    add("Power Query (refresh)", qn, "File-based source (%s)" % s_["connector"],
                        "Files are parsed in full on every refresh. For large/shared files stage them once in a dataflow or a database table.",
                        "Low", "Medium")
                    break
        has_rr = {"rangestart", "rangeend"} <= {k.lower() for k in self.params}
        facts = [t["name"] for t in self.tables if self.table_role(t["name"]).startswith("Fact")
                 and any(p.get("mode", "import") == "import" for p in t.get("partitions", []) or [])]
        if facts and not has_rr:
            add("Power Query (refresh)", ", ".join(facts[:4]), "Fact table(s) are fully reloaded on every refresh (no RangeStart/RangeEnd parameters)",
                "Configure incremental refresh: add RangeStart/RangeEnd parameters, filter the date column with them (must fold), "
                "then set the policy on the table (e.g. keep 3 years, refresh last 7 days).", "High", "Medium")
        # ---------------- semantic model
        if self.auto_date:
            add("Semantic model", "Auto date/time", "%d hidden auto date tables" % len([t for t in self.auto_date if t["name"].startswith("LocalDateTable_")]),
                "Turn off Auto date/time (Options > Current file > Data load) and use one marked Date table. Saves memory, speeds refresh.",
                "Medium", "Low")
        if st:
            sizes = sorted(((csize(t, c), t, c) for (t, c) in st if t and c and not is_auto_date(t) and not str(c).startswith("RowNumber")), reverse=True)
            total = sum(x[0] for x in sizes) or 1
            self.model_size_mb = total / 1048576.0
            for sz, t, c in sizes[:5]:
                if sz / total >= 0.08 and sz > 512 * 1024:
                    col = next((x for x in (self.tindex.get(t, {}).get("columns") or []) if x.get("name") == c), {})
                    card = (st.get((t, c)) or {}).get("Cardinality")
                    tip = "Remove it if unused; "
                    is_key = any((r.get("fromTable"), r.get("fromColumn")) == (t, c) or (r.get("toTable"), r.get("toColumn")) == (t, c)
                                 for r in self.model.get("relationships", []) or [])
                    if is_key:
                        tip = ("It is a relationship key (keep it): make it an integer surrogate key, and sort the fact by this key "
                               "at source to improve compression; ")
                    elif str(col.get("dataType", "")).lower() == "datetime":
                        tip = "Split into a Date column and (if needed) a Time column rounded to the minute/hour; "
                    elif str(col.get("dataType", "")).lower() in ("double", "decimal"):
                        tip = "Round to the precision you report (e.g. 2 decimals) or use Fixed decimal; "
                    elif str(col.get("dataType", "")).lower() == "string":
                        tip = "Long/unique text compresses badly - move it to a drillthrough/detail source or replace with a code; "
                    add("Semantic model", "%s[%s]" % (q_table(t), c), "Uses %.1f MB (%.0f%% of model), cardinality %s" % (
                        sz / 1048576.0, 100.0 * sz / total, "{:,}".format(card) if isinstance(card, int) else card),
                        tip + "high-cardinality columns are the biggest driver of model size and scan time.", "High", "Low")
        unused_cols = [r for s in self.sections if s["id"] == "unused" for r in s["rows"] if r["Object type"] == "Column"]
        if unused_cols:
            add("Semantic model", "%d columns" % len(unused_cols), "Columns not used by visuals, filters, relationships, DAX or RLS",
                "Remove them in Power Query (Choose Columns) - every column costs memory and refresh time. Check other reports on "
                "the dataset first.", "Medium", "Low")
        cc = [(t["name"], c.get("name")) for t, c, _ in self.calc_cols]
        if cc:
            add("Semantic model", ", ".join("%s[%s]" % (q_table(t), c) for t, c in cc[:5]) + (" …" if len(cc) > 5 else ""),
                "%d calculated column(s)" % len(cc),
                "Compute them in SQL / Power Query instead (better compression, no recalculation after refresh). Keep only those "
                "that genuinely need DAX (e.g. depend on other tables' relationships).", "Medium", "Medium")
        for r in self.rels:
            if str(r.get("crossFilteringBehavior", "")).lower() == "bothdirections":
                add("Semantic model", "%s ↔ %s" % (r.get("fromTable"), r.get("toTable")), "Bi-directional relationship",
                    "Make it single-direction; use CROSSFILTER(...,BOTH) only inside the measures that need it.", "Medium", "Low")
            if r.get("fromCardinality") == "many" and r.get("toCardinality") == "many":
                add("Semantic model", "%s - %s" % (r.get("fromTable"), r.get("toTable")), "Many-to-many relationship",
                    "Introduce a bridge/dimension table with unique keys so the engine can use a regular 1:* join.", "Medium", "Medium")
            for side in (("fromTable", "fromColumn"), ("toTable", "toColumn")):
                col = next((x for x in (self.tindex.get(r.get(side[0])) or {}).get("columns", []) or [] if x.get("name") == r.get(side[1])), {})
                if str(col.get("dataType", "")).lower() == "string":
                    add("Semantic model", "%s[%s]" % (q_table(r.get(side[0])), r.get(side[1])), "Relationship on a text key",
                        "Use integer surrogate keys for relationships (smaller, faster joins).", "Low", "Medium")
                    break
        dq = [t["name"] for t in self.tables if any(str(p.get("mode")).lower() == "directquery" for p in t.get("partitions", []) or [])]
        if dq:
            add("Semantic model", ", ".join(dq[:5]), "%d DirectQuery table(s) - every visual sends SQL to the source at view time" % len(dq),
                "Import small dimensions or set them to Dual; add an Import aggregation table for the big fact; enable 'query "
                "reduction' (Apply buttons on slicers/filters); limit visuals per page; make sure the source is indexed.", "High", "Medium")
        snow = [t["name"] for t in self.tables if self.table_role(t["name"]) == "Dimension (snowflaked)"]
        if snow:
            add("Semantic model", ", ".join(snow), "Snowflaked dimension(s)",
                "Flatten into a single dimension per subject (star schema) - fewer joins per query.", "Low", "Medium")
        uses_ti = any("Time intelligence" in m["an"]["tags"] for m in self.measures)
        marked = any(str(t.get("dataCategory", "")).lower() == "time" for t in self.tables)
        if uses_ti and not marked and not self.auto_date:
            add("Semantic model", "Date table", "Time-intelligence measures but no table marked as Date table",
                "Mark your calendar table as a Date table (Table tools > Mark as date table).", "Medium", "Low")
        # ---------------- DAX
        for m in self.measures:
            an = m["an"]
            uses = self.used_measures.get(m["name"], 0)
            for note in an["perf"]:
                add("DAX measures", "[%s]" % m["name"], note.split(" - ")[0],
                    (note.split(" - ", 1)[1][:1].upper() + note.split(" - ", 1)[1][1:] + ".") if " - " in note else note,
                    "Medium" if uses else "Low", "Low")
            iters = sum(v for k, v in an["functions"].items() if k in ITERATORS)
            if an["level"] >= 4 and uses >= 3:
                add("DAX measures", "[%s]" % m["name"], "Complexity %s and used %d times in visuals/filters" % (an["label"], uses),
                    "Store repeated sub-expressions in VARs, avoid row-by-row iterators over the fact table, test with DAX Studio "
                    "(Server Timings) to see Storage Engine vs Formula Engine time.", "High", "Medium")
            elif iters >= 3:
                add("DAX measures", "[%s]" % m["name"], "%d nested iterator/table functions" % iters,
                    "Nested iterators multiply work - pre-aggregate with SUMMARIZECOLUMNS / move row logic to a column at source.", "Medium", "Medium")
            if st and "DISTINCTCOUNT" in an["functions"]:
                for t, c in an["col_refs"]:
                    card = (st.get((t, c)) or {}).get("Cardinality") or 0
                    if card > 1000000:
                        add("DAX measures", "[%s]" % m["name"], "DISTINCTCOUNT over %s[%s] (%s distinct values)" % (t, c, "{:,}".format(card)),
                            "Very high-cardinality distinct counts are expensive - consider pre-aggregation or approximate counts.", "Medium", "High")
        for r, tp, an in self.rls:
            if an["score"] >= 4 or any(k in an["functions"] for k in ("LOOKUPVALUE", "FILTER", "CONTAINSSTRING", "PATHCONTAINS")):
                add("DAX measures", "RLS role '%s' on %s" % (r.get("name"), tp.get("name")), "Complex row-level-security filter",
                    "RLS filters run on every query; filter a small dimension on a simple column (e.g. security table related "
                    "to the dimension) instead of scanning large tables.", "Medium", "Medium")
        # ---------------- report & visuals / filters
        dq_set = set(dq)
        if self.report:
            for p in self.report["pages"]:
                vis = [x for x in self.vis_list if x[0]["name"] == p["name"]]
                data = [x for x in vis if x[1]["type"] not in DECORATIVE]
                slic = [x for x in data if x[1]["type"] in SLICERS]
                if len(data) > 15:
                    add("Report pages & visuals", p["displayName"], "%d visuals that query data (%d slicers)" % (len(data), len(slic)),
                        "Each visual runs its own query when the page opens and after every click. Target <= 12-15: combine cards "
                        "into one multi-row card / new card visual, move detail to drillthrough pages or tooltips.", "High", "Medium")
                if len(slic) > 5:
                    add("Filters & slicers", p["displayName"], "%d slicers on one page" % len(slic),
                        "Move rarely-used slicers to the filter pane, or use the new button slicer / one slicer with a field "
                        "parameter. With DirectQuery add 'Apply' buttons (Options > Query reduction).", "Medium", "Low")
                if p.get("n_custom_inter", 0) == 0 and len(data) > 10:
                    add("Report pages & visuals", p["displayName"], "All %d visuals cross-filter each other (default interactions)" % len(data),
                        "Use Format > Edit interactions to switch off cross-filtering where it adds no insight - fewer queries per click.", "Low", "Low")
                for pp, v, sc, lvl, work in vis:
                    label = "%s / %s" % (p["displayName"], v["title"] or vname(v["type"]))
                    nf = len(v["fields"])
                    if v["type"] in ("tableEx", "pivotTable") and nf > 12:
                        add("Report pages & visuals", label, "Table/matrix with %d fields" % nf,
                            "Wide tables are the most expensive visuals. Keep the summary narrow and put row-level detail on a drillthrough page.", "Medium", "Low")
                    if st and v["type"] not in SLICERS:
                        for f in v["fields"]:
                            if f.get("kind") in ("Column", "HierarchyLevel") and not self.is_value(f):
                                key = self.field_key(f)
                                card = (st.get((key[1], key[2])) or {}).get("Cardinality") if key else None
                                if card and card > 50000:
                                    add("Report pages & visuals", label, "Groups by %s (%s distinct values)" % (f["text"], "{:,}".format(card)),
                                        "Visuals grouped by very high-cardinality columns return huge result sets. Add a Top N filter, "
                                        "a higher-level grouping, or move to drillthrough.", "High", "Low")
                    if v["type"] in ("scriptVisual", "pythonVisual"):
                        add("Report pages & visuals", label, "R/Python visual", "Script visuals are slow to render and need a personal gateway; replace with a native/certified visual where possible.", "High", "Medium")
                    elif v["type"] not in STANDARD and v["type"] not in ("group",):
                        add("Report pages & visuals", label, "Custom visual (%s)" % vname(v["type"]),
                            "Custom visuals often render slower than core visuals - compare with a native visual in Performance analyzer.", "Low", "Low")
                    cf = [w for w in work if w.startswith("Conditional formatting")]
                    if cf and cf[0].count(";") >= 3:
                        add("Report pages & visuals", label, "Several data-bound formatting rules",
                            "Each measure-driven rule adds work to the visual query; consolidate into one colour measure.", "Low", "Low")
                    for f in v["filters"]:
                        if f["condition"] and (f["kind"] == "Measure" or f["prop"] in self.mnames):
                            add("Filters & slicers", label, "Visual filter on a measure: %s" % short(f["condition"], 70),
                                "Measure filters force the measure to be evaluated for every row of the visual; when possible filter on a "
                                "column, or bake the condition into the measure.", "Medium", "Low")
                    ents = {f.get("entity") for f in v["fields"]}
                    if ents & dq_set and v["type"] not in DECORATIVE:
                        pass
            for f in self.all_filters:
                c = f["condition"] or ""
                if re.search(r"\b(CONTAINS|DOES NOT CONTAIN|STARTS WITH|ENDS WITH)\b", c):
                    add("Filters & slicers", "%s %s" % (f["level"], f["page"] or ""), "Text search filter: %s" % short(c, 70),
                        "Contains/starts-with filters scan the whole column; use a Basic filter on a category/flag column.", "Medium", "Low")
                n_in = c.count(",") + 1 if " IN (" in c else 0
                if n_in > 50:
                    add("Filters & slicers", "%s %s" % (f["level"], f["page"] or ""), "Filter with %d listed values" % n_in,
                        "Long value lists are slow and hard to maintain - add a grouping/flag column in the model and filter on it.", "Low", "Low")
                if f["level"] in ("Report", "Page") and f["condition"] and (f["kind"] == "Measure" or f["prop"] in self.mnames):
                    add("Filters & slicers", "%s %s" % (f["level"], f["page"] or ""), "Measure used as %s-level filter" % f["level"].lower(),
                        "Applies the measure to every visual's query; prefer a column filter.", "Medium", "Low")
        # ---------------- measured timings (Performance Analyzer)
        self.perf_rows = []
        if perf and self.report:
            for p, v, sc, lvl, work in self.vis_list:
                hit = perf.get(v["name"]) or perf.get(v["title"] or "")
                if not hit:
                    continue
                self.perf_rows.append((p, v, hit))
                label = "%s / %s" % (p["displayName"], v["title"] or vname(v["type"]))
                mlist = ", ".join("[%s]" % f["prop"] for f in v["fields"] if (self.field_key(f) or ("",))[0] == "M")
                if hit["dax"] >= 1000 or hit["dq"] >= 1000:
                    add("Measured execution", label, "DAX query %.0f ms%s" % (hit["dax"], (", DirectQuery %.0f ms" % hit["dq"]) if hit["dq"] else ""),
                        "Slow query: copy the query from Performance analyzer into DAX Studio, check Server Timings, and optimise the "
                        "measures it uses (%s)." % (mlist or "see field list"), "High", "Medium")
                elif hit["dax"] >= 300:
                    add("Measured execution", label, "DAX query %.0f ms" % hit["dax"],
                        "Review the measures used (%s) and the number of rows returned." % (mlist or "-"), "Medium", "Medium")
                if hit["render"] >= 500:
                    add("Measured execution", label, "Visual display %.0f ms" % hit["render"],
                        "Rendering is slow: reduce data points (Top N, fewer series), avoid heavy custom visuals.", "Medium", "Low")
                if hit["other"] >= 1000:
                    add("Measured execution", label, "'Other' (waiting) %.0f ms" % hit["other"],
                        "Time spent waiting for other visuals - too many visuals on the page. Reduce the visual count.", "Medium", "Medium")
        # ---------------- parameters
        if not any(k.lower() in ("servername", "server", "database", "dbname") or "server" in k.lower() for k in self.params) and \
                any(s_["function"] in DB_CONNECTORS for d in self.queries.values() for s_ in d["an"]["sources"]):
            add("Parameters & refresh setup", "Database sources", "Server/database names are hard-coded",
                "Create ServerName / DatabaseName parameters - lets you point Desktop at a small DEV database while designing "
                "and switch to PROD in the Service (deployment pipelines).", "Low", "Low")
        if self.queries and not any(k.lower() in ("rowlimit", "toprows", "devmode", "sample") for k in self.params):
            add("Parameters & refresh setup", "Development", "No 'row limit / dev mode' parameter",
                "Optional: a RowLimit parameter used as TOP (@RowLimit) / Table.FirstN in DEV keeps Desktop fast while you build.", "Low", "Low")
        # ---------------- de-duplicate, sort, scorecard
        seen, uniq = set(), []
        for r in P:
            k = (r["Area"], r["Object"], r["What we found"])
            if k not in seen:
                seen.add(k)
                uniq.append(r)
        order = {"P1 - do first": 0, "P2 - next": 1, "P3 - when time allows": 2}
        uniq.sort(key=lambda r: (order[r["Priority"]], {"High": 0, "Medium": 1, "Low": 2}[r["Expected impact"]], r["Area"]))
        for i, r in enumerate(uniq, 1):
            r["#"] = i
            r.move_to_end("#", last=False)
        areas = ["Data source & native SQL", "Power Query (refresh)", "Semantic model", "DAX measures",
                 "Report pages & visuals", "Filters & slicers", "Parameters & refresh setup", "Measured execution"]
        score_rows = []
        for a in areas:
            items = [r for r in uniq if r["Area"] == a]
            if a == "Measured execution" and not perf:
                score_rows.append(OrderedDict([("Area", a), ("Score /100", ""), ("Status", "Not measured"),
                                               ("Items", 0), ("Biggest issue", "No Performance Analyzer file supplied"),
                                               ("Do this first", "Record the report with Performance analyzer and re-run with --perf <file>.json")]))
                continue
            pen = sum(PERF_PENALTY[r["Expected impact"]] for r in items)
            score = max(0, 100 - pen)
            status = "Good" if score >= 80 else ("Needs attention" if score >= 60 else "NEEDS IMPROVEMENT")
            top = items[0] if items else None
            score_rows.append(OrderedDict([("Area", a), ("Score /100", score), ("Status", status), ("Items", len(items)),
                                           ("Biggest issue", ("%s: %s" % (top["Object"], top["What we found"])) if top else "-"),
                                           ("Do this first", short(top["Optimisation technique"], 160) if top else "-")]))
        scored = [r for r in score_rows if isinstance(r["Score /100"], int)]
        self.perf_overall = round(sum(r["Score /100"] for r in scored) / len(scored)) if scored else None
        self.perf_score_rows = score_rows
        self.perf_items = uniq
        self.add("perf_scorecard", "Performance scorecard (which area needs improvement)", "Performance",
                 "Each area starts at 100 and loses points per issue (High 15, Medium 7, Low 3). Lowest scores = where to focus. "
                 + ("Measured timings come from %s." % os.path.basename(self.meta.get("perf_file") or "") if perf else
                    "No execution timings were supplied - scores are based on the report's design. Add a Performance Analyzer export (--perf) for measured times."),
                 score_rows)
        self.add("perf_plan", "Performance optimisation plan", "Performance",
                 "Prioritised, specific optimisation techniques derived from the native SQL, Power Query, semantic model, DAX, "
                 "visuals, filters and parameters (plus measured timings when supplied). P1 = high impact for reasonable effort.", uniq,
                 columns=["#", "Priority", "Area", "Object", "What we found", "Optimisation technique", "Expected impact", "Effort"])
        # per-page load estimate
        if self.report:
            prow = []
            for p in self.report["pages"]:
                vis = [x for x in self.vis_list if x[0]["name"] == p["name"]]
                data = [x for x in vis if x[1]["type"] not in DECORATIVE]
                cfq = sum(1 for x in data if any(w.startswith("Conditional formatting") for w in x[4]))
                dq_vis = [x for x in data if {f.get("entity") for f in x[1]["fields"]} & dq_set]
                heavy = sorted(data, key=lambda x: -x[2])[:3]
                row = OrderedDict([("Page", p["displayName"]), ("Page type", p["type"]),
                                   ("Queries on open (est.)", len(data)), ("Of which slicers", len([x for x in data if x[1]["type"] in SLICERS])),
                                   ("Visuals with data-bound formatting", cfq), ("Visuals hitting DirectQuery", len(dq_vis)),
                                   ("Heaviest visuals (design score)", ", ".join("%s (%.1f)" % (x[1]["title"] or vname(x[1]["type"]), x[2]) for x in heavy))])
                if perf:
                    hits = [h for pp, v, h in self.perf_rows if pp["name"] == p["name"]]
                    row["Measured: slowest visual (ms)"] = round(max((h["total"] for h in hits), default=0))
                    row["Measured: total DAX (ms)"] = round(sum(h["dax"] for h in hits))
                    row["Measured: total render (ms)"] = round(sum(h["render"] for h in hits))
                lvl, lab = level_from_score(len(data) * 0.5 + 2 * len(dq_vis) * 0.5 + (row.get("Measured: slowest visual (ms)", 0) or 0) / 500.0, (3, 6, 9, 12))
                row["Load risk"] = "%s %s" % (stars(lvl), lab)
                prow.append(row)
            self.add("perf_pages", "Page load estimate", "Performance",
                     "Estimated work each page triggers when opened: one query per data visual/slicer, extra work for data-bound formatting "
                     "and DirectQuery." + (" Measured timings from Performance Analyzer are included." if perf else ""), prow)
            if self.perf_rows:
                mrows = [OrderedDict([("Page", p["displayName"]), ("Visual", v["title"] or vname(v["type"])), ("Type", vname(v["type"])),
                                      ("Total (ms)", round(h["total"])), ("DAX query (ms)", round(h["dax"])), ("DirectQuery (ms)", round(h["dq"])),
                                      ("Visual display (ms)", round(h["render"])), ("Other / waiting (ms)", round(h["other"])),
                                      ("Rows returned", h["rows"] if h["rows"] is not None else ""), ("DAX query", h["query"])])
                         for p, v, h in sorted(self.perf_rows, key=lambda x: -x[2]["total"])]
                self.add("perf_measured", "Measured visual timings (Performance Analyzer)", "Performance",
                         "Slowest visuals first. 'Other' = time waiting for other visuals on the page.", mrows, code=("DAX query",))

    # ---------------------------------------------------------------- overview
    def assemble(self):
        n_tables = len(self.tables)
        rel_both = len([r for r in self.rels if str(r.get("crossFilteringBehavior", "")).lower() == "bothdirections"])
        m2m = len([r for r in self.rels if r.get("fromCardinality") == "many" and r.get("toCardinality") == "many"])
        ratings = []
        if self.queries:
            pts = sum(0.1 * len(d["an"]["steps"]) + 1.0 * len(d["an"]["merges"]) + 0.5 * len(d["an"]["appends"]) +
                      sum(max(0, ns["an"].score - 2) * 0.5 for ns in d["an"]["native_sql"]) + 0.5 * sum(d["an"]["flags"].get(k, 0) for k in ("Group by", "Pivot", "Unpivot"))
                      for d in self.queries.values())
            lvl, lab = level_from_score(pts, (3, 8, 15, 30))
            ratings.append(("Power Query / data prep", lvl, lab, "%d queries, %d merges, %d appends, %d native SQL statements" % (
                len(self.queries), sum(len(d["an"]["merges"]) for d in self.queries.values()),
                sum(len(d["an"]["appends"]) for d in self.queries.values()),
                sum(len(d["an"]["native_sql"]) for d in self.queries.values()))))
        if self.has_model:
            pts = 0.3 * n_tables + 0.2 * len(self.rels) + 1.0 * rel_both + 1.5 * m2m + \
                0.2 * len(self.calc_cols) + 1.0 * len(self.calcgroup_tables) + 1.0 * len(self.model.get("roles", []) or [])
            lvl, lab = level_from_score(pts, (4, 10, 20, 35))
            ratings.append(("Semantic model", lvl, lab, "%d tables, %d relationships (%d bi-directional, %d many-to-many), %d calculated columns" % (
                n_tables, len(self.rels), rel_both, m2m, len(self.calc_cols))))
        if self.measures:
            avg = sum(m["an"]["score"] for m in self.measures) / len(self.measures)
            hi = len([m for m in self.measures if m["an"]["level"] >= 4])
            lvl, lab = level_from_score(avg + (1.5 if hi > 10 else 0), (2, 3.5, 6, 9))
            ratings.append(("DAX measures", lvl, lab, "%d measures, average score %.1f, %d rated High/Very High" % (len(self.measures), avg, hi)))
        if self.vis_list and not self.opts.no_visual_rating:
            data = [s for _p, v, s, _l, _w in self.vis_list if v["type"] not in DECORATIVE]
            avg = sum(data) / len(data) if data else 0
            lvl, lab = level_from_score(avg + (1 if len(data) > 80 else 0), (2, 3.5, 5, 7))
            nwork = len([1 for x in self.vis_list if x[4]])
            ratings.append(("Report & visuals", lvl, lab, "%d pages, %d visuals (%d data), %d with workarounds/techniques" % (
                len(self.report["pages"]), len(self.vis_list), len(data), nwork)))
        if getattr(self, "perf_overall", None) is not None:
            weak = [r["Area"] for r in self.perf_score_rows if isinstance(r["Score /100"], int) and r["Score /100"] < 80]
            p1 = len([r for r in self.perf_items if r["Priority"].startswith("P1")])
            ratings.append(("Performance readiness", max(1, min(5, int(round(self.perf_overall / 20.0)))),
                            "%d / 100" % self.perf_overall,
                            "%d optimisation items (%d P1). Needs improvement: %s" % (len(self.perf_items), p1, ", ".join(weak) or "none")))
        overall = None
        if ratings:
            cx = [r for r in ratings if r[0] != "Performance readiness"] or ratings
            o = sum(r[1] for r in cx) / len(cx)
            overall = (o, ["Very Low", "Low", "Medium", "High", "Very High"][max(1, min(5, int(round(o)))) - 1])
        cards = [("Tables", n_tables), ("Columns", sum(len(t.get("columns", []) or []) for t in self.tables)),
                 ("Measures", len(self.measures)), ("Relationships", len(self.rels)),
                 ("Queries", len(self.queries)), ("Data sources", len({(r["Connector"], r["Server / path / URL"]) for r in self.src_rows}))]
        if self.report:
            cards += [("Pages", len(self.report["pages"])), ("Visuals", len(self.vis_list)),
                      ("Filters", len(getattr(self, "filter_section_rows", []))), ("Bookmarks", len(self.report.get("bookmarks", [])))]
        narrative = []
        conns = sorted({r["Connector"] for r in self.src_rows})
        if conns:
            narrative.append("Data comes from %s." % ", ".join(conns))
        if self.has_model:
            facts = [t["name"] for t in self.tables if self.table_role(t["name"]).startswith("Fact")]
            dims = [t["name"] for t in self.tables if self.table_role(t["name"]) == "Dimension"]
            narrative.append("The model has %d tables: %d fact table(s)%s and %d dimension(s)%s." % (
                n_tables, len(facts), (" (" + ", ".join(facts[:6]) + ")") if facts else "", len(dims),
                (" (" + ", ".join(dims[:8]) + ("\u2026" if len(dims) > 8 else "") + ")") if dims else ""))
        if self.measures:
            top = sorted(self.measures, key=lambda m: -m["an"]["score"])[:3]
            narrative.append("Most complex measures: %s." % ", ".join("[%s] (%s)" % (m["name"], m["an"]["label"]) for m in top))
        if self.report:
            types = Counter(p["type"] for p in self.report["pages"])
            narrative.append("The report has %d page(s) (%s)." % (len(self.report["pages"]), ", ".join("%d %s" % (v, k.lower()) for k, v in types.items())))
            if self.vis_list and not self.opts.no_visual_rating:
                topv = sorted(self.vis_list, key=lambda x: -x[2])[:3]
                narrative.append("Most complex visuals: %s." % "; ".join("%s / %s (%.1f)" % (p["displayName"], v["title"] or vname(v["type"]), s) for p, v, s, *_ in topv))
        if getattr(self, "perf_overall", None) is not None:
            weak = sorted((r for r in self.perf_score_rows if isinstance(r["Score /100"], int)), key=lambda r: r["Score /100"])[:3]
            narrative.append("Performance readiness %d/100. Weakest areas: %s. See 'Performance optimisation plan' (%d items, P1 first)." % (
                self.perf_overall, ", ".join("%s (%d)" % (r["Area"], r["Score /100"]) for r in weak), len(self.perf_items)))
        if getattr(self, "page_purpose_rows", None):
            vis_pages = [r for r in self.page_purpose_rows if r["Page type"] == "Standard"]
            narrative.append("Report purpose (inferred): " + "; ".join(
                "'%s' - %s" % (r["Page"], r["Purpose"].split(" - ")[0].split(".")[0]) for r in vis_pages[:8]) + ".")
        hs = Counter(f["Severity"] for f in self.findings)
        if self.findings:
            narrative.append("Review found %s." % ", ".join("%d %s" % (hs[k], k.lower()) for k in ("High", "Medium", "Low", "Info") if hs.get(k)))
        if self.red.enabled:
            narrative.append("Redaction ON: server names, databases and paths are masked.")
        gorder = ["Data & Power Query", "Semantic model", "Joins & logic", "Report", "Filters", "Insights", "Performance"]
        self.sections.sort(key=lambda x: gorder.index(x["group"]) if x["group"] in gorder else 99)
        if self.red.enabled:
            self.meta["file"] = self.meta.get("file_name")   # hide local folder / user name
        return {"meta": dict({k: v for k, v in self.meta.items() if k not in ("stats", "perf")}, generated=_dt.datetime.now().strftime("%Y-%m-%d %H:%M"), tool="PBI Documenter " + __version__,
                             report_format=(self.report or {}).get("format", "-"), theme=(self.report or {}).get("theme"),
                             notes=self.notes),
                "overview": {"cards": cards, "ratings": [{"Area": a, "Level": l, "Rating": "%s %s" % (stars(l), lab), "Basis": b}
                                                         for a, l, lab, b in ratings],
                             "overall": overall, "narrative": narrative},
                "sections": self.sections}


# =============================================================================
# 9. Writers
# =============================================================================

def is_nested(v):
    return isinstance(v, list) and (not v or isinstance(v[0], dict))


def nested_cols(sec):
    return [c for c in sec["columns"] if any(is_nested(r.get(c)) for r in sec["rows"])]


def flat_sections(doc):
    """For Excel/CSV: nested child lists become their own '... (detail)' section."""
    out = []
    for sec in doc["sections"]:
        nc = nested_cols(sec)
        if not nc:
            out.append(sec)
            continue
        main_cols = [c for c in sec["columns"] if c not in nc]
        out.append(dict(sec, columns=main_cols))
        keys = main_cols[:4]
        for c in nc:
            child_cols = []
            rows = []
            for r in sec["rows"]:
                for ch in r.get(c) or []:
                    for k in ch:
                        if k not in child_cols:
                            child_cols.append(k)
                    row = OrderedDict((k, r.get(k)) for k in keys)
                    row.update(ch)
                    rows.append(row)
            title = "SQL table attributes" if sec["id"] == "sql_tables" else sec["title"][:22] + " - detail"
            out.append({"id": sec["id"] + "_detail", "title": title, "group": sec["group"],
                        "intro": c, "columns": keys + child_cols, "rows": rows, "code": []})
    return out


def cell_str(v):
    if v is None:
        return ""
    if is_nested(v):
        return "%d item(s)" % len(v)
    if isinstance(v, float):
        return ("%.1f" % v).rstrip("0").rstrip(".")
    return str(v)


HTML_CSS = """
:root{--bg:#f6f7fb;--card:#fff;--ink:#1d2433;--mut:#667085;--line:#e4e7ec;--acc:#2563eb;--acc2:#eef4ff}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 Segoe UI,system-ui,Arial,sans-serif;color:var(--ink);background:var(--bg)}
nav{position:fixed;top:0;left:0;bottom:0;width:250px;overflow:auto;background:#0f172a;color:#cbd5e1;padding:16px 10px}
nav h1{font-size:15px;color:#fff;margin:0 6px 4px}nav .sub{font-size:11px;color:#94a3b8;margin:0 6px 14px;word-break:break-all}
nav .grp{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#64748b;margin:14px 6px 4px}
nav a{display:flex;justify-content:space-between;color:#cbd5e1;text-decoration:none;padding:4px 8px;border-radius:6px;font-size:13px}
nav a:hover{background:#1e293b;color:#fff}nav a span{color:#64748b;font-size:11px}
main{margin-left:250px;padding:24px 32px 80px}
section{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:18px 20px;margin:0 0 22px}
h2{margin:0 0 4px;font-size:19px}p.intro{margin:0 0 12px;color:var(--mut)}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:10px;margin:12px 0}
.card{border:1px solid var(--line);border-radius:10px;padding:10px 12px;background:#fbfcfe}.card b{display:block;font-size:22px}
.card small{color:var(--mut)}.tools{display:flex;gap:8px;align-items:center;margin:0 0 8px}
.tools input{flex:0 0 280px;padding:6px 10px;border:1px solid var(--line);border-radius:8px}
.tools .cnt{color:var(--mut);font-size:12px}.wrap{overflow:auto;max-height:70vh;border:1px solid var(--line);border-radius:8px}
table{border-collapse:collapse;width:100%;font-size:12.5px}th{position:sticky;top:0;background:#f1f5f9;text-align:left;z-index:1;cursor:pointer;white-space:nowrap}
th,td{max-width:420px;padding:6px 8px;border-bottom:1px solid var(--line);vertical-align:top}tr:hover td{background:#fafcff}
td.pre{white-space:pre-wrap}pre{margin:4px 0 0;background:#0b1020;color:#e2e8f0;padding:10px;border-radius:8px;white-space:pre-wrap;font:12px/1.4 Consolas,monospace;max-width:900px}
details summary{cursor:pointer;color:var(--acc);font-family:Consolas,monospace;font-size:12px}
.badge{display:inline-block;padding:1px 8px;border-radius:999px;font-size:11.5px;white-space:nowrap}
.l1{background:#ecfdf3;color:#067647}.l2{background:#f0f9ff;color:#026aa2}.l3{background:#fffaeb;color:#b54708}.l4{background:#fef3f2;color:#b42318}.l5{background:#b42318;color:#fff}
.sevHigh{background:#b42318;color:#fff}.sevMedium{background:#fef3f2;color:#b42318}.sevLow{background:#fffaeb;color:#b54708}.sevInfo{background:#f0f9ff;color:#026aa2}
.note{background:#fffaeb;border:1px solid #fedf89;border-radius:8px;padding:8px 12px;margin:8px 0;color:#7a2e0e}
ul.narr{margin:6px 0 0 18px;padding:0}.meta td{border:none;padding:2px 12px 2px 0}.meta td:first-child{color:var(--mut)}
.overall{font-size:15px;margin:6px 0}td.nest{min-width:900px}table.inner{margin:6px 0;border:1px solid var(--line);background:#fbfcfe}
table.inner th{position:static;cursor:default;background:#eef2f7}.tools button{padding:5px 10px;border:1px solid var(--line);border-radius:8px;background:#fff;cursor:pointer}
.purpose{border-left:4px solid var(--acc);padding:2px 0 2px 12px;margin:14px 0}.purpose h3{margin:0 0 4px;font-size:15px}.purpose p{margin:4px 0}@media print{nav{display:none}main{margin:0}.wrap{max-height:none}}
"""

HTML_JS = """
function filt(inp,id){var q=inp.value.toLowerCase(),rows=document.querySelectorAll('#'+id+' tbody tr'),n=0;
rows.forEach(function(r){var s=r.textContent.toLowerCase().indexOf(q)>=0;r.style.display=s?'':'none';if(s)n++;});
document.getElementById(id+'_cnt').textContent=n+' rows';}
function sortT(th){var t=th.closest('table'),i=Array.prototype.indexOf.call(th.parentNode.children,th),b=t.tBodies[0],
asc=th.dataset.asc!=='1';th.dataset.asc=asc?'1':'0';var r=Array.prototype.slice.call(b.rows);
r.sort(function(a,c){var x=a.cells[i].textContent.trim(),y=c.cells[i].textContent.trim(),nx=parseFloat(x),ny=parseFloat(y);
if(!isNaN(nx)&&!isNaN(ny))return asc?nx-ny:ny-nx;return asc?x.localeCompare(y):y.localeCompare(x);});r.forEach(function(e){b.appendChild(e);});}
"""


def html_nested(col, val):
    if not val:
        return "<td></td>"
    cols = []
    for ch in val:
        for k in ch:
            if k not in cols:
                cols.append(k)
    body = "".join("<tr>" + "".join(html_cell(k, ch.get(k), ()) for k in cols) + "</tr>" for ch in val)
    return ('<td class="nest"><details><summary>Show %d %s</summary><table class="inner"><thead><tr>%s</tr></thead>'
            '<tbody>%s</tbody></table></details></td>') % (
        len(val), "attributes" if "attribute" in col.lower() else "items", "".join("<th>%s</th>" % html.escape(k) for k in cols), body)


def html_cell(col, val, code_cols):
    if is_nested(val):
        return html_nested(col, val)
    s = cell_str(val)
    e = html.escape(s)
    if col in code_cols and s:
        first = s.strip().splitlines()[0] if s.strip() else ""
        if len(s) > 90 or "\n" in s.strip():
            return "<td><details><summary>%s</summary><pre>%s</pre></details></td>" % (html.escape(short(first, 70)), e)
        return "<td><code>%s</code></td>" % e
    if col in ("Complexity", "Rating", "Page complexity") and s:
        lvl = s.count("\u2605")
        return '<td><span class="badge l%d">%s</span></td>' % (lvl, e)
    if col == "Status" and s:
        cls = {"Good": "l1", "Needs attention": "l3", "NEEDS IMPROVEMENT": "l5"}.get(s, "l2")
        return '<td><span class="badge %s">%s</span></td>' % (cls, e)
    if col == "Priority" and s:
        cls = {"P1": "l5", "P2": "l4", "P3": "l2"}.get(s[:2], "l2")
        return '<td><span class="badge %s">%s</span></td>' % (cls, e)
    if col in ("Expected impact",) and s:
        return '<td><span class="badge %s">%s</span></td>' % ({"High": "l4", "Medium": "l3", "Low": "l1"}.get(s, "l2"), e)
    if col == "Purpose" and s:
        return '<td style="min-width:260px"><b>%s</b></td>' % e
    if col == "Description" and s:
        return '<td style="min-width:480px">%s</td>' % e
    if col == "Severity":
        return '<td><span class="badge sev%s">%s</span></td>' % (e, e)
    cls = ' class="pre"' if "\n" in s else ""
    return "<td%s>%s</td>" % (cls, e)


def write_html(doc, path):
    m, ov = doc["meta"], doc["overview"]
    out = ['<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">',
           "<title>%s - Power BI documentation</title><style>%s</style><script>%s</script></head><body>" % (html.escape(m["file_name"]), HTML_CSS, HTML_JS)]
    out.append('<nav><h1>Power BI documentation</h1><div class="sub">%s</div><a href="#overview">Overview</a>' % html.escape(m["file_name"]))
    grp = None
    for s in doc["sections"]:
        if s["group"] != grp:
            grp = s["group"]
            out.append('<div class="grp">%s</div>' % html.escape(grp))
        out.append('<a href="#%s">%s<span>%d</span></a>' % (s["id"], html.escape(s["title"]), len(s["rows"])))
    out.append("</nav><main>")
    out.append('<section id="overview"><h2>%s</h2><p class="intro">Generated %s by %s</p>' % (html.escape(m["file_name"]), m["generated"], m["tool"]))
    out.append('<table class="meta">')
    for k, lbl in (("file", "File"), ("input_type", "Input type"), ("model_source", "Model read from"),
                   ("report_source", "Report read from"), ("report_format", "Report format"), ("theme", "Theme")):
        if m.get(k):
            out.append("<tr><td>%s</td><td>%s</td></tr>" % (lbl, html.escape(str(m[k]))))
    out.append("</table>")
    for n in m.get("notes") or []:
        out.append('<div class="note">%s</div>' % html.escape(n))
    out.append('<div class="cards">' + "".join('<div class="card"><b>%s</b><small>%s</small></div>' % (html.escape(cell_str(v)), html.escape(k))
                                             for k, v in ov["cards"]) + "</div>")
    if ov["ratings"]:
        if ov["overall"]:
            o = ov["overall"]
            out.append('<div class="overall">Overall complexity: <span class="badge l%d">%s %s</span> (%.1f / 5)</div>' % (
                int(round(o[0])), stars(o[0]), o[1], o[0]))
        out.append('<div class="wrap" style="max-height:none"><table><thead><tr><th>Area</th><th>Rating</th><th>Basis</th></tr></thead><tbody>')
        for r in ov["ratings"]:
            if r["Area"] == "Performance readiness":   # higher = better, so colour by score
                sc = int(re.search(r"(\d+) / 100", r["Rating"]).group(1)) if re.search(r"(\d+) / 100", r["Rating"]) else 0
                cell = '<td><span class="badge %s">%s</span></td>' % ("l1" if sc >= 80 else "l3" if sc >= 60 else "l5", html.escape(r["Rating"]))
            else:
                cell = html_cell("Rating", r["Rating"], ())
            out.append("<tr><td>%s</td>%s<td>%s</td></tr>" % (html.escape(r["Area"]), cell, html.escape(r["Basis"])))
        out.append("</tbody></table></div>")
    if ov["narrative"]:
        out.append("<h3>Summary</h3><ul class='narr'>" + "".join("<li>%s</li>" % html.escape(n) for n in ov["narrative"]) + "</ul>")
    out.append("</section>")
    for s in doc["sections"]:
        tid = "t_" + s["id"]
        out.append('<section id="%s"><h2>%s</h2><p class="intro">%s</p>' % (s["id"], html.escape(s["title"]), html.escape(s["intro"])))
        if not s["rows"]:
            out.append("<p><i>Nothing found.</i></p></section>")
            continue
        btn = ('<button onclick="document.querySelectorAll(\'#%s td.nest details\').forEach(function(d){d.open=!d.open})">'
               'Expand / collapse all</button>' % tid) if nested_cols(s) else ""
        out.append('<div class="tools"><input placeholder="Search this table..." oninput="filt(this,\'%s\')">%s<span class="cnt" id="%s_cnt">%d rows</span></div>' % (tid, btn, tid, len(s["rows"])))
        out.append('<div class="wrap"><table id="%s"><thead><tr>%s</tr></thead><tbody>' % (
            tid, "".join('<th onclick="sortT(this)">%s</th>' % html.escape(c) for c in s["columns"])))
        for r in s["rows"]:
            out.append("<tr>" + "".join(html_cell(c, r.get(c), s["code"]) for c in s["columns"]) + "</tr>")
        out.append("</tbody></table></div></section>")
    out.append("<p style='color:#98a2b3;font-size:12px'>Complexity scores are heuristic indicators to prioritise review, not absolute truths. "
               "'Possibly unused' only considers this report.</p></main></body></html>")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(out))


def md_esc(s):
    return cell_str(s).replace("|", "\\|").replace("\n", "<br>")


def write_markdown(doc, path):
    m, ov = doc["meta"], doc["overview"]
    L = ["# Power BI documentation - %s" % m["file_name"], "",
         "_Generated %s by %s_" % (m["generated"], m["tool"]), ""]
    for k, lbl in (("input_type", "Input type"), ("model_source", "Model read from"), ("report_source", "Report read from"), ("report_format", "Report format")):
        if m.get(k):
            L.append("- **%s:** %s" % (lbl, m[k]))
    for n in m.get("notes") or []:
        L.append("> **Note:** " + n)
    L += ["", "## Overview", "", "| Metric | Value |", "|---|---|"] + ["| %s | %s |" % (k, v) for k, v in ov["cards"]] + [""]
    if ov["ratings"]:
        if ov["overall"]:
            L.append("**Overall complexity:** %s %s (%.1f / 5)\n" % (stars(ov["overall"][0]), ov["overall"][1], ov["overall"][0]))
        L += ["| Area | Rating | Basis |", "|---|---|---|"] + ["| %s | %s | %s |" % (r["Area"], r["Rating"], r["Basis"]) for r in ov["ratings"]] + [""]
    L += ["- " + n for n in ov["narrative"]] + [""]
    L.append("## Contents\n")
    for s in doc["sections"]:
        L.append("- [%s](#%s) (%d)" % (s["title"], re.sub(r"[^a-z0-9 -]", "", s["title"].lower()).replace(" ", "-"), len(s["rows"])))
    for s in doc["sections"]:
        L += ["", "## " + s["title"], "", "_%s_" % s["intro"], ""]
        if not s["rows"]:
            L.append("_Nothing found._")
            continue
        nc = nested_cols(s)
        if nc:
            for r in s["rows"]:
                head = [cell_str(r.get(c)) for c in s["columns"][:3] if cell_str(r.get(c))]
                L.append("### " + ".".join(head))
                for c in s["columns"][3:]:
                    if c in nc or not cell_str(r.get(c)):
                        continue
                    L.append("- **%s:** %s" % (c, md_esc(r.get(c))))
                for c in nc:
                    kids = r.get(c) or []
                    if not kids:
                        continue
                    cols = list(kids[0].keys())
                    L += ["", "| " + " | ".join(cols) + " |", "|" + "---|" * len(cols)]
                    L += ["| " + " | ".join(md_esc(k.get(x)) for x in cols) + " |" for k in kids]
                L.append("")
            continue
        if s["code"]:
            key_cols = s["columns"][:2]
            for r in s["rows"]:
                L.append("### " + " / ".join(cell_str(r.get(c)) for c in key_cols))
                for c in s["columns"][2:]:
                    v = cell_str(r.get(c))
                    if not v:
                        continue
                    if c in s["code"] or "\n" in v:
                        lang = "dax" if "DAX" in c else ("sql" if "SQL" in c else ("powerquery" if "M code" in c else ""))
                        L += ["**%s:**" % c, "```" + lang, v, "```"]
                    else:
                        L.append("- **%s:** %s" % (c, v))
                L.append("")
        else:
            L.append("| " + " | ".join(s["columns"]) + " |")
            L.append("|" + "---|" * len(s["columns"]))
            for r in s["rows"]:
                L.append("| " + " | ".join(md_esc(r.get(c)) for c in s["columns"]) + " |")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(L))


def write_json(doc, path):
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(doc, fh, indent=2, default=lambda o: sorted(o) if isinstance(o, set) else str(o), ensure_ascii=False)


def write_excel(doc, path):
    try:
        from openpyxl import Workbook  # type: ignore
        from openpyxl.styles import Alignment, Font, PatternFill  # type: ignore
        from openpyxl.utils import get_column_letter  # type: ignore
    except Exception:
        folder = os.path.splitext(path)[0] + "_csv"
        os.makedirs(folder, exist_ok=True)
        for s in flat_sections(doc):
            with open(os.path.join(folder, s["id"] + ".csv"), "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                w.writerow(s["columns"])
                for r in s["rows"]:
                    w.writerow([cell_str(r.get(c)) for c in s["columns"]])
        return folder
    ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
    wb = Workbook()
    ws = wb.active
    ws.title = "Overview"
    m, ov = doc["meta"], doc["overview"]
    hdr = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="1F2A44")
    ws.append(["Power BI documentation", m["file_name"]])
    ws["A1"].font = Font(bold=True, size=14)
    for k in ("file", "input_type", "model_source", "report_source", "report_format", "generated", "tool"):
        ws.append([k.replace("_", " ").title(), cell_str(m.get(k))])
    for n in m.get("notes") or []:
        ws.append(["Note", n])
    ws.append([])
    for k, v in ov["cards"]:
        ws.append([k, v])
    ws.append([])
    if ov["overall"]:
        ws.append(["Overall complexity", "%s %s (%.1f / 5)" % (stars(ov["overall"][0]), ov["overall"][1], ov["overall"][0])])
    for r in ov["ratings"]:
        ws.append([r["Area"], r["Rating"], r["Basis"]])
    ws.append([])
    for n in ov["narrative"]:
        ws.append(["", n])
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 70
    used = set()
    for s in flat_sections(doc):
        name = re.sub(r"[\[\]\*\?/\\:]", "", s["title"])[:31]
        base, i = name, 2
        while name in used:
            name = (base[:28] + " %d" % i)
            i += 1
        used.add(name)
        sh = wb.create_sheet(name)
        sh.append(s["columns"])
        for c in sh[1]:
            c.font, c.fill = hdr, fill
        for r in s["rows"]:
            row = []
            for c in s["columns"]:
                v = r.get(c)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    row.append(v)
                else:
                    row.append(ILLEGAL.sub("", cell_str(v))[:32000])
            sh.append(row)
        for idx, c in enumerate(s["columns"], 1):
            width = min(70, max(10, len(c) + 2, *[min(60, len(cell_str(r.get(c)).split("\n")[0])) for r in s["rows"][:200]] or [10]))
            sh.column_dimensions[get_column_letter(idx)].width = width
            if c in s["code"] or c in ("Workarounds / techniques", "Applied steps", "Patterns", "Recommendation", "Description",
                                       "Key questions answered", "Details"):
                for cell in sh[get_column_letter(idx)][1:]:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
        sh.freeze_panes = "A2"
        if s["rows"]:
            sh.auto_filter.ref = sh.dimensions
    wb.save(path)
    return path


# =============================================================================
# 10. CLI
# =============================================================================


def pick_file_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        p = filedialog.askopenfilenames(title="Select Power BI file(s)",
                                        filetypes=[("Power BI", "*.pbix *.pbit *.pbip *.bim"), ("All files", "*.*")])
        root.destroy()
        return list(p)
    except Exception:
        p = input("Path to .pbix / .pbit / .pbip (or project folder): ").strip().strip('"')
        return [p] if p else []


def process(path, args):
    notes = []
    print("\n> %s" % path)
    model, report, mashup, meta = load_input(path, notes)
    perf_file = getattr(args, "perf", None)
    if not perf_file:   # auto-detect an export saved next to the report
        folder = os.path.dirname(os.path.abspath(path.rstrip("/\\")))
        stem0 = os.path.splitext(os.path.basename(path.rstrip("/\\")))[0]
        for cand in (stem0 + "_PerformanceData.json", stem0 + ".PerformanceData.json", "PerformanceData.json"):
            if os.path.isfile(os.path.join(folder, cand)):
                perf_file = os.path.join(folder, cand)
                break
    if perf_file:
        try:
            meta["perf"], meta["perf_file"] = parse_perf_json(perf_file), perf_file
            print("  perf  : %s (%d visuals timed)" % (perf_file, len({id(v) for v in meta["perf"].values()})))
        except Exception as e:
            notes.append("Could not read Performance Analyzer file %s: %s" % (perf_file, e))
    print("  model : %s" % meta["model_source"])
    print("  report: %s" % meta["report_source"])
    doc = Analyzer(model, report, mashup, meta, args, notes).run()
    base = meta["file_name"] if os.path.isdir(path) else os.path.splitext(meta["file_name"])[0]
    stem = re.sub(r"[^\w\-\. ]", "_", base)
    out_dir = args.out or os.path.join(os.path.dirname(os.path.abspath(path.rstrip("/\\"))), stem + "_documentation")
    os.makedirs(out_dir, exist_ok=True)
    fmts = [f.strip().lower() for f in args.formats.split(",") if f.strip()]
    written = []
    if "html" in fmts:
        p = os.path.join(out_dir, stem + "_documentation.html")
        write_html(doc, p)
        written.append(p)
    if "xlsx" in fmts or "excel" in fmts:
        written.append(write_excel(doc, os.path.join(out_dir, stem + "_documentation.xlsx")))
    if "md" in fmts or "markdown" in fmts:
        p = os.path.join(out_dir, stem + "_documentation.md")
        write_markdown(doc, p)
        written.append(p)
    if "json" in fmts:
        p = os.path.join(out_dir, stem + "_documentation.json")
        write_json(doc, p)
        written.append(p)
    for n in notes:
        print("  note  : " + n)
    cards = dict(doc["overview"]["cards"])
    print("  found : " + ", ".join("%s %s" % (v, k.lower()) for k, v in cards.items()))
    for w in written:
        print("  wrote : " + w)
    return written


def check_environment():
    print("PBI Documenter %s - environment check" % __version__)
    print("  Python      : %s  (%s)" % (sys.version.split()[0], sys.executable))
    ok = sys.version_info >= (3, 7)
    print("  Python 3.7+ : %s" % ("OK" if ok else "TOO OLD - install Python 3.9 or newer"))
    for mod, why in (("pbixray", "reads the model + Power Query + native SQL inside .pbix files"),
                     ("openpyxl", "writes the Excel (.xlsx) output (otherwise CSV files)"),
                     ("sqlglot", "pretty-formats native SQL and cross-checks table names (optional)")):
        try:
            m = __import__(mod)
            print("  %-11s : installed %s - %s" % (mod, getattr(m, "__version__", ""), why))
        except Exception:
            print("  %-11s : NOT installed - %s" % (mod, why))
            print("                install:  \"%s\" -m pip install --user %s" % (sys.executable, mod))
    print("\nWithout pbixray you can still document everything by exporting the report as .pbit "
          "(Power BI Desktop > File > Export > Power BI template).")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Document a Power BI report & semantic model (.pbix/.pbit/.pbip/.bim).")
    ap.add_argument("inputs", nargs="*", help="Power BI file(s) or PBIP folder(s). Omit to open a file picker.")
    ap.add_argument("-o", "--out", help="Output folder (default: <file>_documentation next to the input)")
    ap.add_argument("--formats", default="html,xlsx,md,json", help="Comma list: html,xlsx,md,json (default: all)")
    ap.add_argument("--no-visual-rating", action="store_true", help="Skip visual complexity rating")
    ap.add_argument("--include-auto-date", action="store_true", help="Include hidden LocalDateTable_* auto date tables")
    ap.add_argument("--all-filters", action="store_true", help="Also list auto-created visual filters with no condition")
    ap.add_argument("--redact", action="store_true", help="Mask server names, databases, URLs and file paths in output")
    ap.add_argument("--no-open", action="store_true", help="Do not open the HTML report when finished")
    ap.add_argument("--perf", help="Performance Analyzer export (.json) recorded on this report - adds measured timings")
    ap.add_argument("--check", action="store_true", help="Show which optional packages are installed and exit")
    ap.add_argument("--version", action="version", version="PBI Documenter " + __version__)
    args = ap.parse_args(argv)
    if args.check:
        check_environment()
        return 0
    inputs = args.inputs or pick_file_gui()
    if not inputs:
        print("No input given.")
        return 2
    ok, first_html = 0, None
    for p in inputs:
        try:
            w = process(p, args)
            ok += 1
            first_html = first_html or next((x for x in w if x.endswith(".html")), None)
        except Exception as e:
            import traceback
            print("  ERROR: %s" % e)
            if os.environ.get("PBIDOC_DEBUG"):
                traceback.print_exc()
    if first_html and not args.no_open and not args.inputs:
        try:
            import webbrowser
            webbrowser.open("file:///" + os.path.abspath(first_html).replace("\\", "/"))
        except Exception:
            pass
    print("\nDone: %d of %d file(s) documented." % (ok, len(inputs)))
    return 0 if ok == len(inputs) else 1


if __name__ == "__main__":
    sys.exit(main())
