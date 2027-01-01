"""Static checks for compile errors that Microsoft VBA reports but LibreOffice
Basic lets through, so the LibreOffice test run alone would not catch them:

* a declaration (Dim, Const, Type, ...) after the first procedure
  ("Only comments may appear after End Sub, End Function, or End Property"),
* the same name declared twice in one procedure or at module level,
  or a local variable named like its own function ("Duplicate declaration"),
* a module-level variable or constant named like a procedure
  ("Ambiguous name detected"),
* the same line label twice in one procedure ("Duplicate label"),
* a variable of another type passed to a ByRef parameter
  ("ByRef argument type mismatch");

and for one error at run time that LibreOffice does not have: VBA works out
"20 * 3600" as an Integer, which ends at 32,767 ("Overflow").
"""

import collections
import re

PROC_RE = re.compile(r"(?i)^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
                     r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)\s*(?:\((.*)\))?")
END_RE = re.compile(r"(?i)^End\s+(Sub|Function|Property)\b")


def logical_lines(text):
    """(first line number, statement text) with strings blanked, comments
    removed and " _" continuations joined."""
    out, buf, start = [], "", 0
    for n, line in enumerate(text.replace("\r\n", "\n").split("\n"), 1):
        code = re.sub(r'"[^"]*"', '""', line).split("'")[0].rstrip()
        if not buf:
            start = n
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        out.append((start, buf + code))
        buf = ""
    return out


def split_top_level(text):
    parts, depth, cur = [], 0, ""
    for ch in text:
        depth += (ch == "(") - (ch == ")")
        if ch == "," and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    return parts + [cur]


def declared_names(rest):
    names = []
    for part in split_top_level(rest):
        m = re.match(r"\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(?:ParamArray\s+)?(?:WithEvents\s+)?(\w+)", part)
        if m:
            names.append(m.group(1).lower())
    return names


def problems(text):
    found = []
    module_names = collections.Counter()
    proc_names = set()
    proc = None
    seen_proc = False
    for n, stmt in logical_lines(text):
        s = stmt.strip()
        if not s:
            continue
        m = PROC_RE.match(s)
        if m:
            kind = re.sub(r"\s+", " ", m.group(1)).lower()
            proc = {"name": m.group(2).lower(), "kind": kind,
                    "locals": collections.Counter(declared_names(m.group(3) or "")),
                    "labels": collections.Counter()}
            proc_names.add(proc["name"])
            seen_proc = True
            continue
        if END_RE.match(s):
            for name, count in proc["locals"].items():
                if count > 1:
                    found.append(f"{proc['name']}: '{name}' declared twice")
                if name == proc["name"] and proc["kind"] != "sub":
                    found.append(f"{proc['name']}: a local has the procedure's name")
            found += [f"{proc['name']}: label '{k}' used twice" for k, v in proc["labels"].items() if v > 1]
            proc = None
            continue
        if proc is None:
            if seen_proc:
                found.append(f"line {n}: code after the first procedure: {s[:60]}")
            m = re.match(r"(?i)^(?:(?:Public|Private|Global)\s+)?(Type|Enum)\s+(\w+)", s)
            if m:
                module_names[m.group(2).lower()] += 1
                continue
            m = re.match(r"(?i)^(?:(?:Public|Private|Global)\s+Const|Const)\s+(.*)", s)
            if m:
                for part in split_top_level(m.group(1)):
                    module_names[part.split()[0].lower()] += 1
                continue
            m = re.match(r"(?i)^(?:Public|Private|Dim|Global)\s+(?!Declare\b)(.*)", s)
            if m:
                for name in declared_names(m.group(1)):
                    module_names[name] += 1
            continue
        for part in re.split(r":(?!=)", s):
            part = part.strip()
            m = re.match(r"(?i)^(?:Dim|Static)\s+(.*)", part)
            if m:
                proc["locals"].update(declared_names(m.group(1)))
            m = re.match(r"(?i)^Const\s+(\w+)", part)
            if m:
                proc["locals"][m.group(1).lower()] += 1
        m = re.match(r"^([A-Za-z]\w*):(\s|$)", s)
        if m:
            proc["labels"][m.group(1).lower()] += 1
    found += [f"module level: '{k}' declared twice" for k, v in module_names.items() if v > 1]
    found += [f"module level: '{k}' is also a procedure" for k in module_names if k in proc_names]
    return found


# --- "Overflow" --------------------------------------------------------------
# A whole number up to 32,767 is an Integer in VBA, and so is the sum or product
# of two of them - even where the result goes into a Long or a Double.

def integer_overflows(text):
    found = []
    for n, s in logical_lines(text):
        for m in re.finditer(r"(?<![\w.#&!%@^])(\d+)\s*([*+])\s*(\d+)(?![\w.#&!@^])", s):
            a, b = int(m.group(1)), int(m.group(3))
            if max(a, b) <= 32767 < (a * b if m.group(2) == "*" else a + b):
                found.append(f"line {n}: {m.group(0)} overflows an Integer")
    return found


# --- "ByRef argument type mismatch" ----------------------------------------
# VBA refuses to compile a call that passes a variable to a ByRef parameter of
# another type (an Integer or a Variant to "ByRef n As Long", say).
# LibreOffice converts silently.  Checked for plain variables, array elements
# and Type members passed straight to a ByRef parameter.

PARAM_RE = re.compile(r"(?i)(Optional\s+)?(ByVal\s+|ByRef\s+)?(ParamArray\s+)?(\w+)(\(\))?"
                      r"(?:\s+As\s+(\w+(?:\.\w+)?))?")
DECL_RE = re.compile(r"\s*(?:WithEvents\s+)?(\w+)(\s*\([^)]*\))?(?:\s+As\s+(?:New\s+)?(\w+(?:\.\w+)?))?")


def parameters(signature):
    out = []
    for part in split_top_level(signature or ""):
        m = PARAM_RE.match(part.strip())
        if m:
            out.append({"byval": bool(m.group(2)) and m.group(2).lower().startswith("byval"),
                        "type": (m.group(6) or "Variant").lower(), "array": bool(m.group(5))})
    return out


def declared_types(rest):
    out = {}
    for part in split_top_level(rest):
        m = DECL_RE.match(part)
        if m:
            out[m.group(1).lower()] = ((m.group(3) or "Variant").lower(), bool(m.group(2)))
    return out


def byref_mismatches(text):
    lines = [(n, s.strip()) for n, s in logical_lines(text) if s.strip()]
    signatures = {}
    for n, s in lines:
        m = PROC_RE.match(s)
        if m:
            signatures[m.group(2).lower()] = parameters(m.group(3))

    module_types, udts, procs = {}, {}, []
    proc = udt = None
    for n, s in lines:
        if udt is not None:
            if re.match(r"(?i)^End\s+Type\b", s):
                udt = None
            else:
                udts[udt].update(declared_types(s))
            continue
        m = re.match(r"(?i)^(?:(?:Public|Private)\s+)?Type\s+(\w+)", s)
        if m and proc is None:
            udt = m.group(1).lower()
            udts[udt] = {}
            continue
        m = PROC_RE.match(s)
        if m:
            proc = {"name": m.group(2).lower(), "body": [],
                    "types": {}}
            for part in split_top_level(m.group(3) or ""):
                pm = PARAM_RE.match(part.strip())
                if pm:
                    proc["types"][pm.group(4).lower()] = ((pm.group(6) or "Variant").lower(), bool(pm.group(5)))
            procs.append(proc)
            continue
        if END_RE.match(s):
            proc = None
            continue
        if proc is None:
            m = re.match(r"(?i)^(?:Public|Private|Dim|Global)\s+(?!Const\b|Declare\b|Enum\b)(.*)", s)
            if m:
                module_types.update(declared_types(m.group(1)))
            continue
        for part in re.split(r":(?!=)", s):
            m = re.match(r"(?i)^\s*(?:Dim|Static)\s+(.*)", part)
            if m:
                proc["types"].update(declared_types(m.group(1)))
        proc["body"].append((n, s))

    def type_of(arg, proc):
        def lookup(name):
            return proc["types"].get(name.lower()) or module_types.get(name.lower())
        m = re.fullmatch(r"(\w+)(\(\))?", arg)
        if m:
            return lookup(m.group(1))
        m = re.fullmatch(r"(\w+)(?:\([^()]*\))?\.(\w+)", arg)
        if m:
            t = lookup(m.group(1))
            if t and t[0] in udts:
                return udts[t[0]].get(m.group(2).lower())
            return None
        m = re.fullmatch(r"(\w+)\([^()]*\)", arg)
        if m:
            t = lookup(m.group(1))
            return (t[0], False) if t and t[1] else None
        return None

    found = []
    for proc in procs:
        for n, s in proc["body"]:
            for name, params in signatures.items():
                for m in re.finditer(rf"(?i)\b{name}\b", s):
                    rest = s[m.end():]
                    if re.match(r"\s*\(", rest):
                        i, depth = rest.index("("), 0
                        for j in range(i, len(rest)):
                            depth += (rest[j] == "(") - (rest[j] == ")")
                            if depth == 0:
                                break
                        if rest[j + 1:].strip().startswith(","):
                            continue        # "Foo (a), b": not an argument list
                        args = rest[i + 1:j]
                    elif re.fullmatch(r"(?i)\s*(Call\s+)?", s[:m.start()]):
                        args = rest
                    else:
                        continue
                    for k, arg in enumerate(split_top_level(args)):
                        arg = re.sub(r"^\w+\s*:=\s*", "", arg.strip())
                        if k >= len(params) or params[k]["byval"] or not arg or arg.startswith("("):
                            continue
                        t = type_of(arg, proc)
                        p = params[k]
                        if t and (t[0] != p["type"] or (p["array"] and not t[1])):
                            found.append(f"line {n}: {arg} ({t[0]}) passed to {name}'s ByRef {p['type']}")
    return found
