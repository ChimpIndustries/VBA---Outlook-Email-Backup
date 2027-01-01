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
  ("ByRef argument type mismatch"),
* a For Each variable that is not a Variant or an Object, or a parameter of a
  user-defined type passed ByVal;

for Len of a number, which is its size in memory in VBA, not its digits;
and for one error at run time that LibreOffice does not have: VBA works out
"20 * 3600" as an Integer, which ends at 32,767 ("Overflow") - and likewise
any + - * of Integer or Byte variables, array elements and results (Hour, Asc).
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
# VBA works out + - * of two Integers (-32,768 to 32,767) as an Integer, and of
# two Bytes (0 to 255) as a Byte - even where the result goes into a Long or a
# Double.  A whole number up to 32,767 is an Integer, and so is what Asc, Hour or
# Year gives.  Each expression is worked out with the smallest and the biggest
# value its parts can have; one that can leave its type's range is reported,
# whether or not that value ever comes up.  (With a Long or a Double in it -
# 3600# instead of 3600 - there is no such limit.)

SMALL = {"byte": (0, 255), "integer": (-32768, 32767), "boolean": (-1, 0)}
RESULTS = {"asc": (-32768, 32767), "ascw": (-32768, 32767), "ascb": (0, 255), "cint": (-32768, 32767),
           "cbyte": (0, 255), "year": (100, 9999), "month": (1, 12), "day": (1, 31), "hour": (0, 23),
           "minute": (0, 59), "second": (0, 59), "weekday": (1, 7), "sgn": (-1, 1), "strcomp": (-1, 1),
           "freefile": (0, 511)}
PRECEDENCE = {"imp": 1, "eqv": 1, "xor": 1, "or": 1, "and": 2, "=": 4, "<>": 4, "<": 4, ">": 4, "<=": 4, ">=": 4,
              "like": 4, "is": 4, "&": 5, "+": 6, "-": 6, "mod": 7, "\\": 8, "*": 9, "/": 9, "^": 11}
KEYWORDS = set("if then else elseif select case for each in to step do loop while until with set let call redim "
               "preserve open close get put print on error goto resume exit end next dim static const".split())
TOKEN_RE = re.compile(r'"[^"]*"|&[Hh][0-9A-Fa-f]+&?|(?:\d+\.?\d*|\.\d+)(?:[EeDd][+-]?\d+)?[%&!#@^]?|'
                      r"[A-Za-z]\w*|<=|>=|<>|:=|\S")


class SmallNumbers:
    """Works out the expressions of one statement.  A value is (kind, lowest,
    highest) for an Integer or a Byte, and None for anything else."""

    def __init__(self, text, names, report):
        self.tokens = TOKEN_RE.findall(text)
        self.i = 0
        self.names = names
        self.report = report

    def peek(self):
        return self.tokens[self.i].lower() if self.i < len(self.tokens) else ""

    def values(self, end=""):
        """The expressions from here to the end (or to the closing bracket)."""
        out = []
        while self.i < len(self.tokens) and self.peek() != end:
            start = self.i
            out.append(self.expression(1))
            if self.i == start or self.peek() == ",":
                self.i += 1
        self.i += 1
        return out

    def expression(self, lowest):
        start = self.i
        sign = self.peek()
        if sign in ("-", "+", "not"):
            self.i += 1
            value = self.expression(3 if sign == "not" else 10)
            if sign == "-" and value:
                value = ("integer", -value[2], min(-value[1], 32767))
        else:
            value = self.operand()
        while PRECEDENCE.get(self.peek(), 0) >= lowest:
            op = self.peek()
            self.i += 1
            value = self.combine(op, value, self.expression(PRECEDENCE[op] + 1), start)
        return value

    def operand(self):
        word = self.peek()
        if not word or word in KEYWORDS or word in PRECEDENCE or word in ",):;":
            return None
        self.i += 1
        if word == "(":
            inside = self.values(")")
            return inside[0] if len(inside) == 1 else None
        if word.isdigit() and int(word) <= 32767:
            return ("integer", int(word), int(word))
        if re.fullmatch(r"&h[0-9a-f]+", word) and int(word[2:], 16) <= 0xFFFF:
            n = (int(word[2:], 16) + 0x8000) % 0x10000 - 0x8000
            return ("integer", n, n)
        if not word[0].isalpha():
            return None
        value = self.names.get(word)
        while self.peek() in ("(", "."):
            self.i += 1
            if self.tokens[self.i - 1] == ".":
                value = self.names.get("." + self.peek())
                self.i += 1
            else:
                inside = self.values(")")
                if word in ("abs", "int", "fix") and word not in self.names and inside and inside[0]:
                    kind, low, high = inside[0]
                    value = (kind, 0, max(abs(low), high)) if word == "abs" else inside[0]
        return value

    def combine(self, op, a, b, start):
        if op in ("=", "<>", "<", ">", "<=", ">=", "like", "is"):
            return ("integer", -1, 0)
        if not a or not b or op in ("/", "^", "&"):
            return None
        kind = "byte" if a[0] == b[0] == "byte" else "integer"
        biggest = max(abs(a[1]), abs(a[2]))
        if op == "mod":
            biggest = min(biggest, max(abs(b[1]), abs(b[2])) - 1)
        if op in ("mod", "\\"):
            return (kind, 0 if min(a[1], b[1]) >= 0 else -biggest, biggest)
        if op not in ("+", "-", "*"):                     # And, Or ...
            return (kind,) + SMALL[kind]
        ends = {"+": (a[1] + b[1], a[2] + b[2]), "-": (a[1] - b[2], a[2] - b[1]),
                "*": [x * y for x in a[1:] for y in b[1:]]}[op]
        low, high = SMALL[kind]
        if min(ends) < low or max(ends) > high:
            self.report(f"{' '.join(self.tokens[start:self.i])} overflows {'a Byte' if kind == 'byte' else 'an Integer'}")
            return None                                   # (reported once)
        return (kind, min(ends), max(ends))


def integer_overflows(text):
    found = []

    def small(types, prefix=""):
        """name -> its range, for the names declared with a small type"""
        return {prefix + name: (("byte" if t == "byte" else "integer",) + SMALL[t] if t in SMALL else None)
                for name, (t, _) in types.items()}

    def check(n, s, names):
        return SmallNumbers(s, names, lambda what: found.append(f"line {n}: {what}")).values()

    def constants(n, s, names):
        """Const A As Long = 1, B = 2: checks them, and adds them to the names"""
        for part in split_top_level(s):
            m = re.match(r"\s*(\w+)(?:\s+As\s+(\w+))?\s*=\s*(.*)", part, re.I)
            if m:
                value = (check(n, m.group(3), names) or [None])[0]
                kind = (m.group(2) or "").lower()
                names[m.group(1).lower()] = value if not kind or kind in SMALL else None

    module = {name: ("byte" if name in ("ascb", "cbyte") else "integer",) + r for name, r in RESULTS.items()}
    lines = [(n, s.strip()) for n, s in logical_lines(text) if s.strip()]
    procs, body, in_type = [], [], False
    for n, s in lines:                                    # first every name the whole module knows
        m = PROC_RE.match(s)
        if m and not END_RE.match(s):
            types = {}
            for part in split_top_level(m.group(3) or ""):
                pm = PARAM_RE.match(part.strip())
                if pm:
                    types[pm.group(4).lower()] = ((pm.group(6) or "Variant").lower(), bool(pm.group(5)))
            result = re.search(r"(?i)\)\s+As\s+(\w+)\s*$", s)
            module.update(small({m.group(2).lower(): ((result.group(1) if result else "Variant").lower(), False)}))
            body = []
            procs.append((types, body))
        elif END_RE.match(s):
            body = None
        elif procs and body is not None:
            for part in re.split(r":(?!=)", s):
                m = re.match(r"(?i)^\s*(?:Dim|Static)\s+(.*)", part)
                if m:
                    procs[-1][0].update(declared_types(m.group(1)))
            body.append((n, s))
        elif re.match(r"(?i)^(?:(?:Public|Private)\s+)?Type\s+\w+$", s):
            in_type = True
        elif re.match(r"(?i)^End\s+Type\b", s):
            in_type = False
        elif in_type:
            module.update(small(declared_types(s), "."))
        elif re.match(r"(?i)^(?:(?:Public|Private|Global)\s+)?Const\s", s):
            constants(n, re.sub(r"(?i)^.*?\bConst\s+", "", s), module)
        elif re.match(r"(?i)^(?:Public|Private|Dim|Global)\s", s):
            module.update(small(declared_types(s.split(None, 1)[1])))
        else:
            check(n, s, module)
    for types, body in procs:                             # then each procedure, with its own names
        names = dict(module, **small(types))
        for n, s in body:
            for part in re.split(r":(?!=)", s):
                m = re.match(r"(?i)^\s*Const\s+(.*)", part)
                if m:
                    constants(n, m.group(1), names)
                elif not re.match(r"(?i)^\s*(?:Dim|Static)\s", part):
                    check(n, part, names)
    return found


# --- "For Each control variable must be Variant or Object", ... --------------

NUMBERS = {"byte", "integer", "long", "longlong", "single", "double", "currency", "date", "boolean"}


def other_differences(text):
    found, module, names, inside = [], {}, {}, False
    lines = [(n, s.strip()) for n, s in logical_lines(text) if s.strip()]
    records = {m.group(1).lower() for _, s in lines
               for m in [re.match(r"(?i)^(?:(?:Public|Private)\s+)?Type\s+(\w+)$", s)] if m}
    for n, s in lines:
        m = PROC_RE.match(s)
        if m and not END_RE.match(s):
            inside, names = True, dict(module)
            for part in split_top_level(m.group(3) or ""):
                pm = PARAM_RE.match(part.strip())
                if pm:
                    kind = (pm.group(6) or "Variant").lower()
                    names[pm.group(4).lower()] = (kind, bool(pm.group(5)))
                    if kind in records and (pm.group(2) or "").lower().startswith("byval"):
                        found.append(f"line {n}: {pm.group(4)}, a {pm.group(6)}, is passed ByVal")
            continue
        if END_RE.match(s):
            inside = False
            continue
        m = re.match(r"(?i)^(?:Dim|Static|Public|Private|Global)\s+(?!Const\b|Type\b|Enum\b|Declare\b)(.*)", s)
        if m:
            (names if inside else module).update(declared_types(m.group(1)))
        m = re.match(r"(?i)^For\s+Each\s+(\w+)\s", s)
        if m and names.get(m.group(1).lower(), ("variant",))[0] not in ("variant", "object"):
            found.append(f"line {n}: the For Each variable {m.group(1)} is neither a Variant nor an Object")
        for m in re.finditer(r"(?i)\bLenB?\((\w+)\)", s):
            if names.get(m.group(1).lower(), ("",))[0] in NUMBERS:
                found.append(f"line {n}: {m.group(0)} is the size of a number in memory")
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
