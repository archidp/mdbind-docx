"""Conversione di formule LaTeX semplici in equazioni Word (OMML)."""

from lxml import etree

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε", "eta": "η",
    "theta": "θ", "lambda": "λ", "mu": "μ", "nu": "ν", "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ",
    "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ",
    "Theta": "Θ", "Lambda": "Λ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "cdot": "·", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "leq": "≤", "le": "≤", "geq": "≥",
    "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈", "simeq": "≃", "sim": "∼", "equiv": "≡",
    "propto": "∝", "infty": "∞", "rightarrow": "→", "to": "→", "leftarrow": "←", "Rightarrow": "⇒",
    "sum": "∑", "prod": "∏", "int": "∫", "partial": "∂", "nabla": "∇", "degree": "°", "circ": "∘",
    "%": "%", "$": "$", "&": "&", "_": "_", "{": "{", "}": "}", "#": "#", ",": " ", ";": " ",
    ":": " ", "quad": " ", "qquad": "  ", " ": " ", "ldots": "…", "dots": "…", "cdots": "⋯",
    "!": "", "lvert": "|", "rvert": "|", "vert": "|", "mid": "|", "|": "‖", "lVert": "‖", "rVert": "‖",
    "Vert": "‖", "ast": "∗", "star": "⋆", "bullet": "•", "cdotp": "·", "geqslant": "≥", "leqslant": "≤",
    "ll": "≪", "gg": "≫", "in": "∈", "notin": "∉", "subset": "⊂", "cup": "∪", "cap": "∩", "forall": "∀",
    "exists": "∃", "uparrow": "↑", "downarrow": "↓", "leftrightarrow": "↔", "Leftrightarrow": "⇔",
    "therefore": "∴", "angle": "∠", "perp": "⊥", "parallel": "∥", "ohm": "Ω", "micro": "µ",
    "kappa": "κ", "zeta": "ζ", "xi": "ξ", "Xi": "Ξ", "iota": "ι", "upsilon": "υ", "vartheta": "ϑ",
    "varrho": "ϱ", "varsigma": "ς", "lbrace": "{", "rbrace": "}", "langle": "⟨", "rangle": "⟩",
    "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉", "textdegree": "°", "euro": "€",
}
STYLE = {"mathbf", "mathit", "boldsymbol", "bm", "mathcal", "mathbb", "mathsf", "displaystyle", "textstyle"}
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303",
           "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308"}
FUNCTIONS = {"sin", "cos", "tan", "log", "ln", "exp", "max", "min", "lim", "det"}
TEXT = {"text", "mathrm", "textrm", "operatorname", "mbox", "rm"}


def _el(tag, parent=None, **attrs):
    node = etree.Element(f"{{{M}}}{tag}") if parent is None else etree.SubElement(parent, f"{{{M}}}{tag}")
    for key, value in attrs.items():
        node.set(f"{{{M}}}{key}", value)
    return node


def _run(text, plain=False):
    run = _el("r")
    if plain:
        props = _el("rPr", run)
        _el("sty", props, val="p")
    wprops = etree.SubElement(run, f"{{{W}}}rPr")
    fonts = etree.SubElement(wprops, f"{{{W}}}rFonts")
    for key in ("ascii", "hAnsi"):
        fonts.set(f"{{{W}}}{key}", "Cambria Math")
    node = _el("t", run)
    node.text = text
    if text != text.strip():
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return run


class _Parser:
    def __init__(self, text):
        self.text, self.i = text, 0

    def peek(self):
        return self.text[self.i] if self.i < len(self.text) else ""

    def command(self):
        self.i += 1
        start = self.i
        if self.peek().isalpha():
            while self.peek().isalpha():
                self.i += 1
        else:
            self.i += 1
        return self.text[start:self.i]

    def skip_spaces(self):
        while self.peek() == " ":
            self.i += 1

    def raw_group(self):
        """Testo letterale fra graffe (per \\text)."""
        self.skip_spaces()
        if self.peek() != "{":
            return ""
        depth, start = 0, self.i + 1
        while self.i < len(self.text):
            char = self.text[self.i]
            depth += char == "{"
            depth -= char == "}"
            self.i += 1
            if depth == 0:
                return self.text[start:self.i - 1]
        return self.text[start:]

    def optional(self):
        """Argomento facoltativo fra quadre, es. \\sqrt[3]{x}."""
        self.skip_spaces()
        if self.peek() != "[":
            return None
        self.i += 1
        return self.sequence("]")

    def argument(self):
        """Un gruppo {…}, un comando o un singolo carattere."""
        self.skip_spaces()
        char = self.peek()
        if char == "{":
            self.i += 1
            return self.sequence("}")
        if char == "\\":
            return self.atoms_for_command(self.command())
        if char:
            self.i += 1
            return [("t", char, False)]
        return []

    def atoms_for_command(self, name):
        if name == "frac":
            num, den = self.argument(), self.argument()
            node = _el("f")
            for tag, part in (("num", num), ("den", den)):
                _el(tag, node).extend(_build(part))
            return [node]
        if name == "sqrt":
            node = _el("rad")
            props = _el("radPr", node)
            degree = self.optional()
            if degree is None:
                _el("degHide", props, val="1")
            _el("deg", node).extend(_build(degree or []))
            _el("e", node).extend(_build(self.argument()))
            return [node]
        if name in ("bar", "overline", "underline"):
            node = _el("bar")
            _el("pos", _el("barPr", node), val="bot" if name == "underline" else "top")
            _el("e", node).extend(_build(self.argument()))
            return [node]
        if name in ACCENTS:
            node = _el("acc")
            _el("chr", _el("accPr", node), val=ACCENTS[name])
            _el("e", node).extend(_build(self.argument()))
            return [node]
        if name in STYLE:
            return [] if name.endswith("style") else self.argument()
        if name in TEXT:
            return [("t", self.raw_group(), True)]
        if name in ("left", "right", "big", "Big", "bigl", "bigr", "Bigl", "Bigr", "bigg", "Bigg"):
            self.skip_spaces()
            if self.peek() == ".":
                self.i += 1
            return []
        if name in FUNCTIONS:
            return [("t", name, True)]
        return [("t", SYMBOLS.get(name, "\\" + name), name not in SYMBOLS)]

    def sequence(self, stop=""):
        atoms = []
        while self.i < len(self.text):
            char = self.peek()
            if stop and char == stop:
                self.i += 1
                break
            if char in "_^":
                base = atoms.pop() if atoms else ("t", "", False)
                if isinstance(base, tuple) and len(base[1]) > 1:
                    atoms.append((base[0], base[1][:-1], base[2]))
                    base = (base[0], base[1][-1], base[2])
                scripts = {}
                while self.peek() in ("_", "^") and self.peek() not in scripts:
                    key = self.peek()
                    self.i += 1
                    scripts[key] = self.argument()
                    self.skip_spaces()
                if scripts.get("^") == [("t", "∘", False)]:
                    scripts.pop("^")
                    if not scripts:
                        atoms.extend([base, ("t", "°", False)])
                        continue
                    atoms.append(_script(base, scripts.get("_"), None))
                    atoms.append(("t", "°", False))
                    continue
                atoms.append(_script(base, scripts.get("_"), scripts.get("^")))
            elif char == "\\":
                atoms.extend(self.atoms_for_command(self.command()))
            elif char == "{":
                self.i += 1
                atoms.extend(self.sequence("}"))
            elif char == " ":
                self.i += 1
            else:
                self.i += 1
                atoms.append(("t", char, False))
        return atoms


def _script(base, sub, sup):
    tag = "sSubSup" if sub and sup else "sSub" if sub else "sSup"
    node = _el(tag)
    _el("e", node).extend(_build([base]))
    if sub:
        _el("sub", node).extend(_build(sub))
    if sup:
        _el("sup", node).extend(_build(sup))
    return node


def _build(atoms):
    """Unisce i caratteri consecutivi in un solo run OMML."""
    out, text, plain = [], "", None
    for atom in atoms:
        if isinstance(atom, tuple):
            if text and atom[2] != plain:
                out.append(_run(text, plain))
                text = ""
            text, plain = text + atom[1], atom[2]
        else:
            if text:
                out.append(_run(text, plain))
                text = ""
            out.append(atom)
    if text:
        out.append(_run(text, plain))
    return out


def latex_to_omml(latex, display=False):
    """Restituisce un elemento m:oMath (o m:oMathPara) per la formula."""
    node = _el("oMath")
    node.extend(_build(_Parser(latex.strip()).sequence()))
    if not display:
        return node
    para = _el("oMathPara")
    para.append(node)
    return para


def latex_to_text(latex):
    """Versione testuale leggibile, per l'anteprima HTML dell'editor."""
    parser = _Parser(latex.strip())
    atoms = parser.sequence()

    def flat(items):
        result = ""
        for item in items:
            if isinstance(item, tuple):
                result += item[1]
            else:
                result += "".join(node.text or "" for node in item.iter(f"{{{M}}}t"))
        return result
    return flat(atoms)


def _html(node):
    import html as _h
    name = etree.QName(node).localname
    kids = {etree.QName(c).localname: c for c in node}
    inner = lambda key: "".join(_html(c) for c in kids[key]) if key in kids else ""
    if name == "t":
        return _h.escape(node.text or "")
    if name == "sSub":
        return f"{inner('e')}<sub>{inner('sub')}</sub>"
    if name == "sSup":
        return f"{inner('e')}<sup>{inner('sup')}</sup>"
    if name == "sSubSup":
        return f"{inner('e')}<sub>{inner('sub')}</sub><sup>{inner('sup')}</sup>"
    if name == "f":
        return f"({inner('num')})/({inner('den')})"
    if name == "rad":
        degree = inner('deg')
        return (f"<sup>{degree}</sup>" if degree else "") + f"√({inner('e')})"
    if name == "bar":
        return f"<span style=\"text-decoration: overline\">{inner('e')}</span>"
    if name == "acc":
        mark = kids["accPr"][0].get(f"{{{M}}}val") if "accPr" in kids else ""
        return inner('e') + _h.escape(mark or "")
    if name in ("rPr", "fPr", "radPr", "sSubPr", "sSupPr", "sSubSupPr", "deg", "barPr", "accPr"):
        return ""
    return "".join(_html(c) for c in node)


def latex_to_html(latex):
    """Formula in HTML semplice (pedici, apici) per l'anteprima dell'editor."""
    try:
        return "<i>" + _html(latex_to_omml(latex)) + "</i>"
    except Exception:
        import html as _h
        return "<code>" + _h.escape(latex) + "</code>"
