"""Analisi Markdown, anteprima HTML e risoluzione delle risorse del vault."""

import html
import re
from pathlib import Path
from urllib.parse import unquote, urlsplit

from markdown_it import MarkdownIt
from mdit_py_plugins.dollarmath import dollarmath_plugin
from mdit_py_plugins.footnote import footnote_plugin
from mdit_py_plugins.front_matter import front_matter_plugin

from .drawings import DRAWING_EXTENSIONS
from .formule import latex_to_html

WIKI = re.compile(r"(!?)\[\[([^\]\n|]+)(?:\|([^\]\n]*))?\]\]")
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".svg"}
MEDIA_EXTENSIONS = IMAGE_EXTENSIONS | DRAWING_EXTENSIONS
CALLOUT = re.compile(r"\[!([\w-]+)\][+-]?[ \t]*")
COMMENT = re.compile(r"%%.*?%%", re.S)
CONTENT_DEFAULTS = dict(hide_callouts=True, keep_callouts="quote, cite", hide_comments=True,
                        local_links="testo", strip_heading_numbers=False, forbidden="",
                        preview_colors=True)


TABLE_ROW = re.compile(r"[ \t>]*\|")
FENCE = re.compile(r"[ \t>]*(`{3,}|~{3,})")
# Formula in linea come la riconosce dollarmath (allow_space=False, allow_digits=False), oppure codice in linea.
INLINE_MATH = re.compile(r"(`+).*?\1|(?<![\\$])(\$\$?)(?![\s$])((?:\\.|[^$\\\n])+?)(?<![\s\\])\2(?![\d$])")


def protect_table_math(text):
    """Nelle righe di tabella il ``|`` dentro una formula ($|x|$) non deve separare le celle.

    Lo sostituisce con ``\\vert{}``, che le formule rendono con lo stesso carattere.
    """
    if "|" not in text or "$" not in text:
        return text
    lines, fence = text.split("\n"), None
    for number, line in enumerate(lines):
        opening = FENCE.match(line)
        if opening:
            mark = opening[1]
            if fence is None:
                fence = mark
            elif mark[0] == fence[0] and len(mark) >= len(fence):
                fence = None
            continue
        if fence is None and "$" in line and TABLE_ROW.match(line):
            lines[number] = INLINE_MATH.sub(
                lambda m: m[0] if m[1] else m[2] + re.sub(r"(?<!\\)\|", r"\\vert{}", m[3]) + m[2], line)
    return "\n".join(lines)


def content_options(data):
    """Opzioni di contenuto del progetto con i valori predefiniti."""
    return dict(CONTENT_DEFAULTS, **(data or {}))


# Colori dell'evidenziazione manuale: nome → (sfondo in Obsidian/anteprima, evidenziatore di Word)
MARK_COLORS = {"giallo": ("#FFF3A3", "YELLOW"), "verde": ("#BBFABB", "BRIGHT_GREEN"),
               "rosso": ("#FF8A8A", "RED"), "celeste": ("#ADDEFF", "TURQUOISE")}
MARK_HTML = re.compile(r'<mark\s+style="background(?:-color)?:\s*(#[0-9A-Fa-f]{6})(?:[0-9A-Fa-f]{2})?\s*;?\s*">')


def mark_color(value):
    """Nome del colore di evidenziazione più vicino al codice esadecimale."""
    value = value.upper()
    for name, (hex_code, _) in MARK_COLORS.items():
        if hex_code == value:
            return name
    red, green, blue = (int(value[i:i + 2], 16) for i in (1, 3, 5))
    if blue > red and blue > green - 10:
        return "celeste"
    if red > green + 40:
        return "rosso"
    if green > red + 30:
        return "verde"
    return "giallo"


def mark_html_rule(state, silent):
    """Evidenziazione colorata <mark style="background: #...">testo</mark> (formato Obsidian/Highlightr)."""
    start = state.pos
    match = MARK_HTML.match(state.src, start, state.posMax)
    if not match:
        return False
    end = state.src.find("</mark>", match.end(), state.posMax)
    if end < 0:
        return False
    if not silent:
        name = mark_color(match[1])
        token = state.push("mark_open", "mark", 1)
        token.meta["color"] = name
        token.attrSet("style", f"background-color:{MARK_COLORS[name][0]}")
        old_max = state.posMax
        state.pos, state.posMax = match.end(), end
        state.md.inline.tokenize(state)
        state.posMax = old_max
        state.push("mark_close", "mark", -1)
    state.pos = end + len("</mark>")
    return True


def mark_rule(state, silent):
    """Evidenziazione Obsidian ==testo== (mark_open/mark_close, <mark> in HTML)."""
    start = state.pos
    if state.src.startswith("===", start) or not state.src.startswith("==", start):
        return False
    end = state.src.find("==", start + 2, state.posMax)
    if end < 0 or end == start + 2 or state.src[start + 2].isspace() or state.src[end - 1].isspace():
        return False
    if not silent:
        token = state.push("mark_open", "mark", 1)
        token.markup = "=="
        token.meta["color"] = "giallo"
        token.attrSet("style", f"background-color:{MARK_COLORS['giallo'][0]}")
        old_max = state.posMax
        state.pos, state.posMax = start + 2, end
        state.md.inline.tokenize(state)
        state.posMax = old_max
        state.push("mark_close", "mark", -1).markup = "=="
    state.pos = end + 2
    return True


def wiki_rule(state, silent):
    match = WIKI.match(state.src, state.pos, state.posMax)
    if not match:
        return False
    if not silent:
        token = state.push("wiki", "", 0)
        token.meta = dict(embed=bool(match[1]), target=match[2], alias=match[3])
        token.content = match[0]
    state.pos = match.end()
    return True


class Markdown:
    def __init__(self, vault, overrides=None, options=None):
        """``options`` attiva le regole di impaginazione (note di lavoro escluse).

        Senza opzioni il testo resta completo, come serve all'anteprima dell'editor.
        """
        self.vault = Path(vault).resolve()
        self.overrides = overrides or {}
        self.options = options
        keep = (options or {}).get("keep_callouts", "")
        self.keep_callouts = {item.strip().casefold() for item in keep.split(",") if item.strip()}
        self.issues = []
        self.resources = set()
        self.engine = (MarkdownIt("commonmark", {"html": False})
                       .enable("table").enable("strikethrough")
                       .use(footnote_plugin).use(front_matter_plugin)
                       .use(dollarmath_plugin, allow_space=False, allow_digits=False, double_inline=True))
        self.engine.inline.ruler.before("link", "wiki", wiki_rule)
        self.engine.inline.ruler.before("emphasis", "mark", mark_rule)
        self.engine.inline.ruler.before("mark", "mark_html", mark_html_rule)
        self.engine.add_render_rule("wiki", self.render_note)
        self.engine.add_render_rule("cam_edit", self.render_edit)
        self.engine.add_render_rule("image", self.render_media)
        for rule in ("math_inline", "math_inline_double"):
            self.engine.add_render_rule(rule, lambda r, t, i, o, e: latex_to_html(t[i].content))
        self.engine.add_render_rule("math_block", lambda r, t, i, o, e: "<p align=\"center\">" + latex_to_html(t[i].content) + "</p>")
        self.index = None
        self.note_group = 0

    @staticmethod
    def render_edit(renderer, tokens, index, options, env):
        meta = tokens[index].meta
        return f'<p><a href="cam-edit:{meta["line"]}">{meta["label"]}</a></p>'

    @staticmethod
    def render_note(renderer, tokens, index, options, env):
        token = tokens[index]
        return '<a href="' + html.escape(token.meta["href"], quote=True) + '">' + html.escape(token.content) + '</a>' if token.meta.get("href") else html.escape(token.content)

    @staticmethod
    def render_media(renderer, tokens, index, options, env):
        token = tokens[index]
        path = token.meta.get("file")
        if path and path.suffix.lower() in DRAWING_EXTENSIONS:
            href = html.escape(path.as_uri(), quote=True)
            label = html.escape(token.attrGet("alt") or token.content or path.stem)
            return f'<a href="{href}">{label} · Excalidraw</a>'
        return renderer.image(tokens, index, options, env)

    def resolve(self, name, source, wiki=False):
        name = unquote(name).replace("\\", "/")
        paths = [Path(name)]
        if wiki and not paths[0].suffix:
            paths.append(Path(name + ".md"))
        for root in (source.parent, self.vault):
            for path in paths:
                candidate = (root / path).resolve()
                if candidate.is_file():
                    self.resources.add(candidate)
                    return candidate
        if wiki:
            if self.index is None:
                self.index = {}
                for path in self.vault.rglob("*"):
                    if path.is_file():
                        self.index.setdefault(path.name.casefold(), []).append(path.resolve())
            matches = {match for path in paths for match in self.index.get(path.name.casefold(), [])
                       if match.as_posix().casefold().endswith("/" + path.as_posix().casefold())}
            if len(matches) == 1:
                candidate = matches.pop()
                self.resources.add(candidate)
                return candidate
            if matches:
                choices = ", ".join(str(p.relative_to(self.vault)) for p in sorted(matches))
                self.issues.append(f"{source.name}: riferimento ambiguo {name}. Specifica il percorso: {choices}")
                return None
        self.issues.append(f"{source.name}: riferimento mancante {name}")
        return None

    def parse(self, text, source, stack=()):
        source = Path(source).resolve()
        rendered_text = re.sub(r"(?m)^[ \t]*<!-- /?cam:protetto -->[ \t]*$", "", text)
        if self.options and self.options.get("hide_comments"):
            rendered_text = COMMENT.sub(lambda match: "\n" * match[0].count("\n"), rendered_text)
        tokens = self.engine.parse(protect_table_math(rendered_text))
        if self.options and self.options.get("hide_callouts"):
            tokens = self.filter_callouts(tokens)
        self.note_group += 1
        note_group = self.note_group
        output = []
        for index, token in enumerate(tokens):
            children = token.children or []
            if token.type == "inline" and len(children) == 1 and children[0].type == "wiki":
                child = children[0]
                name = child.meta["target"].split("#", 1)[0]
                if child.meta["embed"] and Path(name).suffix.lower() not in MEDIA_EXTENSIONS:
                    target = self.resolve(name, source, wiki=True)
                    if target and target not in (*stack, source):
                        try:
                            embedded = self.overrides[target] if target in self.overrides else target.read_text(encoding="utf-8-sig")
                            blocks = self.parse(embedded, target, (*stack, source))
                        except (OSError, UnicodeError) as exc:
                            self.issues.append(f"{target.name}: {exc}")
                        else:
                            if output and output[-1].type == "paragraph_open":
                                output.pop()
                                for block in blocks:
                                    block.meta["embedded"] = True
                                output.extend(blocks)
                                tokens[index + 1].type = "cam_skip"
                                continue
                    elif target:
                        self.issues.append(f"{source.name}: incorporamento circolare di {name}")
            if token.type == "cam_skip":
                continue
            if token.type == "footnote_open":
                token.meta["group"] = note_group
            for child in children:
                if child.type == "footnote_ref":
                    child.meta["group"] = note_group
                elif child.type == "wiki":
                    name, _, fragment = child.meta["target"].partition("#")
                    path = self.resolve(name, source, wiki=True) if name else source
                    alias = child.meta["alias"]
                    if child.meta["embed"] and Path(name).suffix.lower() in MEDIA_EXTENSIONS:
                        child.type, child.tag = "image", "img"
                        child.children = []
                        child.attrSet("alt", alias if alias and not alias.isdecimal() else Path(name).stem)
                        child.meta["width"] = min(int(alias), 10000) if alias and alias.isdecimal() and len(alias) <= 6 else None
                        if child.meta["width"]:
                            child.attrSet("width", child.meta["width"])
                        child.meta["file"] = path
                        child.attrSet("src", path.as_uri() if path else "")
                    else:
                        if child.meta["embed"] and path:
                            self.issues.append(f"{source.name}: inserisci l’incorporamento di nota in un paragrafo dedicato ({name}).")
                        child.content = alias or child.meta["target"]
                        child.meta["href"] = (path.as_uri() + ("#" + fragment if fragment else "")) if path else ""
                elif child.type == "image":
                    value = child.attrGet("src")
                    if urlsplit(value).scheme:
                        self.issues.append(f"{source.name}: usa un file locale per l’immagine {value}")
                        child.attrSet("src", "")
                        continue
                    path = self.resolve(value, source)
                    child.meta["file"] = path
                    child.attrSet("src", path.as_uri() if path else "")
                elif child.type == "link_open":
                    value = child.attrGet("href")
                    parsed = urlsplit(value)
                    if not parsed.scheme and parsed.path:
                        path = self.resolve(parsed.path, source)
                        if path:
                            child.attrSet("href", path.as_uri() + ("#" + parsed.fragment if parsed.fragment else ""))
            output.append(token)
        return output

    def filter_callouts(self, tokens):
        """Toglie i callout Obsidian (note di lavoro); quelli da conservare restano citazioni."""
        output, skip = [], None
        for index, token in enumerate(tokens):
            if skip is not None:
                if token.type == "blockquote_close" and token.level == skip:
                    skip = None
                continue
            if (token.type == "blockquote_open" and index + 2 < len(tokens)
                    and tokens[index + 1].type == "paragraph_open" and tokens[index + 2].type == "inline"):
                inline = tokens[index + 2]
                match = CALLOUT.match(inline.content)
                if match:
                    if match[1].casefold() not in self.keep_callouts:
                        skip = token.level
                        continue
                    inline.content = inline.content[match.end():]
                    children = inline.children or []
                    if children and children[0].type == "text":
                        children[0].content = CALLOUT.sub("", children[0].content, count=1)
                        if not children[0].content.strip():
                            del children[0]
                            if children and children[0].type in ("softbreak", "hardbreak"):
                                del children[0]
            output.append(token)
        return output

    def preview(self, text, source):
        return self.engine.renderer.render(self.parse(text, source), self.engine.options, {})
