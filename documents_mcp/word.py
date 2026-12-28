"""Word (.docx) reading and editing.

Edits change only word/document.xml. Every other part of the file is copied across unchanged.
"""

from __future__ import annotations

import copy
import io
import re
import zipfile

from lxml import etree

from .store import DocError

NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{NS}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MAIN = "word/document.xml"
MARKER = re.compile(r"^\s*(?:[\u2610\u2611\u2612\u2022\u25cf\u25aa\u25a1\u2713\u2714*\-\u2013]|\[[ xX]?\])\s+")
# Content that a plain-text replacement or removal would silently lose or break.
FRAGILE = {W + t for t in (
    "drawing", "pict", "object", "fldChar", "fldSimple", "hyperlink", "ins", "del", "sdt", "sectPr",
    "footnoteReference", "endnoteReference", "commentReference", "commentRangeStart", "commentRangeEnd",
    "bookmarkStart", "bookmarkEnd", "moveFrom", "moveTo", "sym")}


def _parser() -> etree.XMLParser:
    return etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)


def norm(text: str) -> str:
    text = MARKER.sub("", text.replace("\u2019", "'"))
    return " ".join(text.lower().split()).rstrip(" :.")


def clean(text: str) -> str:
    """One paragraph of plain text that XML can hold."""
    text = " ".join(re.sub(r"[\x00-\x1f\x7f\ufffe\uffff]", " ", text).split())
    if not text:
        raise DocError("The text is empty.")
    if len(text) > 5000:
        raise DocError("That is too long for one paragraph (5,000 characters at most).")
    return text


class WordDoc:
    def __init__(self, data: bytes):
        self.data = data
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                names = z.namelist()
                self.root = etree.fromstring(z.read(MAIN), _parser())
                styles = etree.fromstring(z.read("word/styles.xml"), _parser()) \
                    if "word/styles.xml" in names else None
        except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as exc:
            raise DocError("Word could not have saved this file normally: it is damaged or password-protected.") \
                from exc
        self.signed = any(n.startswith("_xmlsignatures/") for n in names)
        self.list_styles, self.heading_styles = self._styles(styles)
        # Text boxes are left out: their text is stored twice and sits outside the page flow.
        self.paras = [p for p in self.root.iter(W + "p")
                      if not any(a.tag == W + "txbxContent" for a in p.iterancestors())]

    @staticmethod
    def _styles(root) -> tuple[dict, set]:
        lists: dict[str, int] = {}
        headings: set[str] = set()
        if root is None:
            return lists, headings
        styles = {s.get(W + "styleId"): s for s in root.iter(W + "style")}
        for sid, style in styles.items():
            node, hops = style, 0
            while node is not None and hops < 20:
                name = node.find(W + "name")
                if name is not None and re.match(r"(heading \d|title$)", name.get(W + "val", "").lower()):
                    headings.add(sid)
                num = node.find(f"{W}pPr/{W}numPr")
                if num is not None and sid not in lists:
                    level = num.find(W + "ilvl")
                    lists[sid] = int(level.get(W + "val")) if level is not None else 0
                based = node.find(W + "basedOn")
                node = styles.get(based.get(W + "val")) if based is not None else None
                hops += 1
        return lists, headings

    # ---- what a paragraph is ----

    @staticmethod
    def text(p) -> str:
        out = []
        for el in p.iter():
            if el.tag not in (W + "t", W + "tab", W + "br", W + "noBreakHyphen"):
                continue
            ups = []
            for a in el.iterancestors():
                if a is p:
                    break
                ups.append(a.tag)
            if W + "txbxContent" in ups or W + "del" in ups or W + "moveFrom" in ups or W + "pPr" in ups:
                continue
            out.append(el.text or "" if el.tag == W + "t" else "-" if el.tag == W + "noBreakHyphen" else " ")
        return "".join(out)

    @staticmethod
    def _style(p) -> str | None:
        s = p.find(f"{W}pPr/{W}pStyle")
        return s.get(W + "val") if s is not None else None

    def level(self, p) -> int | None:
        """List level, or None when the paragraph is not a list item."""
        num = p.find(f"{W}pPr/{W}numPr")
        if num is not None:
            nid, lvl = num.find(W + "numId"), num.find(W + "ilvl")
            if nid is not None and nid.get(W + "val") == "0":
                return None  # numbering switched off for this paragraph
            return int(lvl.get(W + "val")) if lvl is not None else 0
        if self._style(p) in self.list_styles:
            return self.list_styles[self._style(p)]
        return 0 if MARKER.match(self.text(p)) else None

    @staticmethod
    def _on(rpr, tag: str) -> bool:
        el = rpr.find(W + tag) if rpr is not None else None
        return el is not None and el.get(W + "val") not in ("0", "false", "none")

    def _runs(self, p):
        return [r for r in p.iter(W + "r") if (r.findtext(W + "t") or "").strip()]

    def is_heading(self, i: int) -> bool:
        p = self.paras[i]
        if not self.text(p).strip() or self.level(p) is not None:
            return False
        if self._style(p) in self.heading_styles:
            return True
        runs = self._runs(p)
        if runs and all(self._on(r.find(W + "rPr"), "b") for r in runs):
            return True
        return i + 1 < len(self.paras) and self.level(self.paras[i + 1]) is not None

    def headings(self) -> list[int]:
        return [i for i in range(len(self.paras)) if self.is_heading(i)]

    def outline(self) -> list[dict]:
        rows = []
        for i, p in enumerate(self.paras):
            text = self.text(p)
            if not text.strip():
                continue
            row: dict = {"n": i, "text": text}
            level = self.level(p)
            if level is not None:
                row["list_level"] = level
            elif self.is_heading(i):
                row["heading"] = True
            runs = self._runs(p)
            if runs and all(self._on(r.find(W + "rPr"), "strike") for r in runs):
                row["crossed_out"] = True
            rows.append(row)
        return rows

    def plain(self) -> str:
        return "\n".join(self.text(p) for p in self.paras)

    # ---- edits ----

    def _new_like(self, model, text: str):
        """A paragraph with `text` that looks like `model`, but is not crossed out."""
        new = etree.Element(W + "p", nsmap=model.nsmap)
        ppr = model.find(W + "pPr")
        if ppr is not None:
            ppr = copy.deepcopy(ppr)
            for tag in ("sectPr", "pageBreakBefore", "pPrChange"):
                for el in ppr.findall(W + tag):
                    ppr.remove(el)
            mark = ppr.find(W + "rPr")
            if mark is not None:
                self._tidy(mark)
            new.append(ppr)
        runs = self._runs(model)
        rpr = runs[0].find(W + "rPr") if runs else None
        run = etree.SubElement(new, W + "r")
        if rpr is not None:
            rpr = copy.deepcopy(rpr)
            self._tidy(rpr)
            run.append(rpr)
        marker = MARKER.match(self.text(model))
        if marker and not MARKER.match(text):
            text = re.sub(r"[\u2611\u2612]", "\u2610", re.sub(r"\[[xX]\]", "[ ]", marker.group())) + text
        t = etree.SubElement(run, W + "t")
        t.text = text
        t.set(XML_SPACE, "preserve")
        return new

    @staticmethod
    def _tidy(rpr) -> None:
        for tag in ("strike", "dstrike", "ins", "del", "moveFrom", "moveTo", "rPrChange"):
            for el in rpr.findall(W + tag):
                rpr.remove(el)

    def _find_section(self, under: str) -> tuple[int, int]:
        """Return (heading index, index of the paragraph to insert after)."""
        want = norm(under)
        heads = self.headings()
        hits = [i for i in heads if norm(self.text(self.paras[i])) == want] or \
               [i for i in heads if want and want in norm(self.text(self.paras[i]))]
        if len(hits) == 1:
            return hits[0], self._section_end(hits[0])
        if len(hits) > 1:
            raise DocError("More than one heading matches: " + "; ".join(
                f"{self.text(self.paras[i]).strip()!r} (paragraph {i})" for i in hits)
                + ". Use after_paragraph instead.")
        parents = []
        for i, p in enumerate(self.paras[:-1]):
            level, below = self.level(p), self.level(self.paras[i + 1])
            if level is not None and below is not None and below > level and norm(self.text(p)) == want:
                parents.append(i)
        if len(parents) == 1:
            i = end = parents[0]
            while end + 1 < len(self.paras) and (self.level(self.paras[end + 1]) or 0) > self.level(self.paras[i]):
                end += 1
            return i, end
        raise DocError(f"No single heading matches {under!r}. {self._choices()}")

    def _section_end(self, start: int) -> int:
        """Last non-empty paragraph before the next heading."""
        end = start
        for i in range(start + 1, len(self.paras)):
            if self.is_heading(i):
                break
            if self.text(self.paras[i]).strip():
                end = i
        return end

    def _choices(self) -> str:
        names = [self.text(self.paras[i]).strip() for i in self.headings()]
        return "Headings in this document: " + ("; ".join(names) if names else "none") + "."

    def add_item(self, text: str, under: str | None, after: int | None, allow_duplicate: bool) -> dict:
        text = clean(text)
        heading = None
        if after is not None:
            at = self._index(after)
        elif under:
            heading, at = self._find_section(under)
        else:
            if len(self.headings()) > 1:
                raise DocError("This document has several sections, so say which one with `under`. "
                               + self._choices())
            filled = [i for i, p in enumerate(self.paras) if self.level(p) is not None] or \
                     [i for i, p in enumerate(self.paras) if self.text(p).strip()]
            if not filled:
                raise DocError("The document is empty, so there is no list to add to.")
            at = filled[-1]
        if heading is None:
            heading = max((i for i in self.headings() if i <= at), default=None)
        same = [i for i, p in enumerate(self.paras) if norm(self.text(p)) == norm(text) and not self.is_heading(i)]
        first = heading if heading is not None else 0
        last = max(at, self._section_end(first))
        here = [i for i in same if first <= i <= last]
        if here and not allow_duplicate:
            raise DocError(f"That item is already in this section, at paragraph {here[0]}. Tell the user, and only "
                           "add it again (allow_duplicate) if they want that.")
        model = self.paras[at]
        if self.is_heading(at):
            # First item of a section: look like the nearest list item, not like the heading.
            near = [i for i, p in enumerate(self.paras) if self.level(p) is not None]
            if not near:
                raise DocError("There is no list in this document to match.")
            model = self.paras[min(near, key=lambda i: abs(i - at))]
        self._check_plain_spot(self.paras[at])
        new = self._new_like(model, text)
        self.paras[at].addnext(new)
        self.paras.insert(at + 1, new)
        nxt = next((self.text(p) for p in self.paras[at + 2:] if self.text(p).strip()), None)
        return {"added": self.text(new), "paragraph": at + 1,
                "section": self.text(self.paras[heading]).strip() if heading is not None else None,
                "after_item": self.text(self.paras[at]), "before": nxt, "also_elsewhere": len(same) - len(here)}

    def _index(self, n: int) -> int:
        if not 0 <= n < len(self.paras):
            raise DocError(f"There is no paragraph {n}. The document has 0 to {len(self.paras) - 1}.")
        return n

    @staticmethod
    def _check_plain_spot(p) -> None:
        if p.find(f"{W}pPr/{W}sectPr") is not None:
            raise DocError("That spot is a section break in the layout. Choose another spot.")

    def _check_simple(self, p, n: int) -> None:
        # Word leaves a "_GoBack" bookmark at the last cursor position. It means nothing, so it may go.
        cursor = {el.get(W + "id") for el in p.iter(W + "bookmarkStart") if el.get(W + "name") == "_GoBack"}
        ends = {el.get(W + "id") for el in p.iter(W + "bookmarkEnd")}
        safe = cursor & ends
        if any(el.tag in FRAGILE and not (el.tag in (W + "bookmarkStart", W + "bookmarkEnd")
                                          and el.get(W + "id") in safe) for el in p.iter()):
            raise DocError(f"Paragraph {n} holds a link, picture, comment, bookmark, field or tracked change, which "
                           "this edit could damage. Ask the user to change it in Word.")

    def edit(self, edits: list[dict]) -> list[dict]:
        """Apply edits whose numbers all refer to the document as it was read."""
        if not edits:
            raise DocError("No edits were given.")
        planned, touched, done = [], set(), []
        for e in edits:
            n = self._index(e["paragraph"])
            action = e["action"]
            if action in ("replace", "delete"):
                if n in touched:
                    raise DocError(f"Paragraph {n} is edited twice.")
                touched.add(n)
                self._check_simple(self.paras[n], n)
            else:
                self._check_plain_spot(self.paras[n])
            planned.append((action, n, self.paras[n], None if action == "delete" else clean(e.get("text") or "")))
        tails: dict[int, object] = {}
        for action, n, p, text in planned:
            old = self.text(p)
            if action == "insert_after":
                new = self._new_like(p, text)
                tails.get(n, p).addnext(new)
                tails[n] = new
                done.append({"inserted": self.text(new), "after": old})
            elif action == "replace":
                self._replace(p, text)
                done.append({"replaced": old, "with": self.text(p)})
        for action, n, p, _ in planned:
            if action == "delete":
                done.append({"deleted": self.text(p)})
                parent = p.getparent()
                if parent.tag == W + "tc" and len(parent.findall(W + "p")) == 1:
                    for child in list(p):  # a table cell must keep one paragraph
                        if child.tag != W + "pPr":
                            p.remove(child)
                else:
                    parent.remove(p)
        return done

    def _replace(self, p, text: str) -> None:
        marker = MARKER.match(self.text(p))
        if marker and not MARKER.match(text):
            text = marker.group() + text
        runs = self._runs(p)
        rpr = runs[0].find(W + "rPr") if runs else p.find(f"{W}pPr/{W}rPr")
        rpr = copy.deepcopy(rpr) if rpr is not None else None
        for child in list(p):
            if child.tag != W + "pPr":
                p.remove(child)
        run = etree.SubElement(p, W + "r")
        if rpr is not None:
            run.append(rpr)
        t = etree.SubElement(run, W + "t")
        t.text = text
        t.set(XML_SPACE, "preserve")

    def save(self) -> bytes:
        if self.signed:
            raise DocError("This document is digitally signed, and editing it would break the signature.")
        body = etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)
        out = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(self.data)) as src, zipfile.ZipFile(out, "w") as dst:
            for info in src.infolist():
                dst.writestr(info, body if info.filename == MAIN else src.read(info),
                             compress_type=info.compress_type)
        result = out.getvalue()
        WordDoc(result)  # must read back before it may replace the user's file
        return result


def create_word(blocks: list[dict]) -> bytes:
    import docx

    styles = {"title": "Title", "heading": "Heading 1", "paragraph": "Normal", "bullet": "List Bullet",
              "number": "List Number"}
    document = docx.Document()
    for block in blocks:
        document.add_paragraph(clean(block["text"]), style=styles[block["type"]])
    out = io.BytesIO()
    document.save(out)
    return out.getvalue()
