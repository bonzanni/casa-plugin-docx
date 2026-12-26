"""Read Word list labels in document order and write list definitions and instances.

Numbering snapshots the parts without changing them. Each computation starts fresh,
sharing counters by definition while keeping restart flags per instance.
"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import wml
from refusal import Refused


@dataclass(frozen=True)
class Number:
    numbered: bool
    list: str | None
    level: int | None
    text: str
    approx: bool
    restart: bool
    num_id: int | None
    abstract_id: int | None


_PLAIN = Number(False, None, None, "", False, False, None, None)
PRESETS = {"bullets": ["•", "–", "•"], "numbers": ["1.", "a.", "i."]}
_FORMATS = {"1": "decimal", "a": "lowerLetter", "A": "upperLetter", "i": "lowerRoman", "I": "upperRoman"}
# In Unicode regexes [^\W_] is a letter or digit, excluding the word character "_".
_TOKEN = re.compile(r"(?<![^\W_])[1aAiI](?![^\W_])")
_SLOT = re.compile(r"%([1-9])")


def parse_patterns(patterns: list[str]) -> list[dict]:
    levels = []
    left = 0
    for level, pattern in enumerate(patterns, 1):
        tokens = _TOKEN.findall(pattern)
        if level > 9:
            raise Refused(f"Pattern {pattern!r} exceeds Word's nine levels. Use at most nine patterns.")
        if len(tokens) not in (0, 1, level):
            raise Refused(f"Pattern {pattern!r} needs zero, one or {level} counters at level {level}.")
        if len(tokens) > 1:
            for i, token in enumerate(tokens[:-1]):
                if _FORMATS[token] != levels[i]["fmt"]:
                    raise Refused(f"Pattern {pattern!r} must repeat the counter kind of level {i + 1}.")
        else:
            left += 709
        indices = iter(range(level - len(tokens) + 1, level + 1))
        text = _TOKEN.sub(lambda _: f"%{next(indices)}", pattern)
        fmt = _FORMATS[tokens[-1]] if tokens else "bullet"
        levels.append(dict(fmt=fmt, text=text, left=left, hanging=709))
    return levels


def _val(parent, tag, default=None):
    child = None if parent is None else parent.find(qn("w:" + tag))
    return default if child is None else child.get(wml.W_VAL, default)


def _integer(value, default=None):
    """A file from outside may hold anything in a numeric attribute; a bad one counts as absent."""
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _num_pr(element):
    props = element.find(qn("w:pPr") + "/" + qn("w:numPr"))
    return _integer(_val(props, "numId")), _integer(_val(props, "ilvl"))


@dataclass(frozen=True)
class _Level:
    start: int
    fmt: str
    text: str
    restart: int
    legal: bool
    style: str | None


def _level(el, i):
    return _Level(_integer(_val(el, "start"), 0), _val(el, "numFmt", "decimal"),
                  _val(el, "lvlText", ""), _integer(_val(el, "lvlRestart"), i),
                  wml.on_off(el.find(qn("w:isLgl"))), _val(el, "pStyle"))


def _indexed(root, tag, attr):
    if root is None:
        return {}
    found = {}
    for el in root.findall(qn("w:" + tag)):
        key = _integer(el.get(qn("w:" + attr)))
        if key is not None:
            found.setdefault(key, el)
    return found


def _roman(n):
    result = []
    for value, symbol in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"),
                          (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"),
                          (5, "V"), (4, "IV"), (1, "I")):
        count, n = divmod(n, value)
        result.append(symbol * count)
    return "".join(result)


def _format(n, fmt):
    if fmt == "none":
        return "", False
    if fmt == "decimalZero":
        return f"{n:02d}", False
    if fmt in ("lowerLetter", "upperLetter", "lowerRoman", "upperRoman"):
        if n <= 0:
            return "", True
        if fmt.endswith("Letter"):
            repeats, letter = divmod((n - 1) % 780, 26)
            text = chr(65 + letter) * (repeats + 1)
        else:
            text = _roman(n)
        return (text.lower() if fmt.startswith("lower") else text), False
    if fmt == "ordinal":
        suffix = "th" if 11 <= n % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
        return f"{n}{suffix}", True
    return str(n), fmt != "decimal"


def _render(levels, i, counts):
    level = levels[i]
    if level.restart > i:
        return "", True
    if level.fmt == "bullet":
        return re.sub("[\uf000-\uf0ff]", "•", level.text), False
    previous = -1
    approx = False

    def substitute(match):
        nonlocal previous, approx
        k = int(match[1]) - 1
        if k > i or k not in levels or levels[k].restart > k:
            approx = True
            return ""
        if k < previous:
            approx = True
        previous = k
        fmt = "decimal" if level.legal else levels[k].fmt
        value, uncertain = _format(counts[k], fmt)
        approx |= uncertain
        return value

    text = _SLOT.sub(substitute, level.text)
    return text, approx


_TOKENS = {fmt: token for token, fmt in _FORMATS.items()}


def _pattern(levels, i):
    level = levels[i]
    if level.fmt == "bullet":
        return re.sub("[\uf000-\uf0ff]", "•", level.text)

    def token(match):
        k = int(match[1]) - 1
        return "1" if level.legal or k not in levels else _TOKENS.get(levels[k].fmt, "1")

    return _SLOT.sub(token, level.text)


def _style_numbers(styles, ids, definitions):
    """Decide competing claims before inheriting either field of numPr."""
    claims = {}
    properties = {}
    for sid, style in styles.items():
        if style.get(qn("w:type"), "paragraph") != "paragraph":
            continue
        nid, i = _num_pr(style)
        properties[sid] = nid, i, _val(style, "basedOn")
        if not nid or nid not in ids:
            continue
        key = ids[nid], i or 0
        level = definitions.get(key[0], {}).get(key[1])
        if key not in claims or (level and level.style == sid):
            claims[key] = sid

    winners = set(claims.values())
    resolved = {}
    for sid in properties:
        path = []
        while sid in properties and sid not in resolved:
            path.append(sid)
            resolved[sid] = (None, None)  # terminate cyclic basedOn chains
            sid = properties[sid][2]
        nid, i = resolved.get(sid, (None, None))
        for child in reversed(path):
            own_id, own_level, _ = properties[child]
            if own_id is not None:
                nid = own_id if child in winners else None
            if own_level is not None:
                i = own_level
            resolved[child] = nid, i
    return resolved


class Numbering:
    def __init__(self, numbering_el, styles_el):
        abstracts = _indexed(numbering_el, "abstractNum", "abstractNumId")
        nums = _indexed(numbering_el, "num", "numId")
        self._ids = {nid: _integer(_val(num, "abstractNumId")) for nid, num in nums.items()}
        names = {aid: _val(el, "name") for aid, el in abstracts.items()}
        frequency = Counter(names.values())
        self._names = {
            aid: name if name and frequency[name] == 1 and not re.fullmatch(r"list-\d+", name)
            else f"list-{aid}" for aid, name in names.items()
        }
        self._by_name = {name: aid for aid, name in self._names.items()}
        styles = {} if styles_el is None else {
            s.get(qn("w:styleId")): s for s in styles_el.findall(qn("w:style"))
        }
        self._default = next((sid for sid, s in styles.items()
                              if s.get(qn("w:type")) == "paragraph"
                              and s.get(qn("w:default")) in ("1", "on", "true")), None)
        links = {sid: self._ids.get(_num_pr(s)[0]) for sid, s in styles.items()
                 if s.get(qn("w:type")) == "numbering"}
        self._definitions = {}
        for aid, el in abstracts.items():
            seen = set()
            while (link := _val(el, "numStyleLink")) is not None:
                if link in seen:
                    el = None
                    break
                seen.add(link)
                el = abstracts.get(links.get(link))
            self._definitions[aid] = {i: _level(lvl, i) for i, lvl in _indexed(el, "lvl", "ilvl").items()}
        self._styles = _style_numbers(styles, self._ids, self._definitions)
        self._levels = {}
        self._starts = {}
        self._overridden = set()
        for nid, num in nums.items():
            levels = self._definitions.get(self._ids[nid], {}).copy()
            self._levels[nid] = levels
            for i, override in _indexed(num, "lvlOverride", "ilvl").items():
                if i not in levels:
                    continue
                full = override.find(qn("w:lvl"))
                if full is not None:
                    levels[i] = _level(full, i)
                    self._overridden.add((nid, i))
                start = _val(override, "startOverride")
                if start is not None:
                    self._starts[nid, i] = levels[i].start if full is not None else _integer(start, 0)

    def name_of(self, abstract_id: int) -> str:
        return self._names[abstract_id]

    def abstract_id(self, name: str) -> int | None:
        return self._by_name.get(name)

    def lists(self) -> dict[str, list[str]]:
        """Each list as its patterns in the grammar of ``parse_patterns``, whatever its start values."""
        return {self.name_of(aid): [_pattern(levels, i) for i in sorted(levels)]
                for aid, levels in self._definitions.items()}

    def owner(self, p) -> tuple[int, int] | None:
        if wml.joins_next(p):
            return None
        sid = _val(p.find(qn("w:pPr")), "pStyle", self._default)
        inherited_id, inherited_level = self._styles.get(sid, (None, None))
        nid, i = _num_pr(p)
        if nid is None:
            nid = inherited_id
        if i is None:
            i = inherited_level or 0
        if not nid or i not in self._levels.get(nid, {}):
            return None
        return nid, i

    def compute(self, paragraphs) -> list[Number]:
        counters = defaultdict(dict)
        used = set()
        results = []
        for p in paragraphs:
            owner = self.owner(p)
            if owner is None:
                results.append(_PLAIN)
                continue
            nid, i = owner
            aid = self._ids[nid]
            levels = self._levels[nid]
            counts = counters[aid]
            uncertain_parent = False
            for k, level in levels.items():
                if k < i and k not in counts:
                    counts[k] = level.start
                    uncertain_parent |= (nid, k) in self._overridden
                elif k > i and i < level.restart:
                    counts.pop(k, None)
                    used.discard((nid, k))
            restart = owner in self._starts and owner not in used
            if restart:
                counts[i] = self._starts[owner]
                used.add(owner)
            elif i in counts:
                counts[i] += 1
            else:
                counts[i] = levels[i].start
            text, approx = _render(levels, i, counts)
            # A deleted mark with nothing to join: Word keeps the paragraph and prints a number of its own.
            stranded = wml.mark_change(p) == "deleted"
            results.append(Number(True, self.name_of(aid), i + 1, text,
                                  approx or uncertain_parent or stranded, restart, nid, aid))
        return results


def _element(tag, **attrs):
    el = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        el.set(qn("w:" + key), str(value))
    return el


def _insert(root, element, before):
    for child in root:
        if child.tag in before:
            child.addprevious(element)
            return
    root.append(element)


def add_definition(numbering_el, name: str, patterns: list[str]) -> int:
    if re.fullmatch(r"list-\d+", name):
        raise Refused(f"List name {name!r} is reserved. Choose another name.")
    levels = parse_patterns(patterns)
    definitions = _indexed(numbering_el, "abstractNum", "abstractNumId")
    same = [aid for aid, definition in definitions.items() if _val(definition, "name") == name]
    if len(same) > 1:
        raise Refused(f"This file has {len(same)} lists named {name!r}; they read as "
                      + ", ".join(f"list-{aid}" for aid in same) + ". Use one of those names, or another name.")
    for aid, definition in definitions.items():
        if _val(definition, "name") != name:
            continue
        existing = _indexed(definition, "lvl", "ilvl")
        if len(existing) == len(levels) and all(
            i in existing and _val(existing[i], "numFmt", "decimal") == level["fmt"]
            and _val(existing[i], "lvlText", "") == level["text"]
            for i, level in enumerate(levels)
        ):
            return aid
        raise Refused(f"List {name!r} has different patterns. Use its existing patterns or another name.")

    nums = _indexed(numbering_el, "num", "numId")
    aid = max((*definitions, *nums), default=-1) + 1
    definition = _element("abstractNum", abstractNumId=aid)
    definition.append(_element("multiLevelType", val="multilevel"))
    definition.append(_element("name", val=name))
    for i, level in enumerate(levels):
        lvl = _element("lvl", ilvl=i)
        lvl.append(_element("start", val=1))
        lvl.append(_element("numFmt", val=level["fmt"]))
        lvl.append(_element("lvlText", val=level["text"]))
        lvl.append(_element("lvlJc", val="left"))
        props = _element("pPr")
        props.append(_element("ind", left=level["left"], hanging=level["hanging"]))
        lvl.append(props)
        definition.append(lvl)
    _insert(numbering_el, definition, (qn("w:num"), qn("w:numIdMacAtCleanup")))
    return aid


def num_for(numbering_el, abstract_id: int, *, restart_level: int | None = None) -> int:
    nums = _indexed(numbering_el, "num", "numId")
    if restart_level is None:
        for nid, num in nums.items():
            if nid and _integer(_val(num, "abstractNumId")) == abstract_id and num.find(qn("w:lvlOverride")) is None:
                return nid
    nid = max(nums, default=0) + 1
    num = _element("num", numId=nid)
    num.append(_element("abstractNumId", val=abstract_id))
    if restart_level is not None:
        definitions = _indexed(numbering_el, "abstractNum", "abstractNumId")
        definition = definitions.get(abstract_id)
        link = _val(definition, "numStyleLink")
        if link is not None:
            # This writer has no styles part. Only a unique reciprocal link identifies the levels.
            matches = [el for el in definitions.values() if _val(el, "styleLink") == link]
            definition = matches[0] if len(matches) == 1 else None
        level = _indexed(definition, "lvl", "ilvl").get(restart_level)
        if level is None:
            raise Refused(f"Cannot resolve level {restart_level + 1} of list {abstract_id}. "
                          "Choose a defined level or omit the restart.")
        override = _element("lvlOverride", ilvl=restart_level)
        override.append(_element("startOverride", val=_integer(_val(level, "start"), 0)))
        num.append(override)
    _insert(numbering_el, num, (qn("w:numIdMacAtCleanup"),))
    return nid
