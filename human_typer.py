#!/usr/bin/env python3
"""
Human Typer - Glass UI
Writes assignment text into Word documents with human-like typing (no copy-paste).
"""

import sys, os, re, time, random, json, threading, ctypes
from pathlib import Path

import win32com.client
import pythoncom
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QFileDialog,
    QMessageBox, QComboBox, QCheckBox, QFrame, QSizePolicy,
    QGraphicsDropShadowEffect, QScrollArea, QSpinBox, QTabWidget,
)
from PyQt6.QtCore import Qt, QTimer, pyqtSignal, QObject, QPropertyAnimation, QEasingCurve, QRect
from PyQt6.QtGui import (
    QFont, QColor, QPalette, QBrush, QPainterPath, QRegion,
    QAction, QIcon, QPixmap, QPainter, QLinearGradient, QPen, QFontDatabase,
)

# ──────────────────────────────────────────────
# CONFIG
# ──────────────────────────────────────────────
CONFIG_PATH = Path.home() / ".human_typer_config.json"
SPEED_PRESETS = {
    "fast":   {"char": (0.008, 0.03), "comma": (0.06, 0.15), "punct": (0.12, 0.25), "para": (0.3, 0.6)},
    "normal": {"char": (0.03, 0.1),   "comma": (0.12, 0.3),  "punct": (0.3, 0.5),   "para": (0.8, 1.5)},
    "slow":   {"char": (0.07, 0.2),   "comma": (0.25, 0.5),  "punct": (0.45, 0.9),  "para": (1.2, 2.5)},
}
FONT_SIZE = 18
THEMES = {
    "light": {
        "bg": "#f0f0f0",
        "card": "rgba(255,255,255,0.55)",
        "card_border": "rgba(0,0,0,0.06)",
        "text": "#1a1a2e",
        "text_dim": "#6b7280",
        "accent": "#4f46e5",
        "accent_hover": "#6366f1",
        "green": "#059669",
        "red": "#dc2626",
        "input_bg": "rgba(255,255,255,0.7)",
        "card_bg": "rgba(245, 245, 250, 0.72)",
        "card_border_glass": "rgba(255, 255, 255, 0.35)",
    },
    "grey": {
        "bg": "#1a1a2e",
        "card": "rgba(45,45,60,0.88)",
        "card_border": "rgba(255,255,255,0.07)",
        "text": "#e2e8f0",
        "text_dim": "#9ca3af",
        "accent": "#818cf8",
        "accent_hover": "#6366f1",
        "green": "#34d399",
        "red": "#f87171",
        "input_bg": "rgba(55,55,70,0.82)",
        "card_bg": "rgba(40,40,55,0.85)",
        "card_border_glass": "rgba(255,255,255,0.08)",
    },
}
CURRENT_THEME = "light"
COLORS = THEMES["light"]

# ──────────────────────────────────────────────
# ANTI AI-DETECTION TEXT HUMANIZER
# Targets: burstiness, perplexity, AI marker removal, structure variation
# ──────────────────────────────────────────────

# AI marker words → natural replacements
AI_WORD_REPLACEMENTS = [
    (r"\bdelve\b", "go into"),
    (r"\brealm\b", "area"),
    (r"\bshowcasing\b", "showing"),
    (r"\bshowcase\b", "show"),
    (r"\bshowcases\b", "shows"),
    (r"\bshowcased\b", "showed"),
    (r"\btestament\b", "proof"),
    (r"\ba proof\b", "proof"),
    (r"\bproof to\b", "proof of"),
    (r"\bever-evolving\b", "changing"),
    (r"\bin today's\b", "in"),
    (r"\bin the realm of\b", "in"),
    (r"\bit is crucial\b", "we need to"),
    (r"\bit is important to note\b", "keep in mind"),
    (r"\bin conclusion\b", "so"),
    (r"\bin summary\b", "to sum up"),
    (r"\baforementioned\b", "mentioned earlier"),
    (r"\bnuanced\b", "detailed"),
    (r"\bmultifaceted\b", "complex"),
    (r"\btapestry\b", "range"),
    (r"\bbackdrop\b", "background"),
    (r"\bfoster\b", "encourage"),
    (r"\bfostering\b", "encouraging"),
    (r"\bharness\b", "use"),
    (r"\bharnessing\b", "using"),
    (r"\btransformative\b", "major"),
    (r"\bparadigm shift\b", "big change"),
    (r"\bparadigm\b", "model"),
    (r"\bleverage\b", "use"),
    (r"\bsynergy\b", "teamwork"),
    (r"\bsynergistic\b", "cooperative"),
    (r"\bmeaningful impact\b", "real difference"),
    (r"\bmeaningful\b", "important"),
    (r"\bseamless\b", "smooth"),
    (r"\bseamlessly\b", "smoothly"),
    (r"\bbespoke\b", "custom"),
    (r"\bactionable\b", "useful"),
    (r"\bempower\b", "enable"),
    (r"\bempowers\b", "enables"),
    (r"\bempowering\b", "enabling"),
    (r"\bempowered\b", "enabled"),
    (r"\bnavigate\b", "handle"),
    (r"\bnavigating\b", "handling"),
    (r"\bdive into\b", "explore"),
    (r"\bdiving into\b", "exploring"),
    (r"\bunpack\b", "break down"),
    (r"\bunpacking\b", "breaking down"),
    (r"\bgame-changer\b", "big deal"),
    (r"\bgroundbreaking\b", "important"),
    (r"\brevolutionary\b", "new"),
    (r"\bstate-of-the-art\b", "modern"),
    (r"\bworld-class\b", "top"),
    (r"\bcutting-edge\b", "advanced"),
    (r"\bholistic\b", "well-rounded"),
    (r"\blandscape\b", "scene"),
    (r"\bimplementation\b", "use"),
]

# Formal → natural replacements
FORMAL_REPLACEMENTS = [
    (r"\bconsequently\b", "so"),
    (r"\bfurthermore\b", "also"),
    (r"\bmoreover\b", "plus"),
    (r"\bnevertheless\b", "even so"),
    (r"\bnonetheless\b", "still"),
    (r"\bnotwithstanding\b", "even with that"),
    (r"\bthus\b", "so"),
    (r"\bhence\b", "that's why"),
    (r"\btherefore\b", "so"),
    (r"\bregarding\b", "about"),
    (r"\bprior to\b", "before"),
    (r"\bsubsequently\b", "later on"),
    (r"\butilize\b", "use"),
    (r"\butilizing\b", "using"),
    (r"\butilization\b", "use"),
    (r"\bdemonstrate\b", "show"),
    (r"\bdemonstrates\b", "shows"),
    (r"\bfacilitate\b", "help"),
    (r"\bfacilitates\b", "helps"),
    (r"\bendeavor to\b", "try to"),
    (r"\bcommence\b", "start"),
    (r"\bterminate\b", "end"),
    (r"\bnecessitate\b", "require"),
    (r"\bnecessitates\b", "requires"),
    (r"\bparamount\b", "key"),
    (r"\bsufficient\b", "enough"),
    (r"\bsufficiently\b", "enough"),
    (r"\bwith regard to\b", "about"),
    (r"\bin regards to\b", "about"),
    (r"\bin order to\b", "to"),
    (r"\ba number of\b", "some"),
    (r"\ba multitude of\b", "many"),
    (r"\bthe majority of\b", "most"),
    (r"\bis aware of\b", "knows"),
    (r"\bis capable of\b", "can"),
    (r"\bis able to\b", "can"),
    (r"\bis often\b", "is"),
    (r"\bserves as\b", "acts as"),
]

# All replacements combined
ALL_REPLACEMENTS = AI_WORD_REPLACEMENTS + FORMAL_REPLACEMENTS

FILLER_REMOVALS = [
    (r"\bif you ask me[,.]?\s*", ""),
    (r"\bi'd argue that\s*", ""),
    (r"\bthe thing is[,.]?\s*", ""),
    (r"\bhere's the thing[,.]?\s*", ""),
    (r"\bfrom where i stand[,.]?\s*", ""),
    (r"\bthe way i see it[,.]?\s*", ""),
    (r"\byou know[,.]?\s*", ""),
    (r"\bto be honest[,.]?\s*", ""),
    (r"\bhonestly[,.]?\s*", ""),
    (r"\bbasically[,.]?\s*", ""),
    (r"\bessentially[,.]?\s*", ""),
    (r"\bto sum up[,.]?\s*", ""),
    (r"\bin conclusion[,.]?\s*", ""),
]

NATURAL_OPENERS = [
    "honestly,", "to be honest,", "you know,",
    "when you look at it,", "i think",
    "the way i see it,", "what's interesting is that",
    "if you ask me,",
]

SHORT_PUNCHY = [
    "That matters a lot.", "It's a key point.", "And here's why.",
    "This is worth noting.", "Think about that.", "That's the thing.",
    "But here's the catch.", "It's not that simple.",
    "This is where it gets interesting.", "Go figure.",
]

COLLOQUIAL_WRAPS = [
    "at the end of the day.", "when you boil it down.",
    "the bottom line is,", "long story short:",
    "plain and simple.", "no two ways about it.",
]

HESITATION = ["well,", "i mean,", "you see,", "basically,", "so,", "look,"]

CONTRACTIONS = [
    (r"\bwill not\b", "won't"), (r"\bcannot\b", "can't"),
    (r"\bcould not\b", "couldn't"), (r"\bwould not\b", "wouldn't"),
    (r"\bshould not\b", "shouldn't"), (r"\bdid not\b", "didn't"),
    (r"\bdoes not\b", "doesn't"), (r"\bdo not\b", "don't"),
    (r"\bis not\b", "isn't"), (r"\bare not\b", "aren't"),
    (r"\bwas not\b", "wasn't"), (r"\bwere not\b", "weren't"),
    (r"\bhave not\b", "haven't"), (r"\bhas not\b", "hasn't"),
    (r"\bhad not\b", "hadn't"), (r"\bit is\b", "it's"),
    (r"\bthat is\b", "that's"), (r"\bthere is\b", "there's"),
    (r"\bthey are\b", "they're"), (r"\bwe are\b", "we're"),
    (r"\byou are\b", "you're"), (r"\bi am\b", "i'm"),
    (r"\bwhat is\b", "what's"), (r"\bwho is\b", "who's"),
]


def apply_replacements(text, replacements):
    for pattern, repl in replacements:
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
    return text


# ── Grammatical mistake injector (targets ~10% of sentences) ──


def inject_grammatical_mistakes(text, rate=0.10):
    """Introduce subtle grammatical errors in ~rate of sentences to appear human."""
    import functools

    sentences = re.split(r"(?<=[.!?])\s+", text)
    sentences = [s.strip() for s in sentences if s.strip()]
    if len(sentences) < 2:
        return text

    result = []
    for sent in sentences:
        if random.random() >= rate or len(sent.split()) < 5:
            result.append(sent)
            continue

        modified = False
        attempts = 0
        while not modified and attempts < 6:
            attempts += 1
            error_type = random.randint(0, 6)
            original = sent

            # ── Type 0: Drop an article (a/an/the) ──
            if error_type == 0:
                m = re.search(r"\b(a|an|the) (\w+)\b", sent, re.IGNORECASE)
                if m:
                    sent = sent[:m.start()] + m.group(2) + sent[m.end():]

            # ── Type 1: Subject-verb number mismatch ──
            elif error_type == 1:
                m = re.search(r"\b(they|we|people|researchers|scientists|students|many|both|several) (\w+)s\b", sent, re.IGNORECASE)
                if m and len(m.group(2)) > 2:
                    sent = sent[:m.start()] + m.group(1) + " " + m.group(2) + sent[m.end():]
                else:
                    m2 = re.search(r"\b(it|he|she|this|that|each|every) (\w+)\b(?!\s+(?:and|or|the|a|an|to|in|on|at))", sent, re.IGNORECASE)
                    if m2 and len(m2.group(2)) > 2 and m2.group(2).lower() not in (
                        "is","was","has","does","can","will","shall","may","might","must","could","would","should","had",
                        "am","are","were","been","being","have","do","did","done","had","having"
                    ):
                        sent = sent[:m2.end()] + "s" + sent[m2.end():]

            # ── Type 2: Wrong verb tense ──
            elif error_type == 2:
                swaps = [
                    (r"\bhas (\w+ed)\b", lambda m: "have " + m.group(1)),
                    (r"\bwas (\w+ed)\b", lambda m: "were " + m.group(1)),
                    (r"\bwere (\w+ing)\b", lambda m: "was " + m.group(1)),
                    (r"\bhave (\w+en)\b", lambda m: "has " + m.group(1)),
                ]
                for pat, replacer in swaps:
                    m = re.search(pat, sent, re.IGNORECASE)
                    if m:
                        r = replacer(m)
                        if r != m.group(0):
                            sent = sent[:m.start()] + r + sent[m.end():]
                            break

            # ── Type 3: Homophone swap ──
            elif error_type == 3:
                if re.search(r"\b[Tt]heir\b", sent):
                    sent = re.sub(r"\b[Tt]heir\b", "there", sent, count=1)
                elif sent.lower().split()[0] == "there" and len(sent.split()) > 3:
                    sent = re.sub(r"\b[Tt]here\b", "Their", sent, count=1)

            # ── Type 4: Wrong preposition ──
            elif error_type == 4:
                swaps = [
                    (r"\bdifferent from\b", "different than"),
                    (r"\binterested in\b", "interested on"),
                    (r"\bresponsible for\b", "responsible of"),
                    (r"\b regard to\b", " regard of"),
                    (r"\bbased on\b", "based off of"),
                    (r"\bcompared to\b", "compared with"),
                ]
                for pat, repl in swaps:
                    if re.search(pat, sent, re.IGNORECASE):
                        sent = re.sub(pat, repl, sent, count=1, flags=re.IGNORECASE)
                        break

            # ── Type 5: Wrong irregular verb form ──
            elif error_type == 5:
                wrong_swaps = [
                    (r"\bhave gone\b", "have went"), (r"\bhas gone\b", "has went"),
                    (r"\bhave written\b", "have wrote"), (r"\bhas written\b", "has wrote"),
                    (r"\bhave seen\b", "have saw"), (r"\bhas seen\b", "has saw"),
                    (r"\bhave done\b", "have did"), (r"\bhas done\b", "has did"),
                    (r"\bhave come\b", "have came"), (r"\bhave taken\b", "have took"),
                ]
                for pat, repl in wrong_swaps:
                    if re.search(pat, sent, re.IGNORECASE):
                        sent = re.sub(pat, repl, sent, count=1, flags=re.IGNORECASE)
                        break

            # ── Type 6: Catch-all: drop 's' from a plural or duplicate a word ──
            elif error_type == 6:
                if len(sent.split()) > 5:
                    # Pick a content word and drop its plural s, or duplicate a word
                    words = sent.split()
                    for idx in range(1, len(words) - 1):
                        w = words[idx]
                        if w.endswith("s") and len(w) > 3 and not w.endswith("ss") and w.lower() not in (
                            "is","was","has","does","this","thus","its","his","hers","theirs"
                        ):
                            words[idx] = w[:-1]
                            sent = " ".join(words)
                            break
                    else:
                        # Duplicate a short word instead
                        for idx in range(1, min(4, len(words) - 2)):
                            if len(words[idx]) > 1 and words[idx].isalpha():
                                words.insert(idx, words[idx])
                                sent = " ".join(words)
                                break

            modified = (sent != original)

        result.append(sent)

    return " ".join(result)


def humanize_text(text):
    """Anti-AI-detection: removes filler, bursts, marker removal, natural flow."""
    if not text.strip():
        return text

    paragraphs = text.split("\n")
    result = []

    for pi, para in enumerate(paragraphs):
        para = para.strip()
        if not para:
            result.append("")
            continue

        # 0. Remove filler phrases first
        para = apply_replacements(para, FILLER_REMOVALS)
        # Clean up double spaces, leading commas
        para = re.sub(r'\s{2,}', ' ', para).strip()
        para = re.sub(r'^,\s*', '', para)

        # 1. Replace AI markers + formal words
        para = apply_replacements(para, ALL_REPLACEMENTS)
        # Fix doubled words
        para = re.sub(r'\bto to\b', 'to', para, flags=re.IGNORECASE)
        para = re.sub(r'\bthe the\b', 'the', para, flags=re.IGNORECASE)
        para = re.sub(r'\bis is\b', 'is', para, flags=re.IGNORECASE)
        para = re.sub(r'\band and\b', 'and', para, flags=re.IGNORECASE)

        # 2. Split sentences
        sentences = re.split(r"(?<=[.!?])\s+", para)
        sentences = [s.strip() for s in sentences if s.strip()]
        if not sentences:
            result.append(para)
            continue

        # 3. Remove overused fillers per-sentence (basically, really, actually, essentially)
        cleaned_sents = []
        for sent in sentences:
            sent = re.sub(r'\bbasically[,.]?\s*', '', sent, flags=re.IGNORECASE)
            sent = re.sub(r'\bessentially[,.]?\s*', '', sent, flags=re.IGNORECASE)
            sent = re.sub(r'\breally[,.]?\s*', '', sent, flags=re.IGNORECASE)
            sent = re.sub(r'\bactually[,.]?\s*', '', sent, flags=re.IGNORECASE)
            sent = sent.strip()
            cleaned_sents.append(sent)
        sentences = cleaned_sents

        # 4. Remove "finally" if it appears in C++ context (common AI mistake)
        for i, sent in enumerate(sentences):
            if re.search(r'\bfinally\b', sent, re.IGNORECASE) and re.search(r'\bc\+\+|block|exception', sent, re.IGNORECASE):
                sentences[i] = re.sub(r'\bfinally\b', 'in the end', sent, flags=re.IGNORECASE)

        # 5. Add opening variation sparsely (lower rate, fewer openers)
        processed = []
        last_had_opener = False
        for si, sent in enumerate(sentences):
            first_word = sent.split()[0].lower().rstrip(",") if sent.split() else ""
            if si > 0 and len(sent) > 25 and random.random() < 0.06 and not last_had_opener and first_word not in ("so", "but", "and", "however", "also"):
                if random.random() < 0.5:
                    opener = "i think"
                    sent = f"{opener} {sent[0].lower() + sent[1:]}"
                last_had_opener = True
            else:
                last_had_opener = False
            processed.append(sent)

        para = " ".join(processed)

        # 6. Burstiness: split long sentences, insert punchy shorts
        sentences = re.split(r"(?<=[.!?])\s+", para)
        sentences = [s.strip() for s in sentences if s.strip()]

        burst = []
        i = 0
        while i < len(sentences):
            s = sentences[i]
            wc = len(s.split())
            if wc >= 35 and random.random() < 0.12:
                words = s.split()
                split_after = None
                for j in range(max(3, wc // 3), min(wc - 2, wc * 2 // 3)):
                    w = words[j].lower().rstrip(",. ")
                    if w in ("and", "but", "or", "so", "yet", "while", "whereas",
                             "although", "though", "because", "since", "which",
                             "however", "therefore", "thus", "hence", "meanwhile"):
                        split_after = j
                        break
                if split_after is None:
                    for j in range(max(3, wc // 3), min(wc - 2, wc * 2 // 3)):
                        if words[j].endswith(","):
                            split_after = j
                            break
                if split_after is None:
                    split_after = max(3, wc // 2)
                p1 = " ".join(words[:split_after+1]).rstrip(",")
                p2 = " ".join(words[split_after+1:])
                p2 = p2[0].lower() + p2[1:] if p2 else ""
                burst.append(p1.rstrip(".,") + ".")
                burst.append(random.choice(SHORT_PUNCHY))
                burst.append(p2.rstrip(".,") + ".")
            elif wc < 8 and i + 1 < len(sentences) and len(sentences[i+1].split()) < 8 and random.random() < 0.08:
                nxt = sentences[i+1]
                merged = s.rstrip(".!?") + ", and " + nxt[0].lower() + nxt[1:]
                burst.append(merged)
                i += 1
            else:
                burst.append(s)
            i += 1

        para = " ".join(burst)

        # 7. Contractions
        para = apply_replacements(para, CONTRACTIONS)

        # 8. Inject sparse grammatical mistakes (lower rate)
        para = inject_grammatical_mistakes(para, rate=0.02)

        result.append(para)

    # 9. Merge very short adjacent paragraphs
    merged = []
    i = 0
    while i < len(result):
        curr = result[i]
        if (curr and i + 1 < len(result) and result[i+1]
                and len(curr.split()) < 12 and len(result[i+1].split()) < 12
                and random.random() < 0.05):
            merged.append(curr.rstrip(".!?") + ", and " + result[i+1][0].lower() + result[i+1][1:])
            i += 2
        else:
            merged.append(curr)
            i += 1

    return "\n".join(merged)


# ──────────────────────────────────────────────
# HELPERS
# ──────────────────────────────────────────────

def rand_range(pair):
    return random.uniform(pair[0], pair[1])

def load_config():
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text())
        except Exception:
            return {}
    return {}

def save_config(data):
    CONFIG_PATH.write_text(json.dumps(data, indent=2))

# ──────────────────────────────────────────────
# WINDOWS ACRYLIC / GLASS EFFECT
# ──────────────────────────────────────────────

def enable_mica(hwnd):
    """Apply Windows 11 Mica backdrop (light theme) + rounded corners."""
    try:
        DWMWA_SYSTEMBACKDROP_TYPE = 38
        DWM_SBT_MAINWINDOW = 1
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_SYSTEMBACKDROP_TYPE,
            ctypes.byref(ctypes.c_int(DWM_SBT_MAINWINDOW)), ctypes.sizeof(ctypes.c_int)
        )
        return "mica"
    except Exception:
        pass
    try:
        DWMWA_USE_HOSTBACKDROPBRUSH = 17
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_USE_HOSTBACKDROPBRUSH,
            ctypes.byref(ctypes.c_int(1)), ctypes.sizeof(ctypes.c_int)
        )
        return "acrylic"
    except Exception:
        pass
    try:
        class DWM_BLURBEHIND(ctypes.Structure):
            _fields_ = [
                ("dwFlags", ctypes.c_uint32),
                ("fEnable", ctypes.c_int),
                ("hRgnBlur", ctypes.c_void_p),
                ("fTransitionOnMaximized", ctypes.c_int),
            ]
        DWM_BB_ENABLE = 1
        bb = DWM_BLURBEHIND()
        bb.dwFlags = DWM_BB_ENABLE
        bb.fEnable = True
        ctypes.windll.dwmapi.DwmEnableBlurBehindWindow(hwnd, ctypes.byref(bb))
        return "blur"
    except Exception:
        return None

def set_window_corner(hwnd):
    try:
        DWMWA_WINDOW_CORNER_PREFERENCE = 33
        DWMWCP_ROUND = 2
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_WINDOW_CORNER_PREFERENCE,
            ctypes.byref(ctypes.c_int(DWMWCP_ROUND)), ctypes.sizeof(ctypes.c_int)
        )
    except Exception:
        pass

# ──────────────────────────────────────────────
# WORD TYPING ENGINE (runs in worker thread)
# ──────────────────────────────────────────────

class TypingSignals(QObject):
    status = pyqtSignal(str)
    progress = pyqtSignal(int)
    error = pyqtSignal(str)
    done = pyqtSignal()

class WordTyper:
    def __init__(self):
        self.signals = TypingSignals()
        self._running = False

    def stop(self):
        self._running = False

    # ── Markdown table parser ──

    def _parse_segments(self, text):
        lines = text.split("\n")
        segments = []
        i = 0
        while i < len(lines):
            stripped = lines[i].strip()
            if stripped.startswith("|"):
                table_lines = []
                while i < len(lines) and lines[i].strip().startswith("|"):
                    table_lines.append(lines[i].rstrip())
                    i += 1
                if len(table_lines) >= 2:
                    segments.append(("table", table_lines))
                else:
                    segments.append(("text", table_lines[0] if table_lines else ""))
            else:
                text_lines = []
                while i < len(lines) and not lines[i].strip().startswith("|"):
                    text_lines.append(lines[i])
                    i += 1
                segments.append(("text", "\n".join(text_lines)))
        return segments

    def _create_word_table(self, selection, table_lines):
        rows = []
        for line in table_lines:
            stripped = line.strip().strip("|")
            cells = [c.strip() for c in stripped.split("|")]
            rows.append(cells)

        # Remove separator row (second row if it looks like dashes)
        data_rows = []
        header_row = None
        for ri, row in enumerate(rows):
            if ri == 1 and all(re.match(r"^[\s\-:]+$", c) for c in row if c):
                continue
            if header_row is None:
                header_row = row
            else:
                data_rows.append(row)

        if header_row is None:
            return

        num_cols = len(header_row)
        num_rows = 1 + len(data_rows)  # header + data

        table = selection.Tables.Add(selection.Range, num_rows, num_cols)

        # Fill header
        for ci, cell_text in enumerate(header_row):
            table.Cell(1, ci + 1).Range.Text = cell_text
            table.Cell(1, ci + 1).Range.Bold = True

        # Fill data
        for ri, row in enumerate(data_rows):
            for ci, cell_text in enumerate(row):
                if ci < num_cols:
                    table.Cell(ri + 2, ci + 1).Range.Text = cell_text

        # Apply formatting
        try:
            table.Borders.Enable = 1
            table.Range.Font.Size = 11
            table.Range.Font.Name = "Times New Roman"
            # AutoFit to contents
            table.AutoFitBehavior = 1
        except Exception:
            pass

        # Move selection after table
        selection.EndKey(Unit=6)  # wdStory
        selection.TypeParagraph()

    def type_text(self, text, doc_path, speed="normal", start_new=True):
        self._running = True
        cfg = SPEED_PRESETS.get(speed, SPEED_PRESETS["normal"])

        # Parse into segments (text + tables)
        segments = self._parse_segments(text)
        text_only = "".join(content for kind, content in segments if kind == "text")
        total_typing_chars = len(text_only)

        try:
            pythoncom.CoInitialize()
            self.signals.status.emit("Starting Microsoft Word...")
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = True
            word.WindowState = 1  # wdWindowStateMaximize

            if start_new or not doc_path or not os.path.exists(doc_path):
                doc = word.Documents.Add()
            else:
                doc = word.Documents.Open(os.path.abspath(doc_path))

            word.Activate()
            selection = word.Selection

            # Page & formatting setup
            try:
                page = doc.PageSetup
                page.TopMargin = 72
                page.BottomMargin = 72
                page.LeftMargin = 72
                page.RightMargin = 72
                page.Orientation = 0
                page.PaperSize = 7
                selection.Font.Name = "Times New Roman"
                selection.Font.Size = 12
                selection.ParagraphFormat.Alignment = 3
            except Exception:
                pass

            # Give time to switch window
            table_count = sum(1 for k, _ in segments if k == "table")
            seg_desc = []
            if total_typing_chars:
                seg_desc.append(f"{total_typing_chars} chars")
            if table_count:
                seg_desc.append(f"{table_count} tables")
            self.signals.status.emit(f"Typing {', '.join(seg_desc)}... (3s)")
            time.sleep(3)

            if not self._running:
                doc.Close(False)
                word.Quit()
                return

            start_time = time.time()
            chars_typed = 0

            for kind, content in segments:
                if not self._running:
                    break

                if kind == "table":
                    table_lines = content
                    self.signals.status.emit(f"Creating table ({len(table_lines) - 2} rows)...")
                    QApplication.processEvents()
                    self._create_word_table(selection, table_lines)
                    # Count table chars for progress
                    for line in table_lines:
                        chars_typed += len(line)
                    time.sleep(rand_range(cfg["para"]))
                    continue

                # kind == "text" — type character by character
                tokens = re.split(r"(\s+)", content)
                for token in tokens:
                    if not self._running:
                        break
                    for char in token:
                        if not self._running:
                            break
                        if char == "\n":
                            selection.TypeParagraph()
                            delay = rand_range(cfg["para"])
                        elif char == "\r":
                            continue
                        else:
                            selection.TypeText(char)
                            if char in ".!?":
                                delay = rand_range(cfg["punct"])
                            elif char in ",;:":
                                delay = rand_range(cfg["comma"])
                            elif char == " ":
                                delay = rand_range(cfg["char"]) + random.uniform(0.01, 0.04)
                            else:
                                delay = rand_range(cfg["char"])
                        chars_typed += 1
                        time.sleep(delay)
                    # Between-word pause
                    if token.strip() and not token.isspace():
                        time.sleep(random.uniform(0.02, 0.08))
                    # Progress
                    if total_typing_chars > 200 and chars_typed % max(1, total_typing_chars // 5) == 0:
                        pct = min(99, int(chars_typed / max(1, total_typing_chars) * 100))
                        self.signals.progress.emit(pct)

            elapsed = time.time() - start_time
            cps = chars_typed / elapsed if elapsed > 0 else 0
            self.signals.status.emit(f"Done! {chars_typed} chars, {table_count} tables in {elapsed:.1f}s ({cps:.1f} cps)")
            self.signals.progress.emit(100)
            self.signals.done.emit()

        except Exception as e:
            self.signals.error.emit(str(e))
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


# ──────────────────────────────────────────────
# GLASS UI WIDGET
# ──────────────────────────────────────────────

ANIM_CSS = """
    QPushButton, QComboBox, QCheckBox::indicator {{
        transition: all 0.15s cubic-bezier(0.4, 0, 0.2, 1);
    }}
    QPushButton:hover {{
        transform: translateY(-1px);
    }}
    QPushButton:pressed {{
        transform: translateY(0px);
    }}
"""

class GlassCard(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)


class HumanTyperWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.config = load_config()
        self.doc_path = ""
        self.typer = WordTyper()
        self.worker_thread = None
        self._is_typing = False
        self._maximized = False
        self._anim_timer = QTimer()
        self.init_ui()
        self.connect_signals()
        self.restore_config()

    def init_ui(self):
        self.setWindowTitle("Human Typer")
        self.setWindowFlags(Qt.WindowType.FramelessWindowHint | Qt.WindowType.Window)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.resize(800, 820)
        self.setMinimumSize(560, 600)

        # Center on screen
        screen = QApplication.primaryScreen().geometry()
        self.move((screen.width() - 800) // 2, (screen.height() - 820) // 2)

        # Main widget
        main = QWidget()
        main.setStyleSheet("background: transparent;")
        self.setCentralWidget(main)

        outer = QVBoxLayout(main)
        outer.setContentsMargins(0, 0, 0, 0)

        # Glass container
        self.container = QFrame()
        self.container.setObjectName("glassContainer")
        self.container.setStyleSheet(f"""
            #glassContainer {{
                background: rgba(245, 245, 250, 0.72);
                border: 1px solid rgba(255, 255, 255, 0.35);
                border-radius: 16px;
            }}
        """)
        container_layout = QVBoxLayout(self.container)
        container_layout.setContentsMargins(28, 0, 28, 24)
        container_layout.setSpacing(14)

        outer.addWidget(self.container)

        # ── Title bar ──
        title_bar = QWidget()
        title_bar.setFixedHeight(52)
        title_bar.setStyleSheet("background: transparent;")
        tb_layout = QHBoxLayout(title_bar)
        tb_layout.setContentsMargins(0, 0, 0, 0)

        icon_label = QLabel("✎")
        icon_label.setStyleSheet(f"color: {COLORS['accent']}; font-size: 22px; font-weight: bold; background: transparent;")
        tb_layout.addWidget(icon_label)

        title_label = QLabel("Human Typer")
        title_label.setStyleSheet(f"color: {COLORS['text']}; font-size: {FONT_SIZE}px; font-weight: 600; background: transparent; margin-left: 8px;")
        tb_layout.addWidget(title_label)

        tb_layout.addStretch()

        self.theme_btn = QPushButton("🌙")
        self.theme_btn.setFixedSize(36, 30)
        self.theme_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.theme_btn.setToolTip("Toggle grey theme")
        self.theme_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {COLORS['text_dim']};
                border: none; border-radius: 8px; font-size: {FONT_SIZE}px;
            }}
            QPushButton:hover {{ background: rgba(0,0,0,0.08); color: {COLORS['text']}; }}
        """)
        self.theme_btn.clicked.connect(self.toggle_theme)
        tb_layout.addWidget(self.theme_btn)

        self.min_btn = QPushButton("─")
        self.min_btn.setFixedSize(36, 30)
        self.min_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.min_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {COLORS['text_dim']};
                border: none; border-radius: 8px; font-size: {FONT_SIZE}px; font-weight: bold;
            }}
            QPushButton:hover {{ background: rgba(0,0,0,0.08); color: {COLORS['text']}; }}
        """)
        self.min_btn.clicked.connect(self.showMinimized)
        tb_layout.addWidget(self.min_btn)

        self.max_btn = QPushButton("□")
        self.max_btn.setFixedSize(36, 30)
        self.max_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.max_btn.setToolTip("Maximise")
        self.max_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {COLORS['text_dim']};
                border: none; border-radius: 8px; font-size: {FONT_SIZE}px; font-weight: bold;
            }}
            QPushButton:hover {{ background: rgba(0,0,0,0.08); color: {COLORS['text']}; }}
        """)
        self.max_btn.clicked.connect(self.toggle_maximize)
        tb_layout.addWidget(self.max_btn)

        self.close_btn = QPushButton("✕")
        self.close_btn.setFixedSize(36, 30)
        self.close_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.close_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {COLORS['text_dim']};
                border: none; border-radius: 8px; font-size: {FONT_SIZE}px; font-weight: bold;
            }}
            QPushButton:hover {{ background: rgba(220,38,38,0.12); color: {COLORS['red']}; }}
        """)
        self.close_btn.clicked.connect(self.close)
        tb_layout.addWidget(self.close_btn)

        container_layout.addWidget(title_bar)
        self.title_bar_widget = title_bar

        # ── Tab widget ──
        self.tab_widget = QTabWidget()
        self.tab_widget.setDocumentMode(True)
        self.tab_widget.setStyleSheet(f"""
            QTabWidget::pane {{ background: transparent; border: none; }}
            QTabBar::tab {{
                background: transparent; color: {COLORS['text_dim']};
                border: none; padding: 8px 18px;
                font-size: 15px; font-weight: 600;
                margin-right: 2px; border-radius: 10px 10px 0 0;
            }}
            QTabBar::tab:selected {{
                background: rgba(255,255,255,0.15); color: {COLORS['accent']};
            }}
            QTabBar::tab:hover:!selected {{
                background: rgba(255,255,255,0.06); color: {COLORS['text']};
            }}
        """)

        # ── Write tab ──
        self.write_scroll = QScrollArea()
        self.write_scroll.setWidgetResizable(True)
        self.write_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.write_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.write_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.write_scroll.setStyleSheet(self._scroll_style())
        write_content = QWidget()
        write_content.setStyleSheet("background: transparent;")
        self.write_layout = QVBoxLayout(write_content)
        self.write_layout.setContentsMargins(0, 0, 0, 0)
        self.write_layout.setSpacing(14)
        self.write_scroll.setWidget(write_content)

        # ── Generate tab ──
        self.gen_scroll = QScrollArea()
        self.gen_scroll.setWidgetResizable(True)
        self.gen_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.gen_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.gen_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.gen_scroll.setStyleSheet(self._scroll_style())
        gen_content = QWidget()
        gen_content.setStyleSheet("background: transparent;")
        self.gen_layout = QVBoxLayout(gen_content)
        self.gen_layout.setContentsMargins(0, 0, 0, 0)
        self.gen_layout.setSpacing(14)
        self.gen_scroll.setWidget(gen_content)

        self.tab_widget.addTab(self.write_scroll, "✎  Write")
        self.tab_widget.addTab(self.gen_scroll, "⚡  Generate")
        container_layout.addWidget(self.tab_widget, 1)

        # ── API Key section ──
        self.api_card = GlassCard()
        self.api_card.setObjectName("apiCard")
        api_layout = QVBoxLayout(self.api_card)
        api_layout.setContentsMargins(18, 14, 18, 12)
        api_layout.setSpacing(8)

        self.api_header = QLabel("AI PROVIDER")
        self.api_header.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        api_layout.addWidget(self.api_header)

        api_row = QHBoxLayout()
        api_row.setSpacing(10)

        self.provider_combo = QComboBox()
        self.provider_combo.addItems(["OpenAI", "Gemini", "AgentRouter", "Disabled (no AI)"])
        self.provider_combo.setStyleSheet(f"""
            QComboBox {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px; min-width: 140px;
            }}
            QComboBox::drop-down {{ border: none; width: 28px; }}
            QComboBox::down-arrow {{ image: none; border-left: 5px solid transparent;
                border-right: 5px solid transparent; border-top: 7px solid {COLORS['text_dim']};
                margin-right: 8px; }}
            QComboBox:hover {{ border-color: {COLORS['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 8px;
                selection-background-color: {COLORS['accent']}; padding: 4px;
            }}
        """)
        api_row.addWidget(self.provider_combo)

        self.api_key_input = QLineEdit()
        self.api_key_input.setPlaceholderText("sk-... (optional)")
        self.api_key_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.api_key_input.setStyleSheet(f"""
            QLineEdit {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px;
            }}
            QLineEdit:focus {{ border-color: {COLORS['accent']}; }}
            QLineEdit:hover {{ border-color: {COLORS['accent_hover']}; }}
        """)
        api_row.addWidget(self.api_key_input, 1)

        self.toggle_key_btn = QPushButton("👁")
        self.toggle_key_btn.setFixedSize(38, 38)
        self.toggle_key_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.toggle_key_btn.setStyleSheet(f"""
            QPushButton {{
                background: {COLORS['input_bg']}; color: {COLORS['text_dim']};
                border: 1px solid {COLORS['card_border']}; border-radius: 10px; font-size: {FONT_SIZE}px;
            }}
            QPushButton:hover {{ background: rgba(0,0,0,0.06); border-color: {COLORS['accent']}; }}
        """)
        self.toggle_key_btn.clicked.connect(self.toggle_key_visibility)
        api_row.addWidget(self.toggle_key_btn)

        api_layout.addLayout(api_row)

        # Model selector (for AgentRouter)
        model_row = QHBoxLayout()
        model_row.setSpacing(10)

        model_label = QLabel("Model:")
        model_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; background: transparent;")
        model_row.addWidget(model_label)

        self.model_combo = QComboBox()
        self.model_combo.addItems([
            "gpt-5.5", "glm-5.2",
        ])
        self.model_combo.setCurrentText("gpt-5.5")
        self.model_combo.setStyleSheet(f"""
            QComboBox {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px; min-width: 200px;
            }}
            QComboBox::drop-down {{ border: none; width: 28px; }}
            QComboBox::down-arrow {{ image: none; border-left: 5px solid transparent;
                border-right: 5px solid transparent; border-top: 7px solid {COLORS['text_dim']};
                margin-right: 8px; }}
            QComboBox:hover {{ border-color: {COLORS['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 8px;
                selection-background-color: {COLORS['accent']}; padding: 4px;
            }}
        """)
        self.model_combo.setVisible(False)
        model_row.addWidget(self.model_combo)

        model_row.addStretch()
        api_layout.addLayout(model_row)
        self.model_row_widget = model_row

        # Humanizer options
        humanize_opts = QHBoxLayout()
        humanize_opts.setSpacing(16)

        self.humanize_local_cb = QCheckBox("Anti AI-Detection (local)")
        self.humanize_local_cb.setChecked(True)
        self._style_checkbox(self.humanize_local_cb, COLORS['green'])
        humanize_opts.addWidget(self.humanize_local_cb)

        self.humanize_ai_cb = QCheckBox("Humanize with AI")
        self.humanize_ai_cb.setEnabled(False)
        self._style_checkbox(self.humanize_ai_cb)
        humanize_opts.addWidget(self.humanize_ai_cb)

        humanize_opts.addStretch()

        self.system_prompt_cb = QCheckBox("Generate from prompt")
        self.system_prompt_cb.setEnabled(False)
        self._style_checkbox(self.system_prompt_cb)
        humanize_opts.addWidget(self.system_prompt_cb)

        api_layout.addLayout(humanize_opts)

        # Prompt input (shown when "Generate from prompt" is checked)
        self.prompt_input = QTextEdit()
        self.prompt_input.setPlaceholderText("Enter your assignment topic / prompt here...")
        self.prompt_input.setFixedHeight(80)
        self.prompt_input.setVisible(False)
        self.prompt_input.setStyleSheet(f"""
            QTextEdit {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['accent']}; border-radius: 10px;
                padding: 10px 14px; font-size: {FONT_SIZE}px;
            }}
            QTextEdit:focus {{ border-color: {COLORS['accent_hover']}; }}
        """)
        api_layout.addWidget(self.prompt_input)
        self.system_prompt_cb.toggled.connect(self.prompt_input.setVisible)

        self.gen_layout.addWidget(self.api_card)

        # ── Text Input section ──
        self.text_card = GlassCard()
        self.text_card.setObjectName("textCard")
        text_layout = QVBoxLayout(self.text_card)
        text_layout.setContentsMargins(18, 14, 18, 14)
        text_layout.setSpacing(8)

        text_header_row = QHBoxLayout()
        text_header_row.setContentsMargins(0, 0, 0, 0)
        self.text_header = QLabel("ASSIGNMENT TEXT")
        self.text_header.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        text_header_row.addWidget(self.text_header)
        text_header_row.addStretch()
        self.import_btn = QPushButton("Import File")
        self.import_btn.setFixedHeight(30)
        self.import_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.import_btn.setStyleSheet(f"""
            QPushButton {{
                background: {COLORS['input_bg']}; color: {COLORS['accent']};
                border: 1px solid {COLORS['accent']}; border-radius: 8px;
                font-size: 13px; font-weight: 600; padding: 0 12px;
            }}
            QPushButton:hover {{ background: {COLORS['accent']}; color: white; }}
        """)
        self.import_btn.clicked.connect(self.import_file)
        text_header_row.addWidget(self.import_btn)
        text_layout.addLayout(text_header_row)

        self.text_input = QTextEdit()
        self.text_input.setPlaceholderText("Paste your assignment text here...")
        self.text_input.setMinimumHeight(240)
        self.text_input.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.text_input.setStyleSheet(f"""
            QTextEdit {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 12px;
                padding: 14px; font-size: {FONT_SIZE}px; line-height: 1.7;
                selection-background-color: {COLORS['accent']};
            }}
            QTextEdit:focus {{ border-color: {COLORS['accent']}; }}
            QTextEdit:hover {{ border-color: {COLORS['accent_hover']}; }}
            QScrollBar:vertical {{
                background: {COLORS['input_bg']}; width: 10px; border-radius: 5px; margin: 2px 0;
            }}
            QScrollBar::handle:vertical {{
                background: {COLORS['text_dim']}; min-height: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:vertical:hover {{ background: {COLORS['accent']}; }}
            QScrollBar::handle:vertical:pressed {{ background: {COLORS['accent_hover']}; }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: none; }}
            QScrollBar:horizontal {{
                background: {COLORS['input_bg']}; height: 10px; border-radius: 5px; margin: 0 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {COLORS['text_dim']}; min-width: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:horizontal:hover {{ background: {COLORS['accent']}; }}
            QScrollBar::handle:horizontal:pressed {{ background: {COLORS['accent_hover']}; }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: none; }}
        """)
        self.text_input.textChanged.connect(self.update_write_button)
        text_layout.addWidget(self.text_input, 1)

        self.write_layout.addWidget(self.text_card, 1)

        # ── Questions section ──
        self.questions_card = GlassCard()
        self.questions_card.setObjectName("questionsCard")
        questions_layout = QVBoxLayout(self.questions_card)
        questions_layout.setContentsMargins(18, 14, 18, 14)
        questions_layout.setSpacing(8)

        self.questions_header = QLabel("QUESTIONS (AI GENERATOR)")
        self.questions_header.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        questions_layout.addWidget(self.questions_header)

        # Scroll area for question list
        self.questions_scroll = QScrollArea()
        self.questions_scroll.setWidgetResizable(True)
        self.questions_scroll.setMinimumHeight(120)
        self.questions_scroll.setMaximumHeight(260)
        self.questions_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.questions_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.questions_scroll.setStyleSheet(f"""
            QScrollArea {{ background: transparent; border: 1px solid {COLORS['card_border']}; border-radius: 10px; }}
            QScrollArea > QWidget > QWidget {{ background: transparent; }}
            QScrollBar:vertical {{ background: {COLORS['input_bg']}; width: 10px; border-radius: 5px; margin: 2px 0; }}
            QScrollBar::handle:vertical {{ background: {COLORS['text_dim']}; min-height: 30px; border-radius: 5px; }}
            QScrollBar::handle:vertical:hover {{ background: {COLORS['accent']}; }}
            QScrollBar::handle:vertical:pressed {{ background: {COLORS['accent_hover']}; }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: none; }}
            QScrollBar:horizontal {{
                background: {COLORS['input_bg']}; height: 10px; border-radius: 5px; margin: 0 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {COLORS['text_dim']}; min-width: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:horizontal:hover {{ background: {COLORS['accent']}; }}
            QScrollBar::handle:horizontal:pressed {{ background: {COLORS['accent_hover']}; }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: none; }}
        """)
        scroll_content = QWidget()
        scroll_content.setStyleSheet("background: transparent;")
        self.questions_container = QVBoxLayout(scroll_content)
        self.questions_container.setContentsMargins(8, 8, 8, 8)
        self.questions_container.setSpacing(6)
        self.questions_container.addStretch()
        self.questions_scroll.setWidget(scroll_content)
        questions_layout.addWidget(self.questions_scroll)

        # Question entries
        self.question_entries = []
        self._question_counter = 0

        # Bottom row: add + word limit + generate
        q_row = QHBoxLayout()
        q_row.setSpacing(10)

        self.add_question_btn = QPushButton("+ Add Question")
        self.add_question_btn.setFixedHeight(36)
        self.add_question_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.add_question_btn.setStyleSheet(f"""
            QPushButton {{
                background: {COLORS['input_bg']}; color: {COLORS['accent']};
                border: 1.5px dashed {COLORS['accent']}; border-radius: 10px;
                font-size: 15px; font-weight: 600; padding: 0 18px;
            }}
            QPushButton:hover {{ background: {COLORS['accent']}; color: white; }}
        """)
        self.add_question_btn.clicked.connect(self._add_question)
        q_row.addWidget(self.add_question_btn)

        q_row.addStretch()

        wl_label = QLabel("Words/answer:")
        wl_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: 15px; background: transparent;")
        q_row.addWidget(wl_label)

        self.word_limit_spin = QSpinBox()
        self.word_limit_spin.setRange(50, 5000)
        self.word_limit_spin.setValue(500)
        self.word_limit_spin.setSingleStep(50)
        self.word_limit_spin.setFixedHeight(36)
        self.word_limit_spin.setFixedWidth(90)
        self.word_limit_spin.setStyleSheet(f"""
            QSpinBox {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 8px;
                padding: 4px 8px; font-size: 15px;
            }}
            QSpinBox:focus {{ border-color: {COLORS['accent']}; }}
        """)
        q_row.addWidget(self.word_limit_spin)

        self.gen_write_btn = QPushButton("Generate && Write")
        self.gen_write_btn.setFixedHeight(40)
        self.gen_write_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.gen_write_btn.setEnabled(False)
        self.gen_write_btn.setStyleSheet(f"""
            QPushButton {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {COLORS['green']}, stop:1 #34d399);
                color: white; border: none; border-radius: 10px;
                font-size: 15px; font-weight: 600; padding: 0 20px;
            }}
            QPushButton:hover {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #059669, stop:1 #10b981);
            }}
            QPushButton:disabled {{
                background: rgba(5,150,105,0.25); color: rgba(255,255,255,0.3);
            }}
        """)
        self.gen_write_btn.clicked.connect(self.generate_from_questions)
        q_row.addWidget(self.gen_write_btn)

        questions_layout.addLayout(q_row)
        self.gen_layout.addWidget(self.questions_card)
        self.gen_layout.addStretch()

        # Add first question entry
        self._add_question()

        # ── File & Speed section ──
        self.file_card = GlassCard()
        self.file_card.setObjectName("fileCard")
        file_layout = QVBoxLayout(self.file_card)
        file_layout.setContentsMargins(18, 14, 18, 14)
        file_layout.setSpacing(10)

        self.file_header = QLabel("DOCUMENT")
        self.file_header.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        file_layout.addWidget(self.file_header)

        file_row = QHBoxLayout()
        file_row.setSpacing(10)

        self.file_path_label = QLabel("No file selected — new document will be created")
        self.file_path_label.setStyleSheet(f"""
            color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; background: transparent;
            padding: 10px 14px; border: 1px dashed {COLORS['card_border']}; border-radius: 10px;
        """)
        self.file_path_label.setWordWrap(True)
        file_row.addWidget(self.file_path_label, 1)

        self.choose_file_btn = QPushButton("Browse")
        self.choose_file_btn.setFixedHeight(42)
        self.choose_file_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.choose_file_btn.setStyleSheet(f"""
            QPushButton {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 10px;
                padding: 0 24px; font-size: {FONT_SIZE}px; font-weight: 500;
            }}
            QPushButton:hover {{ background: white; border-color: {COLORS['accent']}; }}
            QPushButton:pressed {{ background: rgba(0,0,0,0.04); }}
        """)
        self.choose_file_btn.clicked.connect(self.choose_file)
        file_row.addWidget(self.choose_file_btn)

        file_layout.addLayout(file_row)

        # Speed + bottom row
        speed_row = QHBoxLayout()
        self.speed_label = QLabel("Typing Speed:")
        self.speed_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 500; background: transparent;")
        speed_row.addWidget(self.speed_label)

        self.speed_combo = QComboBox()
        self.speed_combo.addItems(["slow", "normal", "fast"])
        self.speed_combo.setCurrentText("normal")
        self.speed_combo.setStyleSheet(f"""
            QComboBox {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 8px;
                padding: 6px 12px; font-size: {FONT_SIZE}px; min-width: 90px;
            }}
            QComboBox::drop-down {{ border: none; width: 22px; }}
            QComboBox::down-arrow {{ image: none; border-left: 4px solid transparent;
                border-right: 4px solid transparent; border-top: 6px solid {COLORS['text_dim']};
                margin-right: 6px; }}
            QComboBox:hover {{ border-color: {COLORS['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 6px;
                selection-background-color: {COLORS['accent']};
            }}
        """)
        speed_row.addWidget(self.speed_combo)
        speed_row.addStretch()

        file_layout.addLayout(speed_row)
        self.write_layout.addWidget(self.file_card)

        # ── Status & Write button ──
        self.bottom_card = GlassCard()
        self.bottom_card.setObjectName("bottomCard")
        bottom_layout = QVBoxLayout(self.bottom_card)
        bottom_layout.setContentsMargins(18, 14, 18, 14)
        bottom_layout.setSpacing(12)

        self.status_label = QLabel("Ready — paste your text and pick a file, then press Write.")
        self.status_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 450; background: transparent;")
        self.status_label.setWordWrap(True)
        bottom_layout.addWidget(self.status_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch()

        self.review_btn = QPushButton("Review with AI ")
        self.review_btn.setFixedHeight(44)
        self.review_btn.setMinimumWidth(160)
        self.review_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.review_btn.setEnabled(False)
        self.review_btn.setStyleSheet(f"""
            QPushButton {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1.5px solid {COLORS['accent']}; border-radius: 14px;
                font-size: 16px; font-weight: 600; padding: 0 20px;
            }}
            QPushButton:hover {{ background: {COLORS['accent']}; color: white; }}
            QPushButton:pressed {{ background: {COLORS['accent_hover']}; }}
            QPushButton:disabled {{
                background: rgba(0,0,0,0.04); color: rgba(0,0,0,0.2);
                border-color: rgba(0,0,0,0.08);
            }}
        """)
        self.review_btn.clicked.connect(self.review_text)
        btn_row.addWidget(self.review_btn)

        self.write_btn = QPushButton("Write to Word")
        self.write_btn.setFixedHeight(52)
        self.write_btn.setMinimumWidth(220)
        self.write_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.write_btn.setEnabled(False)
        self.write_btn.setStyleSheet(f"""
            QPushButton {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {COLORS['accent']}, stop:1 #818cf8);
                color: white; border: none; border-radius: 14px;
                font-size: {FONT_SIZE}px; font-weight: 600; padding: 0 36px;
            }}
            QPushButton:hover {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {COLORS['accent_hover']}, stop:1 #93a5fe);
            }}
            QPushButton:pressed {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #4338ca, stop:1 #6366f1);
            }}
            QPushButton:disabled {{
                background: rgba(79,70,229,0.25); color: rgba(0,0,0,0.2);
            }}
        """)
        self.write_btn.clicked.connect(self.start_typing)
        btn_row.addWidget(self.write_btn)

        self.stop_btn = QPushButton("■  Stop")
        self.stop_btn.setFixedHeight(52)
        self.stop_btn.setMinimumWidth(160)
        self.stop_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.stop_btn.setVisible(False)
        self.stop_btn.setStyleSheet(f"""
            QPushButton {{
                background: #991b1b; color: white;
                border: none; border-radius: 14px;
                font-size: {FONT_SIZE}px; font-weight: 600; padding: 0 24px;
            }}
            QPushButton:hover {{
                background: #b91c1c;
            }}
            QPushButton:pressed {{
                background: #7f1d1d;
            }}
        """)
        self.stop_btn.clicked.connect(self.stop_typing)
        btn_row.addWidget(self.stop_btn)

        btn_row.addStretch()

        bottom_layout.addLayout(btn_row)
        container_layout.addWidget(self.bottom_card)

        self._apply_theme()

    def _scroll_style(self):
        C = THEMES[CURRENT_THEME]
        return f"""
            QScrollArea {{ background: transparent; border: none; }}
            QScrollArea > QWidget > QWidget {{ background: transparent; }}
            QScrollBar:vertical {{ background: {C['input_bg']}; width: 10px; border-radius: 5px; margin: 2px 0; }}
            QScrollBar::handle:vertical {{ background: {C['text_dim']}; min-height: 30px; border-radius: 5px; }}
            QScrollBar::handle:vertical:hover {{ background: {C['accent']}; }}
            QScrollBar::handle:vertical:pressed {{ background: {C['accent_hover']}; }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: none; }}
        """

    def _style_checkbox(self, cb, color=None):
        accent = color or COLORS['accent']
        cb.setStyleSheet(f"""
            QCheckBox {{
                color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px;
                spacing: 8px; background: transparent; font-weight: 450;
            }}
            QCheckBox::indicator {{
                width: 18px; height: 18px; border-radius: 5px;
                border: 2px solid {COLORS['card_border']};
                background: {COLORS['input_bg']};
                transition: all 0.12s cubic-bezier(0.4,0,0.2,1);
            }}
            QCheckBox::indicator:checked {{
                background: {accent}; border-color: {accent};
            }}
            QCheckBox:hover {{ color: {COLORS['text']}; }}
            QCheckBox:hover::indicator {{ border-color: {accent}; }}
        """)

    # ── ── ── ── ── ── ── ──
    # EVENTS / SIGNALS
    # ── ── ── ── ── ── ── ──

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            # Check if click is on title bar area
            pos = self.title_bar_widget.mapFromGlobal(event.globalPosition().toPoint())
            if self.title_bar_widget.rect().contains(pos):
                self._drag_pos = event.globalPosition().toPoint()
                self._dragging = True
                event.accept()

    def mouseMoveEvent(self, event):
        if hasattr(self, '_dragging') and self._dragging:
            self.move(self.pos() + event.globalPosition().toPoint() - self._drag_pos)
            self._drag_pos = event.globalPosition().toPoint()
            event.accept()

    def mouseReleaseEvent(self, event):
        if hasattr(self, '_dragging'):
            self._dragging = False

    def connect_signals(self):
        self.typer.signals.status.connect(self.on_status)
        self.typer.signals.progress.connect(self.on_progress)
        self.typer.signals.error.connect(self.on_error)
        self.typer.signals.done.connect(self.on_done)
        self.provider_combo.currentTextChanged.connect(self.on_provider_change)

    def on_provider_change(self, provider):
        has_api = provider != "Disabled (no AI)"
        self.humanize_ai_cb.setEnabled(has_api)
        self.system_prompt_cb.setEnabled(has_api)
        is_agentrouter = provider == "AgentRouter"
        self.model_combo.setVisible(is_agentrouter)
        for i in range(self.model_row_widget.count()):
            w = self.model_row_widget.itemAt(i).widget()
            if w and isinstance(w, QLabel):
                w.setVisible(is_agentrouter)

    def toggle_key_visibility(self):
        if self.api_key_input.echoMode() == QLineEdit.EchoMode.Password:
            self.api_key_input.setEchoMode(QLineEdit.EchoMode.Normal)
            self.toggle_key_btn.setText("🙈")
        else:
            self.api_key_input.setEchoMode(QLineEdit.EchoMode.Password)
            self.toggle_key_btn.setText("👁")

    def choose_file(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "Select Word Document", "",
            "Word Documents (*.docx *.doc);;All Files (*.*)"
        )
        if path:
            self.doc_path = path
            self.file_path_label.setText(os.path.basename(path))
            self.file_path_label.setStyleSheet(f"""
                color: {COLORS['text']}; font-size: {FONT_SIZE}px; background: transparent;
                padding: 8px 12px; border: 1px solid {COLORS['accent']}; border-radius: 8px;
            """)
            self.update_write_button()

    def import_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Import File", "",
            "Text & Word Documents (*.txt *.docx *.doc);;All Files (*.*)"
        )
        if not path:
            return
        try:
            ext = Path(path).suffix.lower()
            if ext == ".txt":
                text = Path(path).read_text(encoding="utf-8", errors="replace")
            elif ext in (".docx", ".doc"):
                pythoncom.CoInitialize()
                try:
                    word = win32com.client.Dispatch("Word.Application")
                    word.Visible = False
                    doc = word.Documents.Open(os.path.abspath(path))
                    text = doc.Range().Text
                    doc.Close(False)
                    word.Quit()
                finally:
                    pythoncom.CoUninitialize()
            else:
                text = Path(path).read_text(encoding="utf-8", errors="replace")
            self.text_input.setPlainText(text.strip())
            self.status_label.setText(f"Imported: {os.path.basename(path)} ({len(text.strip())} chars)")
            self.status_label.setStyleSheet(f"color: {COLORS['green']}; font-size: {FONT_SIZE}px; background: transparent;")
        except Exception as e:
            QMessageBox.warning(self, "Import Error", f"Failed to read file:\n{e}")

    def update_write_button(self):
        has_text = bool(self.text_input.toPlainText().strip())
        has_file = bool(self.doc_path) or True  # Always can create new doc
        is_idle = not self._is_typing
        self.write_btn.setEnabled(has_text and is_idle)
        self.review_btn.setEnabled(has_text and is_idle)
        if is_idle:
            self._update_gen_button()

    def _apply_theme(self):
        C = THEMES[CURRENT_THEME]
        # Container background
        self.container.setStyleSheet(f"""
            #glassContainer {{
                background: {C['card_bg']};
                border: 1px solid {C['card_border_glass']};
                border-radius: 16px;
            }}
        """)
        # GlassCards
        for card in (self.api_card, self.text_card, self.questions_card, self.file_card, self.bottom_card):
            card.setStyleSheet(f"""
                GlassCard {{
                    background: {C['card']};
                    border: 1px solid {C['card_border']};
                    border-radius: 16px;
                }}
            """)
        # Title buttons
        for btn in (self.theme_btn, self.min_btn, self.max_btn):
            btn.setStyleSheet(f"""
                QPushButton {{
                    background: rgba(0,0,0,0.04); color: {C['text_dim']};
                    border: none; border-radius: 8px; font-size: {FONT_SIZE}px; font-weight: bold;
                }}
                QPushButton:hover {{ background: rgba(0,0,0,0.08); color: {C['text']}; }}
            """)
        self.close_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {C['text_dim']};
                border: none; border-radius: 8px; font-size: {FONT_SIZE}px; font-weight: bold;
            }}
            QPushButton:hover {{ background: rgba(220,38,38,0.12); color: {C['red']}; }}
        """)
        # Provider
        self.provider_combo.setStyleSheet(f"""
            QComboBox {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px; min-width: 140px;
            }}
            QComboBox::drop-down {{ border: none; width: 28px; }}
            QComboBox::down-arrow {{ image: none; border-left: 5px solid transparent;
                border-right: 5px solid transparent; border-top: 7px solid {C['text_dim']};
                margin-right: 8px; }}
            QComboBox:hover {{ border-color: {C['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 8px;
                selection-background-color: {C['accent']}; padding: 4px;
            }}
        """)
        # API key input
        self.api_key_input.setStyleSheet(f"""
            QLineEdit {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px;
            }}
            QLineEdit:focus {{ border-color: {C['accent']}; }}
            QLineEdit:hover {{ border-color: {C['accent_hover']}; }}
        """)
        # Toggle key
        self.toggle_key_btn.setStyleSheet(f"""
            QPushButton {{
                background: {C['input_bg']}; color: {C['text_dim']};
                border: 1px solid {C['card_border']}; border-radius: 10px; font-size: {FONT_SIZE}px;
            }}
            QPushButton:hover {{ background: rgba(0,0,0,0.06); border-color: {C['accent']}; }}
        """)
        # Model combo (AgentRouter)
        self.model_combo.setStyleSheet(f"""
            QComboBox {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 10px;
                padding: 8px 14px; font-size: {FONT_SIZE}px; min-width: 200px;
            }}
            QComboBox::drop-down {{ border: none; width: 28px; }}
            QComboBox::down-arrow {{ image: none; border-left: 5px solid transparent;
                border-right: 5px solid transparent; border-top: 7px solid {C['text_dim']};
                margin-right: 8px; }}
            QComboBox:hover {{ border-color: {C['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 8px;
                selection-background-color: {C['accent']}; padding: 4px;
            }}
        """)
        # Prompt input
        self.prompt_input.setStyleSheet(f"""
            QTextEdit {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['accent']}; border-radius: 10px;
                padding: 10px 14px; font-size: {FONT_SIZE}px;
            }}
            QTextEdit:focus {{ border-color: {C['accent_hover']}; }}
        """)
        # Checkboxes
        for cb in (self.humanize_local_cb, self.humanize_ai_cb, self.system_prompt_cb):
            accent = C['green'] if cb is self.humanize_local_cb else C['accent']
            cb.setStyleSheet(f"""
                QCheckBox {{
                    color: {C['text_dim']}; font-size: {FONT_SIZE}px;
                    spacing: 8px; background: transparent; font-weight: 450;
                }}
                QCheckBox::indicator {{
                    width: 18px; height: 18px; border-radius: 5px;
                    border: 2px solid {C['card_border']};
                    background: {C['input_bg']};
                    transition: all 0.12s cubic-bezier(0.4,0,0.2,1);
                }}
                QCheckBox::indicator:checked {{
                    background: {accent}; border-color: {accent};
                }}
                QCheckBox:hover {{ color: {C['text']}; }}
                QCheckBox:hover::indicator {{ border-color: {accent}; }}
            """)
        # Text input
        self.text_input.setStyleSheet(f"""
            QTextEdit {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 12px;
                padding: 14px; font-size: {FONT_SIZE}px; line-height: 1.7;
                selection-background-color: {C['accent']};
            }}
            QTextEdit:focus {{ border-color: {C['accent']}; }}
            QTextEdit:hover {{ border-color: {C['accent_hover']}; }}
            QScrollBar:vertical {{
                background: {C['input_bg']}; width: 10px; border-radius: 5px; margin: 2px 0;
            }}
            QScrollBar::handle:vertical {{
                background: {C['text_dim']}; min-height: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:vertical:hover {{ background: {C['accent']}; }}
            QScrollBar::handle:vertical:pressed {{ background: {C['accent_hover']}; }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: none; }}
            QScrollBar:horizontal {{
                background: {C['input_bg']}; height: 10px; border-radius: 5px; margin: 0 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {C['text_dim']}; min-width: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:horizontal:hover {{ background: {C['accent']}; }}
            QScrollBar::handle:horizontal:pressed {{ background: {C['accent_hover']}; }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: none; }}
        """)
        # Questions card
        self.questions_header.setStyleSheet(f"color: {C['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        self.questions_scroll.setStyleSheet(f"""
            QScrollArea {{ background: transparent; border: 1px solid {C['card_border']}; border-radius: 10px; }}
            QScrollArea > QWidget > QWidget {{ background: transparent; }}
            QScrollBar:vertical {{ background: {C['input_bg']}; width: 10px; border-radius: 5px; margin: 2px 0; }}
            QScrollBar::handle:vertical {{ background: {C['text_dim']}; min-height: 30px; border-radius: 5px; }}
            QScrollBar::handle:vertical:hover {{ background: {C['accent']}; }}
            QScrollBar::handle:vertical:pressed {{ background: {C['accent_hover']}; }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: none; }}
            QScrollBar:horizontal {{
                background: {C['input_bg']}; height: 10px; border-radius: 5px; margin: 0 2px;
            }}
            QScrollBar::handle:horizontal {{
                background: {C['text_dim']}; min-width: 30px; border-radius: 5px;
            }}
            QScrollBar::handle:horizontal:hover {{ background: {C['accent']}; }}
            QScrollBar::handle:horizontal:pressed {{ background: {C['accent_hover']}; }}
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: none; }}
        """)
        # Tab widget
        self.tab_widget.setStyleSheet(f"""
            QTabWidget::pane {{ background: transparent; border: none; }}
            QTabBar::tab {{
                background: transparent; color: {C['text_dim']};
                border: none; padding: 8px 18px;
                font-size: 15px; font-weight: 600;
                margin-right: 2px; border-radius: 10px 10px 0 0;
            }}
            QTabBar::tab:selected {{
                background: rgba(255,255,255,0.15); color: {C['accent']};
            }}
            QTabBar::tab:hover:!selected {{
                background: rgba(255,255,255,0.06); color: {C['text']};
            }}
        """)
        # Scroll areas
        for sa in (self.write_scroll, self.gen_scroll):
            sa.setStyleSheet(self._scroll_style())
        self.add_question_btn.setStyleSheet(f"""
            QPushButton {{
                background: {C['input_bg']}; color: {C['accent']};
                border: 1.5px dashed {C['accent']}; border-radius: 10px;
                font-size: 15px; font-weight: 600; padding: 0 18px;
            }}
            QPushButton:hover {{ background: {C['accent']}; color: white; }}
        """)
        self.word_limit_spin.setStyleSheet(f"""
            QSpinBox {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 8px;
                padding: 4px 8px; font-size: 15px;
            }}
            QSpinBox:focus {{ border-color: {C['accent']}; }}
        """)
        self.gen_write_btn.setStyleSheet(f"""
            QPushButton {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {C['green']}, stop:1 #34d399);
                color: white; border: none; border-radius: 10px;
                font-size: 15px; font-weight: 600; padding: 0 20px;
            }}
            QPushButton:hover {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #059669, stop:1 #10b981);
            }}
            QPushButton:disabled {{
                background: rgba(5,150,105,0.25); color: rgba(255,255,255,0.3);
            }}
        """)
        # Re-style question entry inputs
        for entry in self.question_entries:
            entry["label"].setStyleSheet(f"color: {C['accent']}; font-size: 15px; font-weight: 700; background: transparent; min-width: 28px;")
            entry["input"].setStyleSheet(f"""
                QTextEdit {{
                    background: {C['input_bg']}; color: {C['text']};
                    border: 1px solid {C['card_border']}; border-radius: 8px;
                    padding: 6px 10px; font-size: 14px;
                }}
                QTextEdit:focus {{ border-color: {C['accent']}; }}
            """)
            entry["btn"].setStyleSheet(f"""
                QPushButton {{
                    background: rgba(0,0,0,0.04); color: {C['text_dim']};
                    border: none; border-radius: 8px; font-size: 14px; font-weight: bold;
                }}
                QPushButton:hover {{ background: rgba(220,38,38,0.12); color: {C['red']}; }}
            """)
            entry["word_limit"].setStyleSheet(f"""
                QSpinBox {{
                    background: {C['input_bg']}; color: {C['text']};
                    border: 1px solid {C['card_border']}; border-radius: 6px;
                    padding: 2px 4px; font-size: 12px;
                }}
                QSpinBox:focus {{ border-color: {C['accent']}; }}
            """)
        # File path label
        if not self.doc_path:
            self.file_path_label.setStyleSheet(f"""
                color: {C['text_dim']}; font-size: {FONT_SIZE}px; background: transparent;
                padding: 10px 14px; border: 1px dashed {C['card_border']}; border-radius: 10px;
            """)
        else:
            self.file_path_label.setStyleSheet(f"""
                color: {C['text']}; font-size: {FONT_SIZE}px; background: transparent;
                padding: 8px 12px; border: 1px solid {C['accent']}; border-radius: 8px;
            """)
        # Browse button
        self.choose_file_btn.setStyleSheet(f"""
            QPushButton {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 10px;
                padding: 0 24px; font-size: {FONT_SIZE}px; font-weight: 500;
            }}
            QPushButton:hover {{ background: white; border-color: {C['accent']}; }}
            QPushButton:pressed {{ background: rgba(0,0,0,0.04); }}
        """)
        # Speed combo
        self.speed_combo.setStyleSheet(f"""
            QComboBox {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 8px;
                padding: 6px 12px; font-size: {FONT_SIZE}px; min-width: 90px;
            }}
            QComboBox::drop-down {{ border: none; width: 22px; }}
            QComboBox::down-arrow {{ image: none; border-left: 4px solid transparent;
                border-right: 4px solid transparent; border-top: 6px solid {C['text_dim']};
                margin-right: 6px; }}
            QComboBox:hover {{ border-color: {C['accent']}; }}
            QComboBox QAbstractItemView {{
                background: white; color: {C['text']};
                border: 1px solid {C['card_border']}; border-radius: 6px;
                selection-background-color: {C['accent']};
            }}
        """)
        # Status label
        is_error = self.status_label.text().startswith("Error:")
        is_success = self.status_label.text().startswith("✓")
        if is_error:
            self.status_label.setStyleSheet(f"color: {C['red']}; font-size: {FONT_SIZE}px; font-weight: 450; background: transparent;")
        elif is_success:
            self.status_label.setStyleSheet(f"color: {C['green']}; font-size: {FONT_SIZE}px; font-weight: 450; background: transparent;")
        else:
            self.status_label.setStyleSheet(f"color: {C['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 450; background: transparent;")
        self.status_label.setWordWrap(True)
        # Header labels
        for hdr in (self.api_header, self.text_header, self.file_header):
            hdr.setStyleSheet(f"color: {C['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 700; letter-spacing: 1.5px; background: transparent;")
        self.import_btn.setStyleSheet(f"""
            QPushButton {{
                background: {C['input_bg']}; color: {C['accent']};
                border: 1px solid {C['accent']}; border-radius: 8px;
                font-size: 13px; font-weight: 600; padding: 0 12px;
            }}
            QPushButton:hover {{ background: {C['accent']}; color: white; }}
        """)
        self.speed_label.setStyleSheet(f"color: {C['text_dim']}; font-size: {FONT_SIZE}px; font-weight: 500; background: transparent;")
        # Review button
        self.review_btn.setStyleSheet(f"""
            QPushButton {{
                background: {C['input_bg']}; color: {C['text']};
                border: 1.5px solid {C['accent']}; border-radius: 14px;
                font-size: 16px; font-weight: 600; padding: 0 20px;
            }}
            QPushButton:hover {{ background: {C['accent']}; color: white; }}
            QPushButton:pressed {{ background: {C['accent_hover']}; }}
            QPushButton:disabled {{
                background: rgba(0,0,0,0.04); color: rgba(0,0,0,0.2);
                border-color: rgba(0,0,0,0.08);
            }}
        """)
        # Write button
        self.write_btn.setStyleSheet(f"""
            QPushButton {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {C['accent']}, stop:1 #818cf8);
                color: white; border: none; border-radius: 14px;
                font-size: {FONT_SIZE}px; font-weight: 600; padding: 0 36px;
            }}
            QPushButton:hover {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {C['accent_hover']}, stop:1 #93a5fe);
            }}
            QPushButton:pressed {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #4338ca, stop:1 #6366f1);
            }}
            QPushButton:disabled {{
                background: rgba(79,70,229,0.25); color: rgba(0,0,0,0.2);
            }}
        """)
        # Stop button
        self.stop_btn.setStyleSheet(f"""
            QPushButton {{
                background: #991b1b; color: white;
                border: none; border-radius: 14px;
                font-size: {FONT_SIZE}px; font-weight: 600; padding: 0 24px;
            }}
            QPushButton:hover {{
                background: #b91c1c;
            }}
            QPushButton:pressed {{
                background: #7f1d1d;
            }}
        """)

    def toggle_theme(self):
        global COLORS, CURRENT_THEME
        new = "grey" if CURRENT_THEME == "light" else "light"
        CURRENT_THEME = new
        COLORS = THEMES[new]
        self.theme_btn.setText("☀️" if new == "grey" else "🌙")
        self.theme_btn.setToolTip("Toggle light theme" if new == "grey" else "Toggle grey theme")
        self._apply_theme()

    def toggle_maximize(self):
        if self._maximized:
            self.showNormal()
            self.max_btn.setText("□")
            self.max_btn.setToolTip("Maximise")
        else:
            self.showMaximized()
            self.max_btn.setText("❐")
            self.max_btn.setToolTip("Restore")
        self._maximized = not self._maximized

    def restore_config(self):
        if "api_key" in self.config:
            self.api_key_input.setText(self.config["api_key"])
        if "provider" in self.config:
            idx = self.provider_combo.findText(self.config["provider"])
            if idx >= 0:
                self.provider_combo.setCurrentIndex(idx)

    def save_api_config(self):
        self.config["api_key"] = self.api_key_input.text()
        self.config["provider"] = self.provider_combo.currentText()
        save_config(self.config)

    # ── ── ── ── ── ── ── ──
    # TYPING WORKFLOW
    # ── ── ── ── ── ── ── ──

    def start_typing(self):
        text = self.text_input.toPlainText().strip()
        if not text:
            return

        self._is_typing = True
        self.write_btn.setVisible(False)
        self.review_btn.setVisible(False)
        self.gen_write_btn.setEnabled(False)
        self.stop_btn.setVisible(True)

        # ── Just type. No AI, no humanizer, no thinking. ──
        speed = self.speed_combo.currentText()
        self.status_label.setText("Opening Word and starting to type...")
        self.status_label.setStyleSheet(f"color: {COLORS['green']}; font-size: {FONT_SIZE}px; background: transparent;")

        self.worker_thread = threading.Thread(
            target=self.typer.type_text,
            args=(text, self.doc_path, speed, not bool(self.doc_path)),
            daemon=True
        )
        self.worker_thread.start()

    def stop_typing(self):
        self.typer.stop()
        self._is_typing = False
        self.stop_btn.setVisible(False)
        self.review_btn.setVisible(True)
        self.write_btn.setVisible(True)
        self.gen_write_btn.setEnabled(True)
        self.update_write_button()
        self.status_label.setText("⏹ Stopped by user.")
        self.status_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; background: transparent;")

    GEMINI_MODELS = ["gemini-2.0-flash", "gemini-1.5-flash", "gemini-1.5-pro"]

    def _call_gemini(self, api_key, system_prompt, user_content, temperature=0.85):
        import requests
        last_error = None
        for model in self.GEMINI_MODELS:
            try:
                resp = requests.post(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}",
                    headers={"Content-Type": "application/json"},
                    json={
                        "contents": [{"parts": [{"text": system_prompt + "\n\n" + user_content}]}],
                        "generationConfig": {
                            "temperature": temperature,
                            "maxOutputTokens": 4000,
                        },
                    },
                    timeout=90,
                )
                data = resp.json()
                if "candidates" in data and data["candidates"]:
                    return data["candidates"][0]["content"]["parts"][0]["text"].strip()
                error = data.get("error", {}).get("message", "Unknown error")
                last_error = error
                if "quota" in error.lower() or "rate" in error.lower():
                    continue
                self.on_error(f"Gemini API error ({model}): {error}")
                return None
            except Exception as e:
                last_error = str(e)
                continue
        self.on_error(f"Gemini quota exceeded. Enable billing at https://aistudio.google.com/apikey or switch to OpenAI.\n{last_error}")
        return None

    def _agentrouter_model(self):
        return self.model_combo.currentText()

    def _call_openai_compatible(self, api_key, provider, system_prompt, user_content, model=None, temperature=0.85, max_tokens=4000):
        if provider == "AgentRouter":
            base_url = "https://agentrouter.org/v1"
            model = model or self._agentrouter_model()
            headers = {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
                "X-Stainless-OS": "Linux",
                "X-Stainless-Arch": "x64",
                "X-Stainless-Lang": "js",
                "X-Stainless-Runtime": "node",
                "X-Stainless-Runtime-Version": "v22.22.1",
                "HTTP-Referer": "https://github.com/RooVetGit/Roo-Cline",
                "X-Title": "Roo Code",
                "User-Agent": "RooCode/3.53.0",
            }
        else:
            base_url = "https://api.openai.com/v1"
            model = model or "gpt-4o-mini"
            headers = {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            }
        try:
            import requests
            resp = requests.post(
                f"{base_url}/chat/completions",
                headers=headers,
                json={
                    "model": model,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_content},
                    ],
                    "temperature": temperature,
                    "max_tokens": max_tokens,
                },
                timeout=120,
            )
            data = resp.json()
            if "choices" in data and data["choices"]:
                return data["choices"][0]["message"]["content"].strip()
            error = data.get("error", {}).get("message", "Unknown error")
            self.on_error(f"{provider} API error: {error}")
            return None
        except Exception as e:
            self.on_error(f"{provider} API error: {e}")
            return None

    def generate_with_ai(self, topic, api_key, provider):
        prompt = (
            "You are a student writing an assignment. Your writing MUST pass AI detection tests.\n\n"
            "CRITICAL RULES:\n"
            "- NEVER use these words: delve, realm, landscape, testament, showcasing, ever-evolving, "
            "nuanced, multifaceted, tapestry, foster, harness, transformative, paradigm, "
            "cutting-edge, revolutionary, leverage, synergy, holistic, robust, seamless, "
            "bespoke, actionable, empower, navigate, comprehensive.\n"
            "- NEVER use filler phrases: 'if you ask me', 'i'd argue that', 'the thing is', "
            "'basically', 'essentially', 'really', 'actually', 'to sum up', 'in conclusion', 'you know'.\n"
            "- DO NOT explain one concept multiple times. Every sentence should add new info.\n"
            "- Vary sentence length: mix SHORT sentences (3-5 words) with longer ones.\n"
            "- Vary sentence openings: don't start every sentence with 'The', 'This', 'It'.\n"
            "- Include specific technical details where relevant — show real understanding.\n"
            "- NEVER use bullet points, numbered lists, or structured formats.\n"
            "- Write ONLY in full paragraphs.\n"
            "- Write concisely. Avoid repeating the same idea in different words.\n"
            "- If this is about C++, do NOT mention 'finally' blocks (C++ has none).\n"
            "- Output ONLY the assignment text, no explanations."
        )
        if provider in ("OpenAI", "AgentRouter"):
            return self._call_openai_compatible(
                api_key, provider, prompt,
                f"Write a detailed assignment about: {topic}",
                temperature=1.0
            )
        elif provider == "Gemini":
            return self._call_gemini(
                api_key, prompt,
                f"Write a detailed assignment about: {topic}",
                temperature=1.0
            )
        return None

    def humanize_with_ai(self, text, api_key, provider):
        prompt = (
            "Rewrite the following text to make it UNDETECTABLE by AI detectors.\n\n"
            "CRITICAL RULES:\n"
            "1. Remove ALL filler phrases: 'if you ask me', 'i'd argue that', 'the thing is', "
            "'basically', 'essentially', 'really', 'actually', 'to sum up', 'in conclusion', 'you know'.\n"
            "2. BURSTINESS: Create dramatic sentence length variation. Add some 3-5 word sentences. "
            "Break long sentences into shorter ones.\n"
            "3. NO AI MARKERS: Remove ALL these words if present: delve, realm, landscape, "
            "testament, nuanced, multifaceted, foster, harness, transformative, paradigm, "
            "leverage, synergy, holistic, seamless, bespoke, actionable, empower, navigate.\n"
            "4. Do NOT repeat the same idea in multiple ways. Each sentence must add new info.\n"
            "5. Sentence openings must be varied. Never start two sentences the same way in a row.\n"
            "6. Keep all facts, arguments, and structure intact.\n"
            "7. If about C++, ensure no mention of 'finally' blocks (C++ doesn't have them).\n"
            "8. Add specific technical details or edge cases if applicable.\n"
            "9. Output ONLY the rewritten text, no explanations, no prefixes."
        )
        if provider in ("OpenAI", "AgentRouter"):
            return self._call_openai_compatible(api_key, provider, prompt, text, temperature=0.85)
        elif provider == "Gemini":
            return self._call_gemini(api_key, prompt, text, temperature=0.85)
        return None

    def review_text(self):
        text = self.text_input.toPlainText().strip()
        if not text:
            return

        provider = self.provider_combo.currentText()
        if provider == "Disabled (no AI)" or not self.api_key_input.text().strip():
            QMessageBox.information(self, "No AI", "Select an AI provider and enter an API key to use the review feature.")
            return

        api_key = self.api_key_input.text().strip()
        self.status_label.setText("Reviewing text with AI...")
        self.status_label.setStyleSheet(f"color: {COLORS['accent']}; font-size: {FONT_SIZE}px; background: transparent;")
        QApplication.processEvents()

        review = self.review_text_with_ai(text, api_key, provider)
        if review:
            QMessageBox.information(self, "AI Review Report", review)
            # Color status based on result
            if "RESULT: PASS" in review:
                self.status_label.setText("✓ AI says: Text looks good! Ready to write.")
                self.status_label.setStyleSheet(f"color: {COLORS['green']}; font-size: {FONT_SIZE}px; background: transparent;")
            elif "RESULT: FAIL" in review:
                self.status_label.setText("⚠ AI found issues — check the review report.")
                self.status_label.setStyleSheet(f"color: {COLORS['red']}; font-size: {FONT_SIZE}px; background: transparent;")
            else:
                self.status_label.setText("Review complete. Check the report.")
                self.status_label.setStyleSheet(f"color: {COLORS['text_dim']}; font-size: {FONT_SIZE}px; background: transparent;")
        else:
            self.status_label.setText("Review failed — check your API key.")
            self.status_label.setStyleSheet(f"color: {COLORS['red']}; font-size: {FONT_SIZE}px; background: transparent;")

    def review_text_with_ai(self, text, api_key, provider):
        prompt = (
            "You are a strict assignment reviewer. Analyze the following text and give honest feedback.\n\n"
            "Check for:\n"
            "1. Grammar mistakes, spelling errors, awkward phrasing\n"
            "2. Whether it actually makes sense or is gibberish\n"
            "3. If it looks AI-generated vs human-written\n"
            "4. Overall quality and readability\n\n"
            "Give your review in this format:\n"
            "ISSUES FOUND: [list specific problems or 'None']\n"
            "QUALITY RATING: [Good / Okay / Bad]\n"
            "LOOKS AI-GENERATED: [Yes / No / Somewhat]\n"
            "SUGGESTIONS: [brief suggestions if any]\n"
            "RESULT: [PASS / FAIL] — PASS if it's good enough to use as-is"
        )
        if provider in ("OpenAI", "AgentRouter"):
            result = self._call_openai_compatible(api_key, provider, prompt, text, temperature=0.3, max_tokens=2000)
            return result or "FAILED TO REVIEW"
        elif provider == "Gemini":
            result = self._call_gemini(api_key, prompt, text, temperature=0.3)
            return result or "FAILED TO REVIEW"
        return "NO AI PROVIDER SELECTED"

    # ── ── ── ── ── ── ── ──
    # QUESTION GENERATOR
    # ── ── ── ── ── ── ── ──

    def _add_question(self, text=""):
        self._question_counter += 1
        idx = self._question_counter
        frame = QWidget()
        frame.setStyleSheet("background: transparent;")
        row = QHBoxLayout(frame)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)

        label = QLabel(f"Q{idx}:")
        label.setStyleSheet(f"color: {COLORS['accent']}; font-size: 15px; font-weight: 700; background: transparent; min-width: 28px;")
        row.addWidget(label)

        inp = QTextEdit()
        inp.setPlaceholderText(f"Type question {idx} here...")
        inp.setFixedHeight(60)
        inp.setStyleSheet(f"""
            QTextEdit {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 8px;
                padding: 6px 10px; font-size: 14px;
            }}
            QTextEdit:focus {{ border-color: {COLORS['accent']}; }}
        """)
        if text:
            inp.setPlainText(text)
        inp.textChanged.connect(self._update_gen_button)
        row.addWidget(inp, 1)

        wl = QSpinBox()
        wl.setRange(50, 5000)
        wl.setValue(self.word_limit_spin.value())
        wl.setSingleStep(50)
        wl.setFixedHeight(30)
        wl.setFixedWidth(72)
        wl.setToolTip("Word limit for this question")
        wl.setStyleSheet(f"""
            QSpinBox {{
                background: {COLORS['input_bg']}; color: {COLORS['text']};
                border: 1px solid {COLORS['card_border']}; border-radius: 6px;
                padding: 2px 4px; font-size: 12px;
            }}
            QSpinBox:focus {{ border-color: {COLORS['accent']}; }}
        """)
        row.addWidget(wl)

        rm_btn = QPushButton("✕")
        rm_btn.setFixedSize(30, 30)
        rm_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        rm_btn.setStyleSheet(f"""
            QPushButton {{
                background: rgba(0,0,0,0.04); color: {COLORS['text_dim']};
                border: none; border-radius: 8px; font-size: 14px; font-weight: bold;
            }}
            QPushButton:hover {{ background: rgba(220,38,38,0.12); color: {COLORS['red']}; }}
        """)
        entry = {"frame": frame, "label": label, "input": inp, "btn": rm_btn, "word_limit": wl}
        rm_btn.clicked.connect(lambda: self._remove_question(entry))
        row.addWidget(rm_btn)

        # Insert before the stretch
        self.questions_container.insertWidget(self.questions_container.count() - 1, frame)
        self.question_entries.append(entry)
        self._update_gen_button()

    def _remove_question(self, entry):
        if len(self.question_entries) <= 1:
            return
        self.questions_container.removeWidget(entry["frame"])
        entry["frame"].deleteLater()
        self.question_entries.remove(entry)
        self._renumber_questions()
        self._update_gen_button()

    def _renumber_questions(self):
        for i, entry in enumerate(self.question_entries):
            entry["label"].setText(f"Q{i + 1}:")

    def _update_gen_button(self):
        has_any = any(e["input"].toPlainText().strip() for e in self.question_entries)
        self.gen_write_btn.setEnabled(has_any and not self._is_typing)

    def generate_from_questions(self):
        provider = self.provider_combo.currentText()
        if provider == "Disabled (no AI)" or not self.api_key_input.text().strip():
            QMessageBox.warning(self, "No AI", "Select Gemini/OpenAI and enter your API key first.")
            return

        questions_data = []
        for e in self.question_entries:
            q = e["input"].toPlainText().strip()
            if q:
                questions_data.append((q, e["word_limit"].value()))
        if not questions_data:
            return

        api_key = self.api_key_input.text().strip()

        self.status_label.setText(f"Generating {len(questions_data)} answers with {provider}...")
        self.status_label.setStyleSheet(f"color: {COLORS['accent']}; font-size: {FONT_SIZE}px; background: transparent;")
        QApplication.processEvents()

        combined_parts = []
        for i, (q, word_limit) in enumerate(questions_data):
            self.status_label.setText(f"Generating answer {i+1}/{len(questions_data)}...")
            self.status_label.setStyleSheet(f"color: {COLORS['accent']}; font-size: {FONT_SIZE}px; background: transparent;")
            QApplication.processEvents()

            # Vary structure by question index to avoid uniform pattern
            struct_variants = [
                "Start with a direct answer, then explain. Keep it tight.",
                "Explain with a real-world analogy first, then get into details.",
                "Open with a short example, then discuss the concept.",
                "Begin with why this matters, then explain how it works.",
                "Lead with a common mistake or misconception, then correct it.",
            ]
            struct_guide = struct_variants[i % len(struct_variants)]

            prompt = (
                f"You are a student writing an assignment answer. Write approximately {word_limit} words.\n\n"
                "CRITICAL RULES:\n"
                "- Write in full paragraphs, NO bullet points or numbered lists.\n"
                "- Sound like a real student who actually studied this topic.\n"
                "- Show real understanding: include specific technical details, edge cases, or trade-offs.\n"
                "- DO NOT use filler phrases like: 'if you ask me', 'i'd argue that', 'the thing is', "
                "'basically', 'really', 'actually', 'essentially', 'to sum up', 'in conclusion', 'you know'.\n"
                "- DO NOT explain the same concept multiple times in different words.\n"
                "- Vary the structure of each answer — not every answer needs intro-body-conclusion.\n"
                f"- Structure: {struct_guide}\n"
                "- Do NOT use AI marker words: delve, realm, landscape, testament, nuanced, multifaceted, "
                "foster, harness, transformative, paradigm, leverage, synergy, holistic, seamless, bespoke.\n"
                "- IMPORTANT: This is C++, so do NOT mention 'finally' blocks or Java/C# features.\n"
                "- Write concisely. Every sentence should add new information, not rephrase the previous one.\n"
                f"- Aim for {word_limit} words.\n"
                "- Output ONLY the answer text, no labels or prefixes."
            )

            answer = None
            if provider == "Gemini":
                answer = self._call_gemini(api_key, prompt, q, temperature=0.85)
            elif provider in ("OpenAI", "AgentRouter"):
                answer = self._call_openai_compatible(api_key, provider, prompt, q, temperature=0.85)

            if not answer:
                self.on_error(f"Failed to generate answer for Q{i+1}. Check API key.")
                return

            # Apply local humanizer
            if self.humanize_local_cb.isChecked():
                answer = humanize_text(answer)

            combined_parts.append(f"Q{i+1}: {q}\n\n{answer}")

        final_text = "\n\n---\n\n".join(combined_parts)

        # Type into Word
        speed = self.speed_combo.currentText()
        self.status_label.setText("Opening Word and typing answers...")
        self.status_label.setStyleSheet(f"color: {COLORS['green']}; font-size: {FONT_SIZE}px; background: transparent;")

        self._is_typing = True
        self.write_btn.setVisible(False)
        self.review_btn.setVisible(False)
        self.stop_btn.setVisible(True)
        self.gen_write_btn.setEnabled(False)

        self.worker_thread = threading.Thread(
            target=self.typer.type_text,
            args=(final_text, self.doc_path, speed, not bool(self.doc_path)),
            daemon=True
        )
        self.worker_thread.start()

    # ── ── ── ── ── ── ── ──
    # SIGNAL HANDLERS
    # ── ── ── ── ── ── ── ──

    def on_status(self, msg):
        self.status_label.setText(msg)

    def on_progress(self, pct):
        self.status_label.setText(f"Typing... {pct}%")

    def on_error(self, msg):
        self.status_label.setText(f"Error: {msg}")
        self.status_label.setStyleSheet(f"color: {COLORS['red']}; font-size: {FONT_SIZE}px; background: transparent;")
        self._is_typing = False
        self.stop_btn.setVisible(False)
        self.review_btn.setVisible(True)
        self.write_btn.setVisible(True)
        self.gen_write_btn.setEnabled(True)
        self.update_write_button()
        QMessageBox.warning(self, "Error", msg)

    def on_done(self):
        self._is_typing = False
        self.stop_btn.setVisible(False)
        self.review_btn.setVisible(True)
        self.write_btn.setVisible(True)
        self.gen_write_btn.setEnabled(True)
        self.status_label.setText("✓ Text written successfully! Word is open for review.")
        self.status_label.setStyleSheet(f"color: {COLORS['green']}; font-size: {FONT_SIZE}px; background: transparent;")
        self.update_write_button()

    def closeEvent(self, event):
        self.save_api_config()
        if self.typer:
            self.typer.stop()
        event.accept()


# ──────────────────────────────────────────────
# ENTRY POINT
# ──────────────────────────────────────────────

def main():
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    # Font
    font = QFont("Segoe UI", 10)
    app.setFont(font)

    window = HumanTyperWindow()

    # Enable acrylic / glass after window is shown
    window.show()
    window.raise_()
    QApplication.processEvents()

    hwnd = int(window.winId())
    glass_type = enable_mica(hwnd)
    set_window_corner(hwnd)

    sys.exit(app.exec())

if __name__ == "__main__":
    main()
