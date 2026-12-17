"""Mise en valeur des captures d'un enregistrement : détourage, lecture du texte, cadres.

Copié dans le package ``ms_graph_mcp`` au build (voir ``patch-meetings-tools.py``) et
utilisé par ``intrabot_recordings.meetings_get_recording`` (modes ``preview`` et
``frames``). Fonctions pures sur des images Pillow, sans appel réseau :

- ``detect_screen`` : rectangle de l'écran partagé dans une image d'enregistrement Teams
  (retire la colonne des participants, le bandeau du bas et les bandes du fond sombre).
  Heuristique déterministe ; ``None`` dès que la mise en page n'est pas reconnue avec
  certitude (vidéo plein écran, écran partagé sombre…) : on ne rogne alors rien.
- ``ocr_words`` / ``ocr_text`` : texte lu par tesseract (fra+eng, sortie TSV), appelé en
  sous-processus (paquets Debian tesseract-ocr*, voir le Dockerfile).
- ``find_text`` : position d'un texte demandé parmi les mots lus (casse, accents, mots
  consécutifs d'une même ligne, ressemblance difflib ≥ 0,8).
- ``draw_highlights`` : cadres rouges arrondis, numérotés s'il y en a plusieurs.
"""

from __future__ import annotations

import difflib
import io
import os
import re
import shutil
import subprocess
import unicodedata
from collections import Counter
from dataclasses import dataclass

from PIL import Image, ImageChops, ImageDraw, ImageFont

# ── Détourage de l'interface Teams ───────────────────────────────────────────

# Fond de l'interface Teams autour de l'écran partagé : noir ou gris très sombre.
BG_MAX_CHANNEL = 72
# Étroit : un panneau gris foncé d'une application partagée (#1e1e1e) n'est pas du fond noir.
BG_TOLERANCE = 18
# Part minimale du pourtour de l'image dans la couleur du fond.
BG_MIN_BORDER_SHARE = 0.3
# Colonne ou ligne « vide » (sépare l'écran partagé de la galerie, du bandeau).
GUTTER_SHARE = 0.95
GUTTER_MIN = 0.004  # épaisseur minimale, en part de la dimension (8 px sur 1920)
GUTTER_BANDS = 8
GUTTER_PURE_BANDS = 5
GUTTER_PURE_SHARE = 0.9
# Garde-fous : un écran partagé occupe l'essentiel de l'image et n'est pas sombre ; ce
# qu'on retire est surtout du fond.
SCREEN_MIN_SIDE = 0.5
SCREEN_MAX_AREA = 0.97
SCREEN_MAX_BG = 0.4
REMOVED_MIN_BG = 0.6


def _background(img: Image.Image) -> tuple[int, int, int] | None:
    """Couleur dominante du pourtour si elle est sombre (fond Teams), sinon None."""
    w, h = img.size
    strips = [
        img.crop((0, 0, w, 2)),
        img.crop((0, h - 2, w, h)),
        img.crop((0, 0, 2, h)),
        img.crop((w - 2, 0, w, h)),
    ]
    pixels = [
        tuple(raw[i : i + 3])
        for s in strips
        for raw in (s.tobytes(),)
        for i in range(0, len(raw), 3)
    ]
    bins = Counter((r // 16, g // 16, b // 16) for r, g, b in pixels)
    (key, count) = bins.most_common(1)[0]
    if count / len(pixels) < BG_MIN_BORDER_SHARE:
        return None
    members = [p for p in pixels if (p[0] // 16, p[1] // 16, p[2] // 16) == key]
    color = tuple(round(sum(c[i] for c in members) / len(members)) for i in range(3))
    return color if max(color) <= BG_MAX_CHANNEL else None  # type: ignore[return-value]


def _bg_mask(img: Image.Image, color: tuple[int, int, int]) -> Image.Image:
    """Masque L : 255 là où le pixel a la couleur du fond (à BG_TOLERANCE près)."""
    diff = ImageChops.difference(img, Image.new("RGB", img.size, color))
    r, g, b = diff.split()
    spread = ImageChops.lighter(ImageChops.lighter(r, g), b)
    return spread.point(lambda v: 255 if v <= BG_TOLERANCE else 0)


def _profile(mask: Image.Image, box: tuple[int, int, int, int], axis: int) -> list[float]:
    """Part de fond par colonne (axis=0) ou par ligne (axis=1) dans ``box`` (moyennes en C)."""
    sub = mask.crop(box)
    w, h = sub.size
    line = sub.resize((w, 1) if axis == 0 else (1, h), Image.Resampling.BOX)
    return [v / 255 for v in line.tobytes()]


def _empty_profile(mask: Image.Image, box: tuple[int, int, int, int], axis: int) -> list[float]:
    """Comme ``_profile``, mais une colonne (ligne) vide sur presque toute sa longueur compte
    comme vide : la vignette d'un participant peut toucher l'écran partagé sur une partie de
    sa hauteur (vu sur un enregistrement réel). On coupe ``box`` en GUTTER_BANDS bandes ; une
    colonne presque vide (≥ GUTTER_PURE_SHARE de fond) dans au moins GUTTER_PURE_BANDS d'entre
    elles vaut 1.
    Une colonne d'un écran partagé croise du texte dans presque toutes les bandes."""
    fracs = _profile(mask, box, axis)
    x0, y0, x1, y1 = box
    span = (y1 - y0) if axis == 0 else (x1 - x0)
    if span < GUTTER_BANDS * 4:
        return fracs
    pure = [0] * len(fracs)
    for k in range(GUTTER_BANDS):
        a = (y0 if axis == 0 else x0) + span * k // GUTTER_BANDS
        b = (y0 if axis == 0 else x0) + span * (k + 1) // GUTTER_BANDS
        band = (x0, a, x1, b) if axis == 0 else (a, y0, b, y1)
        for i, f in enumerate(_profile(mask, band, axis)):
            if f >= GUTTER_PURE_SHARE:
                pure[i] += 1
    return [1.0 if p >= GUTTER_PURE_BANDS else f for f, p in zip(fracs, pure)]


def _main_block(fracs: list[float], min_gutter: int) -> tuple[int, int] | None:
    """Plus gros bloc de contenu entre deux bandes vides (≥ min_gutter) : [début, fin)."""
    blocks: list[tuple[int, int]] = []
    start, i, n = 0, 0, len(fracs)
    while i < n:
        if fracs[i] >= GUTTER_SHARE:
            j = i
            while j < n and fracs[j] >= GUTTER_SHARE:
                j += 1
            if j - i >= min_gutter or i == 0 or j == n:
                if i > start:
                    blocks.append((start, i))
                start = j
            i = j
        else:
            i += 1
    if start < n:
        blocks.append((start, n))
    best, best_mass = None, 0.0
    for a, b in blocks:
        while a < b and fracs[a] >= GUTTER_SHARE:
            a += 1
        while b > a and fracs[b - 1] >= GUTTER_SHARE:
            b -= 1
        mass = sum(1 - f for f in fracs[a:b])
        if b > a and mass > best_mass:
            best, best_mass = (a, b), mass
    return best


def _bg_share(mask: Image.Image, box: tuple[int, int, int, int]) -> float:
    if box[2] <= box[0] or box[3] <= box[1]:
        return 1.0
    return mask.crop(box).resize((1, 1), Image.Resampling.BOX).getpixel((0, 0)) / 255


def detect_screen(img: Image.Image) -> tuple[int, int, int, int] | None:
    """Rectangle (x0, y0, x1, y1) de l'écran partagé, ou None si rien de sûr à retirer.

    Fond sombre dominant sur le pourtour, puis projections alternées colonnes / lignes :
    à chaque passe, on garde le plus gros bloc de contenu entre deux bandes vides (la
    galerie des participants et le bandeau du bas en sont séparés par du fond). Refusé si
    le rectangle est petit, sombre lui-même, ou si ce qu'on retirerait n'est pas surtout
    du fond, ou si un bord retiré ne longe pas une bande vide."""
    img = img.convert("RGB")
    w, h = img.size
    color = _background(img)
    if color is None:
        return None
    mask = _bg_mask(img, color)
    x0, y0, x1, y1 = 0, 0, w, h
    gap_x, gap_y = max(2, round(w * GUTTER_MIN)), max(2, round(h * GUTTER_MIN))
    for _ in range(4):
        cols = _main_block(_empty_profile(mask, (x0, y0, x1, y1), 0), gap_x)
        if cols is None:
            return None
        nx0, nx1 = x0 + cols[0], x0 + cols[1]
        rows = _main_block(_empty_profile(mask, (nx0, y0, nx1, y1), 1), gap_y)
        if rows is None:
            return None
        ny0, ny1 = y0 + rows[0], y0 + rows[1]
        if (nx0, ny0, nx1, ny1) == (x0, y0, x1, y1):
            break
        x0, y0, x1, y1 = nx0, ny0, nx1, ny1
    rw, rh = x1 - x0, y1 - y0
    if rw < w * SCREEN_MIN_SIDE or rh < h * SCREEN_MIN_SIDE or rw * rh > w * h * SCREEN_MAX_AREA:
        return None
    if _bg_share(mask, (x0, y0, x1, y1)) > SCREEN_MAX_BG:
        return None
    removed = w * h - rw * rh
    total_bg = _bg_share(mask, (0, 0, w, h)) * w * h
    inside_bg = _bg_share(mask, (x0, y0, x1, y1)) * rw * rh
    if (total_bg - inside_bg) / removed < REMOVED_MIN_BG:
        return None
    # Chaque bord retiré longe une bande de fond (pas une coupure au milieu du contenu). On
    # saute les 2 px du bord lui-même (lissage de la vidéo).
    bands = []
    if x0 > 2:
        bands.append(((max(0, x0 - 2 - gap_x), y0, x0 - 2, y1), 0))
    if x1 < w - 2:
        bands.append(((x1 + 2, y0, min(w, x1 + 2 + gap_x), y1), 0))
    if y0 > 2:
        bands.append(((x0, max(0, y0 - 2 - gap_y), x1, y0 - 2), 1))
    if y1 < h - 2:
        bands.append(((x0, y1 + 2, x1, min(h, y1 + 2 + gap_y)), 1))
    for band, axis in bands:
        values = _empty_profile(mask, band, axis)
        if sum(values) / len(values) < GUTTER_SHARE - 0.03:
            return None
    return (x0, y0, x1, y1)


# ── Lecture du texte (tesseract) ─────────────────────────────────────────────

OCR_LANGS = "fra+eng"
# 11 = texte épars : libellés d'interface isolés (boutons, menus) lus ligne par ligne ;
# le mode 3 fusionne les colonnes d'un écran en lignes sans suite.
OCR_PSM = "11"
OCR_TEXT_MIN_CONF = 55.0
OCR_TEXT_LIMIT = 600


class OcrError(RuntimeError):
    """tesseract absent, en échec ou trop lent."""


@dataclass(frozen=True)
class Word:
    text: str
    conf: float
    left: int
    top: int
    width: int
    height: int
    line: tuple[int, int, int]  # (bloc, paragraphe, ligne) de tesseract

    @property
    def box(self) -> tuple[int, int, int, int]:
        return (self.left, self.top, self.left + self.width, self.top + self.height)


def tesseract_available() -> bool:
    return shutil.which("tesseract") is not None


def ocr_words(img: Image.Image, timeout: float = 20.0, *, invert: bool = False) -> list[Word]:
    """Mots lus par tesseract (sortie TSV), coordonnées en pixels de ``img``."""
    exe = shutil.which("tesseract")
    if not exe:
        raise OcrError("tesseract absent de l'image")
    gray = img.convert("L")
    if invert:  # texte clair sur fond foncé (boutons pleins, bandeaux)
        gray = gray.point(lambda v: 255 - v)
    buf = io.BytesIO()
    gray.save(buf, "PPM")
    # Un fil par processus : plus rapide que l'OpenMP de tesseract, et plusieurs images
    # sont lues en parallèle (mesuré : 0,85 s contre 1,4 s pour une image 1920×1080).
    env = {**os.environ, "OMP_THREAD_LIMIT": "1"}
    try:
        proc = subprocess.run(
            [exe, "stdin", "stdout", "-l", OCR_LANGS, "--psm", OCR_PSM, "--oem", "1", "tsv"],
            input=buf.getvalue(),
            capture_output=True,
            timeout=max(0.5, timeout),
            env=env,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise OcrError("temps dépassé") from exc
    if proc.returncode != 0:
        raise OcrError(
            proc.stderr.decode("utf-8", "replace").strip()[-160:] or f"code {proc.returncode}"
        )
    words: list[Word] = []
    for row in proc.stdout.decode("utf-8", "replace").splitlines()[1:]:
        cols = row.split("\t")
        if len(cols) < 12 or cols[0] != "5" or not cols[11].strip():
            continue
        try:
            words.append(
                Word(
                    cols[11].strip(),
                    float(cols[10]),
                    int(cols[6]),
                    int(cols[7]),
                    int(cols[8]),
                    int(cols[9]),
                    (int(cols[2]), int(cols[3]), int(cols[4])),
                )
            )
        except ValueError:
            continue
    return words


def fold(text: str) -> str:
    """Minuscules sans accents, ponctuation → espace : « Mes indisponibilités » → « mes indisponibilites »."""
    folded = "".join(
        c for c in unicodedata.normalize("NFKD", text.casefold()) if not unicodedata.combining(c)
    )
    return " ".join(re.split(r"[^0-9a-z]+", folded)).strip()


def _lines(words: list[Word]) -> list[list[Word]]:
    """Mots groupés par ligne tesseract, lignes dans l'ordre de lecture (haut → bas, gauche → droite)."""
    by_line: dict[tuple[int, int, int], list[Word]] = {}
    for word in words:
        by_line.setdefault(word.line, []).append(word)
    lines = [sorted(ws, key=lambda w: w.left) for ws in by_line.values()]
    lines.sort(key=lambda ws: min(w.top for w in ws))
    rows: list[list[list[Word]]] = []
    for line in lines:
        top = min(w.top for w in line)
        height = max(w.height for w in line)
        if rows:
            ref = rows[-1][0]
            ref_top, ref_h = min(w.top for w in ref), max(w.height for w in ref)
            if abs(top - ref_top) <= 0.6 * max(height, ref_h):
                rows[-1].append(line)
                continue
        rows.append([line])
    return [line for row in rows for line in sorted(row, key=lambda ws: ws[0].left)]


def ocr_text(words: list[Word], limit: int = OCR_TEXT_LIMIT) -> str:
    """Lignes lues, dans l'ordre, sans doublons ni bruit, jointes par « | » (≤ limit caractères)."""
    seen: set[str] = set()
    parts: list[str] = []
    size = 0
    for line in _lines(words):
        kept = [w for w in line if w.conf >= OCR_TEXT_MIN_CONF]
        text = " ".join(w.text for w in kept)
        key = fold(text)
        alnum = sum(c.isalnum() for c in key)
        # « OK » lu avec assurance passe ; « Co] » (une icône lue comme du texte) non.
        if alnum < 2 or (alnum < 3 and min((w.conf for w in kept), default=0) < 85) or key in seen:
            continue
        seen.add(key)
        extra = len(text) + (3 if parts else 0)
        if size + extra > limit:
            parts.append("…")
            break
        parts.append(text)
        size += extra
    return " | ".join(parts)


# ── Recherche d'un texte ─────────────────────────────────────────────────────

MATCH_MIN_RATIO = 0.8


@dataclass(frozen=True)
class Match:
    text: str  # texte lu à cet endroit
    box: tuple[int, int, int, int]
    score: float


def _ratio(a: str, b: str) -> float:
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()


def _candidates(words: list[Word], target: str) -> list[Match]:
    want = fold(target)
    want_tight = want.replace(" ", "")
    if not want_tight:
        return []
    k = len(want.split())
    out: list[Match] = []
    for line in _lines(words):
        norms = [fold(w.text) for w in line]
        keep = [(w, n) for w, n in zip(line, norms) if n]
        for i in range(len(keep)):
            for n in range(max(1, k - 2), k + 3):
                if i + n > len(keep):
                    break
                part = keep[i : i + n]
                got = " ".join(p[1] for p in part)
                got_tight = got.replace(" ", "")
                if len(want_tight) <= 3:  # « OK », « + » : égalité stricte
                    score = 1.0 if got_tight == want_tight else 0.0
                else:
                    score = max(_ratio(want, got), _ratio(want_tight, got_tight))
                boxes = [p[0].box for p in part]
                box = (
                    min(b[0] for b in boxes),
                    min(b[1] for b in boxes),
                    max(b[2] for b in boxes),
                    max(b[3] for b in boxes),
                )
                out.append(Match(" ".join(p[0].text for p in part), box, score))
    return out


def _overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def _inside(box: tuple[int, int, int, int], area: tuple[int, int, int, int]) -> bool:
    cx, cy = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
    return area[0] <= cx <= area[2] and area[1] <= cy <= area[3]


def find_text(
    words: list[Word],
    target: str,
    within: tuple[int, int, int, int] | None = None,
) -> tuple[Match | None, int, list[str]]:
    """(meilleure occurrence, nombre d'occurrences, textes proches si introuvable).

    Occurrence = mots consécutifs d'une même ligne dont le texte replié ressemble au texte
    demandé (difflib ≥ MATCH_MIN_RATIO). Avec ``within`` (recadrage), une occurrence dans
    la zone passe avant les autres ; à score égal, la première dans l'ordre de lecture."""
    cands = _candidates(words, target)
    good = sorted((c for c in cands if c.score >= MATCH_MIN_RATIO), key=lambda c: -c.score)
    picked: list[Match] = []
    for cand in good:
        if not any(_overlap(cand.box, p.box) for p in picked):
            picked.append(cand)
    if picked:
        top = picked[0].score
        best_pool = [p for p in picked if top - p.score < 0.03]
        if within:
            inside = [p for p in picked if _inside(p.box, within)]
            if inside:
                top = inside[0].score
                best_pool = [p for p in inside if top - p.score < 0.03]
        best = min(best_pool, key=lambda p: (p.box[1] // 20, p.box[0]))
        return best, len(picked), []
    near: list[str] = []
    for cand in sorted(cands, key=lambda c: -c.score):
        if cand.score < 0.5 or len(near) >= 3:
            break
        folded = fold(cand.text)
        if not any(
            folded in fold(n) or fold(n) in folded for n in near
        ):  # pas « la demande » après « Valider la demande »
            near.append(cand.text)
    return None, 0, near


# ── Cadres ───────────────────────────────────────────────────────────────────

HIGHLIGHT_COLOR = (229, 24, 36)
# À 1080 lignes de hauteur de vidéo ; proportionnel au-delà / en deçà.
HIGHLIGHT_WIDTH = 4
HIGHLIGHT_MARGIN = 8
BADGE_RADIUS = 15


def _font(size: int) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    try:
        return ImageFont.load_default(size=size)  # Pillow ≥ 10.1 avec FreeType
    except (TypeError, OSError):
        return ImageFont.load_default()


def highlight_box(
    box: tuple[int, int, int, int], size: tuple[int, int], scale: float
) -> tuple[int, int, int, int]:
    """Cadre autour d'un texte (marge comprise, au moins 40 % de la hauteur du texte), borné à l'image."""
    margin = max(3, round(HIGHLIGHT_MARGIN * scale), round(0.4 * (box[3] - box[1])))
    w, h = size
    return (
        max(0, box[0] - margin),
        max(0, box[1] - margin),
        min(w - 1, box[2] + margin),
        min(h - 1, box[3] + margin),
    )


def badge_center(rect: tuple[int, int, int, int], size: tuple[int, int], r: int) -> tuple[int, int]:
    """Centre de la pastille : à gauche du cadre, sinon au-dessus, sinon à droite (jamais sur le texte)."""
    w, h = size
    gap = max(2, r // 4)
    middle = (rect[1] + rect[3]) // 2
    for cx, cy in (
        (rect[0] - gap - r, middle),
        (rect[0] + r, rect[1] - gap - r),
        (rect[2] + gap + r, middle),
        (rect[0] + r, rect[3] + gap + r),
    ):
        if r <= cx < w - r and r <= cy < h - r:
            return cx, cy
    return min(max(rect[0], r), w - r - 1), min(max(rect[1], r), h - r - 1)


def draw_highlights(
    img: Image.Image,
    boxes: list[tuple[int, tuple[int, int, int, int]]],
    scale: float = 1.0,
    numbered: bool | None = None,
) -> Image.Image:
    """Dessine un cadre rouge arrondi par texte ; pastille numérotée s'il y en a plusieurs.

    ``boxes`` : [(numéro, rectangle du texte)] en pixels de ``img``. ``scale`` = hauteur de
    la vidéo / 1080 (épaisseur ~4 px et marge ~8 px en 1080p). ``numbered`` : pastilles
    (par défaut s'il y a plus d'un cadre), posées à côté du cadre."""
    out = img.convert("RGB").copy()
    draw = ImageDraw.Draw(out)
    width = max(2, round(HIGHLIGHT_WIDTH * scale))
    frames = [(num, highlight_box(box, out.size, scale)) for num, box in boxes]
    for _, rect in frames:
        radius = min(round(10 * scale), (rect[2] - rect[0]) // 2, (rect[3] - rect[1]) // 2)
        draw.rounded_rectangle(rect, radius=max(0, radius), outline=HIGHLIGHT_COLOR, width=width)
    if numbered if numbered is not None else len(frames) > 1:
        r = max(8, round(BADGE_RADIUS * scale))
        font = _font(max(10, round(20 * scale)))
        for num, rect in frames:
            cx, cy = badge_center(rect, out.size, r)
            draw.ellipse(
                (cx - r, cy - r, cx + r, cy + r),
                fill=HIGHLIGHT_COLOR,
                outline=(255, 255, 255),
                width=max(1, width // 2),
            )
            try:
                draw.text((cx, cy), str(num), fill=(255, 255, 255), font=font, anchor="mm")
            except ValueError:  # police bitmap sans ancrage
                draw.text((cx - r // 2, cy - r // 2), str(num), fill=(255, 255, 255), font=font)
    return out


def crop_box(size: tuple[int, int], crop: list[int] | tuple[int, ...]) -> tuple[int, int, int, int]:
    """[x0, y0, x1, y1] en millièmes de l'image → pixels."""
    w, h = size
    return (
        round(w * crop[0] / 1000),
        round(h * crop[1] / 1000),
        round(w * crop[2] / 1000),
        round(h * crop[3] / 1000),
    )
