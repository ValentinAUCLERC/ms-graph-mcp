"""Images d'interface synthétiques pour les tests de captures (texte rendu par Pillow).

Mise en page d'un enregistrement Teams 1920×1080 relevée sur les captures réelles
(fixtures/) : écran partagé collé à gauche sous une bande noire, colonne des participants à
droite sur fond noir, bandeau du nom en bas à gauche.
"""

from __future__ import annotations

import io
import random

from PIL import Image, ImageDraw, ImageFont

FONT_PATHS = (
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",  # paquet fonts-dejavu-core (tiré par tesseract)
)

# Écran partagé dans une image Teams 1920×1080 (comme la capture réelle agrandie).
SCREEN = (0, 66, 1676, 1014)
SCREEN_SIZE = (SCREEN[2] - SCREEN[0], SCREEN[3] - SCREEN[1])
LABEL_SIZE = 24

# Libellés de l'écran « menu » : position du coin haut gauche du texte dans l'écran partagé.
MENU_LABELS = {
    "Planning": (90, 170),
    "Prestations en cours": (500, 170),
    "Mes indisponibilités": (910, 170),
    "Recherche de personnel": (1320, 170),
    "Mes salaires": (90, 420),
    "Mes notes de frais": (500, 420),
    "Offres d'emploi": (910, 420),
    "Synchro Google Agenda": (1320, 420),
    "Mes émargements": (90, 670),
    "Mes compteurs": (500, 670),
}
FORM_LABELS = {
    "Nouvelle indisponibilité": (90, 120),
    "Date de début": (90, 260),
    "Date de fin": (90, 360),
    "Motif": (90, 460),
    "Valider la demande": (90, 700),
    "Annuler": (500, 700),
}


def font(size: int = LABEL_SIZE) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for path in FONT_PATHS:
        try:
            return ImageFont.truetype(path, size)
        except OSError:
            continue
    return ImageFont.load_default(size=size)


def ui_screen(
    labels: dict[str, tuple[int, int]], size: tuple[int, int] = SCREEN_SIZE
) -> tuple[Image.Image, dict[str, tuple[int, int, int, int]]]:
    """Écran d'application clair : bandeau bleu, cartes blanches, un libellé par carte.

    Renvoie l'image et, par libellé, le rectangle exact du texte (pixels de l'écran)."""
    img = Image.new("RGB", size, (236, 238, 242))
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, size[0], 70), fill=(18, 98, 196))
    draw.text((size[0] // 2 - 70, 18), "EventSoft", font=font(30), fill="white")
    f = font()
    boxes = {}
    for text, (x, y) in labels.items():
        draw.rounded_rectangle(
            (x - 40, y - 34, x + 330, y + 60), 10, fill="white", outline=(214, 218, 226)
        )
        draw.text((x, y), text, font=f, fill=(33, 37, 41))
        boxes[text] = draw.textbbox((x, y), text, font=f)
    return img, boxes


def teams_frame(
    screen: Image.Image, layout: str = "right", bg: tuple[int, int, int] = (0, 0, 0)
) -> tuple[Image.Image, tuple[int, int, int, int]]:
    """Image d'enregistrement Teams 1920×1080 autour de ``screen`` ; renvoie (image, rectangle de l'écran)."""
    canvas = Image.new("RGB", (1920, 1080), bg)
    draw = ImageDraw.Draw(canvas)
    small = font(18)
    if layout == "right":
        rect = SCREEN
        canvas.paste(screen.resize(SCREEN_SIZE), rect[:2])
        for i, color in enumerate(((214, 160, 120), (120, 160, 214))):
            y = 380 + i * 220
            draw.rounded_rectangle((1716, y, 1876, y + 160), 12, fill=(70, 74, 82))
            draw.ellipse((1756, y + 20, 1836, y + 100), fill=color)
            draw.text((1730, y + 125), f"Participant {i + 1}", font=small, fill="white")
        draw.rounded_rectangle((8, 1042, 210, 1074), 4, fill=(64, 66, 96))
        draw.text((16, 1046), "Présentateur", font=small, fill="white")
    elif layout == "top":
        rect = (192, 200, 1728, 1064)
        canvas.paste(screen.resize((rect[2] - rect[0], rect[3] - rect[1])), rect[:2])
        for i in range(4):
            x = 600 + i * 190
            draw.rounded_rectangle((x, 12, x + 170, 172), 12, fill=(70, 74, 82))
            draw.ellipse((x + 45, 30, x + 125, 110), fill=(200, 150 + i * 20, 120))
            draw.text((x + 14, 140), f"Participant {i + 1}", font=small, fill="white")
    elif layout == "bars":  # écran seul, bandes noires (pas de galerie)
        rect = (120, 0, 1800, 1080)
        canvas.paste(screen.resize((rect[2] - rect[0], rect[3] - rect[1])), rect[:2])
    else:
        raise ValueError(layout)
    return canvas, rect


def rich_text_image(seed: int = 4) -> Image.Image:
    """Écran 1920×1080 chargé de texte (menu + tableau 22×6 + boutons) : mesure du temps de lecture."""
    rnd = random.Random(seed)
    words = (
        "Planning Prestations cours Recherche personnel livraison indisponibilités salaires notes frais "
        "Émargements compteurs Offres emploi fiche employé Synchro Agenda Déconnexion Facture Client "
        "Montant Statut Validée Brouillon Envoyer Annuler Enregistrer Paramètres Utilisateurs Export "
        "Locasyst Factsyst Comsyst Matériel Location Devis Commande Livraison Retour Stock Dépôt"
    ).split()
    img = Image.new("RGB", (1920, 1080), (245, 246, 248))
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, 1920, 56), fill=(16, 94, 190))
    draw.text((24, 14), "EventSoft — Gestion des prestations", font=font(26), fill="white")
    draw.rectangle((0, 56, 260, 1080), fill=(232, 236, 242))
    menu, cell = font(18), font(16)
    for i in range(18):
        draw.text((24, 80 + i * 48), " ".join(rnd.sample(words, 2)), font=menu, fill=(30, 30, 30))
    for r in range(22):
        y = 90 + r * 40
        draw.line(((290, y + 32), (1890, y + 32)), fill=(210, 210, 210))
        for c in range(6):
            draw.text(
                (300 + c * 265, y),
                " ".join(rnd.sample(words, rnd.choice((1, 2)))),
                font=cell,
                fill=(40, 40, 40),
            )
    for i, label in enumerate(("Enregistrer", "Annuler", "Exporter")):
        x = 1300 + i * 200
        draw.rounded_rectangle((x, 1000, x + 180, 1044), 8, fill=(16, 94, 190))
        draw.text((x + 90, 1022), label, font=menu, fill="white", anchor="mm")
    return img


def make_text_mp4(seconds: int = 4, fps: int = 5) -> bytes:
    """Vidéo 1920×1080 d'un enregistrement Teams : écran « menu » de 0 à 2 s, puis « formulaire »."""
    import av

    menu, _ = ui_screen(MENU_LABELS)
    form, _ = ui_screen(FORM_LABELS)
    frames = [teams_frame(menu)[0], teams_frame(form)[0]]
    buf = io.BytesIO()
    with av.open(buf, mode="w", format="mp4") as container:
        stream = container.add_stream("libx264", rate=fps)
        stream.width, stream.height = 1920, 1080
        stream.pix_fmt = "yuv420p"
        stream.options = {"g": str(fps), "preset": "ultrafast", "crf": "20"}
        for i in range(seconds * fps):
            frame = av.VideoFrame.from_image(frames[0 if i < 2 * fps else 1])
            for packet in stream.encode(frame):
                container.mux(packet)
        for packet in stream.encode():
            container.mux(packet)
    return buf.getvalue()


def red_pixels(img: Image.Image, box: tuple[int, int, int, int] | None = None) -> int:
    """Nombre de pixels franchement rouges (cadres) dans ``box``."""
    return sum(1 for r, g, b in pixels(img, box) if r > 170 and g < 90 and b < 90)


def pixels(
    img: Image.Image, box: tuple[int, int, int, int] | None = None
) -> list[tuple[int, int, int]]:
    raw = (img.convert("RGB").crop(box) if box else img.convert("RGB")).tobytes()
    return [(raw[i], raw[i + 1], raw[i + 2]) for i in range(0, len(raw), 3)]
