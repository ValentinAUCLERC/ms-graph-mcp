"""Tests de intrabot_captures (détourage Teams, lecture du texte, cadres), au build de l'image.

Le détourage est vérifié sur les deux captures réelles (fixtures/, visages et noms
pixellisés, agrandies en 1920×1080) et sur des images synthétiques ; la lecture du texte
appelle le vrai tesseract installé dans l'image.
"""

from __future__ import annotations

import sys
import time
import unittest
from pathlib import Path

from PIL import Image
from ui_fixtures import (
    FORM_LABELS,
    MENU_LABELS,
    SCREEN_SIZE,
    pixels,
    red_pixels,
    rich_text_image,
    teams_frame,
    ui_screen,
)

from ms_graph_mcp import intrabot_captures as cap

FIXTURES = Path(__file__).parent / "fixtures"


def near(rect, expected, tol=12) -> bool:
    return all(abs(a - b) <= tol for a, b in zip(rect, expected))


def word(text, left, top, width=60, height=20, line=(1, 1, 1), conf=95.0) -> cap.Word:
    return cap.Word(text, conf, left, top, width, height, line)


class DetectScreenTest(unittest.TestCase):
    def real(self, name: str) -> Image.Image:
        return (
            Image.open(FIXTURES / name)
            .convert("RGB")
            .resize((1920, 1080), Image.Resampling.LANCZOS)
        )

    def test_capture_reelle_eventsoft_galerie_a_droite(self):
        # 640×360 agrandie ×3 : écran partagé x 0-558, y 22-338 ; galerie à partir de x 568.
        rect = cap.detect_screen(self.real("teams-galerie-droite-640.jpg"))
        self.assertIsNotNone(rect)
        self.assertTrue(near(rect, (0, 66, 1676, 1014)), rect)
        self.assertLess(rect[2], 1700)  # colonne des participants retirée
        self.assertLess(rect[3], 1020)  # bandeau du nom retiré

    def test_capture_reelle_vignette_collee_a_l_ecran(self):
        # 480×270 agrandie ×4 : la vignette vidéo du haut touche l'écran partagé (pas de
        # bande noire sur toute la hauteur) ; galerie retirée quand même.
        rect = cap.detect_screen(self.real("teams-galerie-droite-480.jpg"))
        self.assertIsNotNone(rect)
        self.assertTrue(near(rect, (0, 66, 1678, 1013)), rect)

    def test_synthetique_galerie_a_droite(self):
        screen, _ = ui_screen(MENU_LABELS)
        frame, rect = teams_frame(screen, "right")
        self.assertTrue(near(cap.detect_screen(frame), rect, 4), (cap.detect_screen(frame), rect))

    def test_synthetique_galerie_en_haut_fond_gris(self):
        screen, _ = ui_screen(FORM_LABELS)
        frame, rect = teams_frame(screen, "top", bg=(32, 32, 34))
        self.assertTrue(near(cap.detect_screen(frame), rect, 4), (cap.detect_screen(frame), rect))

    def test_video_plein_ecran_non_rognee(self):
        screen, _ = ui_screen(MENU_LABELS, size=(1920, 1080))
        self.assertIsNone(cap.detect_screen(screen))

    def test_ecran_partage_sombre_non_rogne(self):
        # Application en thème sombre : trop proche du fond Teams pour couper sans risque.
        dark = Image.new("RGB", SCREEN_SIZE, (8, 8, 10))
        frame, _ = teams_frame(dark, "right")
        self.assertIsNone(cap.detect_screen(frame))

    def test_image_noire_non_rognee(self):
        self.assertIsNone(cap.detect_screen(Image.new("RGB", (1920, 1080), (0, 0, 0))))

    def test_ecran_seul_avec_bandes_noires(self):
        # Pas de galerie : seules les bandes noires (100 % de fond) sont retirées.
        screen, _ = ui_screen(MENU_LABELS)
        frame, rect = teams_frame(screen, "bars")
        self.assertTrue(near(cap.detect_screen(frame), rect, 4))

    def test_rapide(self):
        frame = self.real("teams-galerie-droite-640.jpg")
        started = time.monotonic()
        cap.detect_screen(frame)
        self.assertLess(time.monotonic() - started, 1.0)


class FindTextTest(unittest.TestCase):
    """Correspondance tolérante, sur des mots fabriqués (sans tesseract)."""

    def test_casse_et_accents(self):
        words = [word("Mes", 100, 50, 40), word("indisponibilités", 145, 50, 170)]
        match, count, _ = cap.find_text(words, "MES INDISPONIBILITES")
        self.assertEqual(match.box, (100, 50, 315, 70))
        self.assertEqual(count, 1)

    def test_coquille_de_lecture_toleree(self):
        words = [
            word("Prestatlons", 10, 10, 110),
            word("en", 125, 10, 20),
            word("cours,", 150, 10, 50),
        ]
        match, _, _ = cap.find_text(words, "Prestations en cours")
        self.assertIsNotNone(match)
        self.assertEqual(match.box, (10, 10, 200, 30))

    def test_mots_consecutifs_d_une_meme_ligne_seulement(self):
        words = [
            word("Prestations", 10, 10, 110, line=(1, 1, 1)),
            word("en", 10, 60, 20, line=(2, 1, 1)),
            word("cours", 40, 60, 50, line=(2, 1, 1)),
        ]
        match, _, near_texts = cap.find_text(words, "Prestations en cours")
        self.assertIsNone(match)
        self.assertIn("Prestations", near_texts)

    def test_partie_d_une_ligne(self):
        words = [
            word(w, 10 + i * 100, 10, 90)
            for i, w in enumerate("Accueil Mes salaires Déconnexion".split())
        ]
        match, _, _ = cap.find_text(words, "mes salaires")
        self.assertEqual(match.box, (110, 10, 300, 30))
        self.assertEqual(match.text, "Mes salaires")

    def test_introuvable_avec_textes_proches(self):
        words = [word("Plan", 10, 10), word("des", 75, 10), word("prestas", 140, 10)]
        match, count, near_texts = cap.find_text(words, "Planning")
        self.assertIsNone(match)
        self.assertEqual(count, 0)
        self.assertTrue(near_texts)
        self.assertIsNone(cap.find_text(words, "Supprimer le compte")[0])

    def test_texte_court_egalite_stricte(self):
        self.assertIsNotNone(cap.find_text([word("Ok", 5, 5)], "OK")[0])
        self.assertIsNone(cap.find_text([word("OX", 5, 5)], "OK")[0])

    def test_plusieurs_occurrences(self):
        words = [
            word("Planning", 500, 400, line=(2, 1, 1)),
            word("Planning", 20, 20, line=(1, 1, 1)),
        ]
        match, count, _ = cap.find_text(words, "Planning")
        self.assertEqual(count, 2)
        self.assertEqual(match.box[:2], (20, 20))  # le plus haut à gauche
        # Dans le recadrage demandé, l'occurrence de la zone passe devant.
        match, _, _ = cap.find_text(words, "Planning", within=(400, 300, 900, 600))
        self.assertEqual(match.box[:2], (500, 400))


class OcrTextTest(unittest.TestCase):
    def test_ordre_doublons_bruit_et_limite(self):
        words = [
            word("Bas", 10, 300, line=(3, 1, 1)),
            word("Droite", 400, 12, line=(2, 1, 1)),
            word("Gauche", 10, 10, line=(1, 1, 1)),
            word("gauche", 10, 200, line=(4, 1, 1)),  # doublon (casse)
            word("~", 10, 250, line=(5, 1, 1)),  # bruit
            word("Flou", 10, 280, line=(6, 1, 1), conf=20.0),  # confiance trop basse
        ]
        self.assertEqual(cap.ocr_text(words), "Gauche | Droite | Bas")
        many = [word(f"Libellé numéro {i}", 10, 30 * i, line=(i, 1, 1)) for i in range(200)]
        text = cap.ocr_text(many)
        self.assertLessEqual(len(text), cap.OCR_TEXT_LIMIT + 4)
        self.assertTrue(text.endswith("…"))


class OcrAndHighlightTest(unittest.TestCase):
    """Vrai tesseract sur du texte rendu par Pillow (installé par le Dockerfile : pas de saut)."""

    @classmethod
    def setUpClass(cls):
        cls.screen, cls.boxes = ui_screen(MENU_LABELS)
        cls.words = cap.ocr_words(cls.screen)

    def test_tesseract_installe_avec_le_francais(self):
        self.assertTrue(cap.tesseract_available())
        langs = cap.subprocess.run(
            ["tesseract", "--list-langs"], capture_output=True, text=True
        ).stdout.split()
        self.assertIn("fra", langs)
        self.assertIn("eng", langs)

    def test_libelles_lus(self):
        text = cap.ocr_text(self.words)
        for label in ("Planning", "Prestations en cours", "Mes salaires"):
            self.assertIn(label, text)
        match, _, _ = cap.find_text(self.words, "Mes indisponibilités")
        self.assertIsNotNone(match, text)
        expected = self.boxes["Mes indisponibilités"]
        self.assertTrue(near(match.box, expected, 6), (match.box, expected))

    def test_cadre_rouge_autour_du_texte(self):
        match, _, _ = cap.find_text(self.words, "Mes indisponibilités")
        out = cap.draw_highlights(self.screen, [(1, match.box)])
        x0, y0, x1, y1 = self.boxes["Mes indisponibilités"]  # texte tel que dessiné par Pillow
        rect = cap.highlight_box((x0, y0, x1, y1), out.size, 1.0)
        width, cy, cx = cap.HIGHLIGHT_WIDTH, (y0 + y1) // 2, (x0 + x1) // 2
        # Traits gauche, droit et haut du cadre, à ±6 px de leur place attendue.
        self.assertGreater(red_pixels(out, (rect[0] - 6, cy - 2, rect[0] + width + 6, cy + 2)), 4)
        self.assertGreater(red_pixels(out, (rect[2] - width - 6, cy - 2, rect[2] + 6, cy + 2)), 4)
        self.assertGreater(red_pixels(out, (cx - 2, rect[1] - 6, cx + 2, rect[1] + width + 6)), 4)
        # Le texte lui-même n'est pas recouvert, et rien de rouge ailleurs.
        self.assertEqual(red_pixels(out, (x0, y0, x1, y1)), 0)
        far = self.boxes["Planning"]
        self.assertEqual(red_pixels(out, (far[0] - 20, far[1] - 20, far[2] + 20, far[3] + 20)), 0)
        self.assertEqual(red_pixels(self.screen), 0)

    def test_deux_cadres_numerotes(self):
        boxes = [
            (i, cap.find_text(self.words, t)[0].box)
            for i, t in enumerate(("Planning", "Mes salaires"), 1)
        ]
        out = cap.draw_highlights(self.screen, boxes)
        r = cap.BADGE_RADIUS
        for _, box in boxes:
            cx, cy = cap.badge_center(cap.highlight_box(box, out.size, 1.0), out.size, r)
            badge = (cx - r, cy - r, cx + r, cy + r)
            self.assertGreater(red_pixels(out, badge), 100)  # pastille pleine
            whites = sum(1 for p in pixels(out, badge) if min(p) > 230)
            self.assertGreater(whites, 10)  # chiffre (et liseré) blancs
            self.assertFalse(cap._overlap(badge, box))  # à côté du texte, pas dessus
        single = cap.draw_highlights(self.screen, boxes[:1])
        cx, cy = cap.badge_center(cap.highlight_box(boxes[0][1], single.size, 1.0), single.size, r)
        self.assertLess(red_pixels(single, (cx - r // 2, cy - r // 2, cx + r // 2, cy + r // 2)), 5)

    def test_temps_de_lecture_1920x1080_riche_en_texte(self):
        img = rich_text_image()
        started = time.monotonic()
        words = cap.ocr_words(img)
        elapsed = time.monotonic() - started
        print(
            f"\n[mesure] OCR 1920×1080 riche en texte : {elapsed:.2f} s, {len(words)} mots",
            file=sys.stderr,
        )
        self.assertGreater(len(words), 150)
        self.assertLess(elapsed, 10)

    def test_texte_clair_sur_fond_fonce_en_lecture_inversee(self):
        img = Image.new("RGB", (900, 200), (18, 98, 196))
        from PIL import ImageDraw
        from ui_fixtures import font

        ImageDraw.Draw(img).text((60, 80), "Valider la demande", font=font(), fill="white")
        inverted = cap.ocr_words(img, invert=True)
        self.assertIsNotNone(cap.find_text(inverted, "Valider la demande")[0])

    def test_tesseract_absent(self):
        saved = cap.shutil.which
        cap.shutil.which = lambda name: None
        try:
            with self.assertRaises(cap.OcrError):
                cap.ocr_words(self.screen)
        finally:
            cap.shutil.which = saved


class CropBoxTest(unittest.TestCase):
    def test_milliemes(self):
        self.assertEqual(cap.crop_box((1676, 948), [0, 0, 500, 500]), (0, 0, 838, 474))
        self.assertEqual(cap.crop_box((1000, 1000), [250, 100, 750, 900]), (250, 100, 750, 900))


if __name__ == "__main__":
    unittest.main()
