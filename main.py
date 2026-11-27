#!/usr/bin/env python3
"""NitroType FR — Jeu de course de dactylographie en français."""

import pygame
import sys
import random
import time
import math
import os

try:
    from openpyxl import load_workbook
    XLSX_OK = True
except ImportError:
    XLSX_OK = False

pygame.init()

# ─────────────────────────────────────────────
#  Écran
# ─────────────────────────────────────────────
SW, SH = 1200, 700
screen = pygame.display.set_mode((SW, SH))
pygame.display.set_caption("NitroType FR")
clock = pygame.time.Clock()
FPS = 60

# ─────────────────────────────────────────────
#  Couleurs
# ─────────────────────────────────────────────
BG         = (10,  18,  40)
SKY_T      = ( 8,  22,  70)
SKY_B      = (22,  52, 110)
HORIZON_C  = (40,  80, 150)
ROAD_C     = (46,  48,  58)
ASPHALT    = (52,  54,  64)
ROAD_LINE  = (195, 180,  85)
GRASS_C    = (25,  72,  25)
GRASS2_C   = (30,  90,  30)
KERB_RED   = (195,  28,  28)
KERB_WHT   = (235, 235, 235)
WHITE      = (255, 255, 255)
BLACK      = (14,  14,  18)
GRAY       = (118, 128, 152)
LGRAY      = (192, 202, 222)
YELLOW     = (255, 210,  38)
ORANGE     = (255, 135,  18)
RED        = (212,  48,  48)
GREEN      = (52,  202,  88)
BLUE       = (48,  122, 255)
DARK_BLUE  = (14,  30,  75)
UI_BG      = (16,  26,  55)
UI_BORDER  = (52,  75, 135)
UI_BORDER2 = (78, 108, 178)
CORRECT_C  = (65,  210, 115)
ERROR_FL   = (230,  75,  45)
PENDING_C  = (148, 160, 194)
CURSOR_C   = (255, 210,  50)
PLR_COL    = (38,  110, 255)
BOT_COL    = (210,  42,  42)

# Chrome palette (voiture)
CHR_HIGH = (215, 220, 230)   # argent clair — reflet ciel
CHR_MID  = (168, 174, 186)   # argent moyen — base
CHR_LOW  = (108, 114, 128)   # argent foncé — ombre sol
CHR_SPEC = (242, 246, 252)   # reflet spéculaire vif
CHR_DARK = (72,  78,  92)    # zones très sombres (nez, dessous)
CARBON   = (30,  34,  42)    # fibre de carbone (ailerons)

# ─────────────────────────────────────────────
#  Polices
# ─────────────────────────────────────────────
def sfont(size, bold=False):
    for name in ("Segoe UI", "Arial", "Helvetica", "DejaVu Sans"):
        try:
            return pygame.font.SysFont(name, size, bold=bold)
        except Exception:
            pass
    return pygame.font.Font(None, size)

F_TITLE = sfont(68, bold=True)
F_BIG   = sfont(46, bold=True)
F_MED   = sfont(30)
F_MED_B = sfont(30, bold=True)
F_SM    = sfont(22)
F_TINY  = sfont(16)
F_TYPE  = sfont(26)

# ─────────────────────────────────────────────
#  Géométrie de la piste
# ─────────────────────────────────────────────
ROAD_Y  = 82
ROAD_H  = 195
LANE_H  = ROAD_H // 2
TX1     = 64
TX2     = SW - 64
TW      = TX2 - TX1
BOT_Y   = ROAD_Y + 46
PLR_Y   = ROAD_Y + 46 + LANE_H
HUD_Y   = ROAD_Y + ROAD_H + 8   # y de début du panneau HUD

# ─────────────────────────────────────────────
#  Difficultés
# ─────────────────────────────────────────────
DIFFS = {
    "Facile":    {"wpm":  7, "col": GREEN,  "label": "7 mots / min"},
    "Moyen":     {"wpm": 20, "col": YELLOW, "label": "20 mots / min"},
    "Difficile": {"wpm": 30, "col": RED,    "label": "30 mots / min"},
}

# ─────────────────────────────────────────────
#  Nettoyage des caractères non-typables
# ─────────────────────────────────────────────
_REPLACE = str.maketrans({
    'œ': 'oe', 'Œ': 'OE',
    'æ': 'ae', 'Æ': 'AE',
    '’': "'", '‘': "'",   # guillemets apostrophe
    '“': '"', '”': '"',   # guillemets doubles
    '—': ' - ', '–': '-', # tirets em/en
    '…': '...',                 # points de suspension
    '«': '"', '»': '"',   # « »
})

def sanitize(text: str) -> str:
    """Remplace les caractères non typables sur un clavier standard."""
    return text.translate(_REPLACE)

# ─────────────────────────────────────────────
#  Phrases par défaut
# ─────────────────────────────────────────────
DEFAULTS = [sanitize(p) for p in [
    "Le chat dort sur le canapé.",
    "Bonjour, comment allez-vous aujourd'hui ?",
    "La France est un beau pays riche en culture.",
    "Le soleil brille et les oiseaux chantent dans le jardin.",
    "J'aime manger des croissants chauds le matin.",
    "Paris est la capitale de la France.",
    "Les enfants jouent dans le parc après l'école.",
    "Le train part à huit heures de la gare centrale.",
    "Nous travaillons ensemble pour réussir nos projets.",
    "La programmation est une compétence très utile.",
    "Un coucher de soleil illumine le ciel en orange.",
    "Le vent souffle fort sur les montagnes enneigées.",
    "Elle lit un roman policier près de la cheminée.",
    "Les fleurs du jardin embaument l'air du printemps.",
    "Le café chaud réchauffe les mains par temps froid.",
    "Il faut pratiquer chaque jour pour progresser.",
    "La musique adoucit les moeurs et calme les esprits.",
    "Les étoiles brillent dans le ciel nocturne.",
    "Chaque jour est une nouvelle occasion d'apprendre.",
    "Le voyage forme la jeunesse et élargit les horizons.",
]]

# ─────────────────────────────────────────────
#  Chemin ressources (dev + exe PyInstaller)
# ─────────────────────────────────────────────
def resource_path(name):
    if getattr(sys, "frozen", False):
        user = os.path.join(os.path.dirname(sys.executable), name)
        if os.path.exists(user):
            return user
        return os.path.join(sys._MEIPASS, name)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), name)

# ─────────────────────────────────────────────
#  Chargement des phrases
# ─────────────────────────────────────────────
def load_phrases():
    path = resource_path("phrases.xlsx")
    if XLSX_OK and os.path.exists(path):
        try:
            wb = load_workbook(path, read_only=True)
            ws = wb.active
            phrases = [
                sanitize(str(c).strip())
                for row in ws.iter_rows(values_only=True)
                for c in row
                if c and str(c).strip()
            ]
            wb.close()
            if phrases:
                return phrases
        except Exception as e:
            print(f"Erreur lecture Excel : {e}")
    return DEFAULTS[:]

# ─────────────────────────────────────────────
#  Helpers visuels — ciel
# ─────────────────────────────────────────────
def vgrad(surf, c1, c2, rect):
    x, y, w, h = rect
    for i in range(h):
        t = i / max(h - 1, 1)
        r = int(c1[0] + (c2[0] - c1[0]) * t)
        g = int(c1[1] + (c2[1] - c1[1]) * t)
        b = int(c1[2] + (c2[2] - c1[2]) * t)
        pygame.draw.line(surf, (r, g, b), (x, y + i), (x + w, y + i))

def draw_sky(surf):
    vgrad(surf, SKY_T, SKY_B,     (0, 0,            SW, ROAD_Y - 22))
    vgrad(surf, SKY_B, HORIZON_C, (0, ROAD_Y - 22,  SW, 22))
    clouds = [(145, 28, 85, 20), (375, 16, 65, 14), (615, 36, 105, 22),
              (848, 20, 78, 18), (1048, 32, 68, 16)]
    for (cx, cy, cw, ch) in clouds:
        col = (175, 198, 232)
        pygame.draw.ellipse(surf, col, (cx - cw//2, cy - ch//2, cw, ch))
        pygame.draw.ellipse(surf, col, (cx - cw//3, cy - ch,    int(cw//1.5), ch))

# ─────────────────────────────────────────────
#  Voiture de course chromée (pointant à droite)
# ─────────────────────────────────────────────
def draw_racing_car(surf, cx, cy, accent, label="", wobble=0, number=1):
    """
    Voiture F1 avec finition chromée.
    `accent` = couleur de l'équipe (accents, cockpit, DRS, bande).
    La carrosserie est toujours argentée/chromée.
    """
    cx += wobble
    TH = 9    # demi-hauteur carrosserie
    TR = 50   # demi-longueur côté arrière (gauche)
    NL = 52   # demi-longueur côté avant/nez (droite)

    bx  = cx - TR   # bord gauche (arrière)
    by  = cy - TH   # bord haut carrosserie
    mid = cy        # ligne médiane horizontale du corps

    acc_dark = tuple(max(0,   c - 55) for c in accent)
    acc_lite = tuple(min(255, c + 55) for c in accent)

    # ── Ombre portée ──────────────────────────
    sh = pygame.Surface((TR + NL + 28, 12), pygame.SRCALPHA)
    pygame.draw.ellipse(sh, (0, 0, 0, 50), sh.get_rect())
    surf.blit(sh, (bx - 10, cy + TH + 14))

    # ── Aileron arrière — fibre de carbone + DRS accent ──
    rw_x = bx - 2
    pygame.draw.rect(surf, CARBON,   (rw_x - 15, by - 16, 19, 5))   # lame carbone
    pygame.draw.rect(surf, accent,   (rw_x - 17, by - 22, 23, 4))   # DRS flap coloré
    pygame.draw.rect(surf, CHR_MID,  (rw_x - 7,  by - 11, 5, TH * 2 + 6))  # pylône chromé

    # ── Carrosserie — chrome en deux couches ──
    # Demi-corps inférieur (reflet sol = plus sombre)
    lower = [
        (bx,            mid),
        (bx,            cy + TH),
        (cx + NL - 10,  cy + TH),
        (cx + NL,       cy + TH - 6),
        (cx + NL - 10,  mid),
    ]
    pygame.draw.polygon(surf, CHR_LOW, lower)

    # Demi-corps supérieur (reflet ciel = plus clair)
    upper = [
        (bx,            by + 3),
        (bx,            mid),
        (cx + NL - 10,  mid),
        (cx + NL,       cy + TH - 6),   # même pointe de nez
        (cx + NL - 10,  by),
    ]
    pygame.draw.polygon(surf, CHR_HIGH, upper)

    # Ligne médiane chromée (séparation des deux reflets)
    pygame.draw.line(surf, CHR_MID, (bx + 2, mid), (cx + NL - 12, mid - 1), 1)

    # Reflet spéculaire vif (trait brillant dans le tiers supérieur)
    spec_y = by + TH // 2
    pygame.draw.line(surf, CHR_SPEC, (bx + 6, spec_y), (cx + NL - 14, spec_y - 1), 2)

    # Reflet de sol (trait subtil en bas)
    pygame.draw.line(surf, (148, 154, 166), (bx + 8, cy + TH - 3), (cx + NL - 18, cy + TH - 3), 1)

    # ── Cône de nez — très sombre ─────────────
    nose = [
        (cx + NL,      cy + TH - 6),
        (cx + NL - 10, by),
        (cx + NL - 10, cy + TH),
    ]
    pygame.draw.polygon(surf, CHR_DARK, nose)
    # Arête chromée sur le nez
    pygame.draw.line(surf, CHR_MID, (cx + NL - 10, by), (cx + NL, cy + TH - 6), 1)

    # ── Bande de livraison colorée (accent équipe) ──
    stripe = [
        (bx + 4,        by + 3),
        (cx + NL - 13,  by + 1),
        (cx + NL - 13,  by + 5),
        (bx + 4,        by + 7),
    ]
    pygame.draw.polygon(surf, accent, stripe)
    # Liseré clair sur la bande
    pygame.draw.line(surf, acc_lite,
                     (bx + 4, by + 3), (cx + NL - 13, by + 1), 1)

    # ── Cockpit — couleur équipe ───────────────
    ckx = cx - 14
    ckw = 28
    ckh = 14
    pygame.draw.rect(surf, acc_dark, (ckx, by - ckh, ckw, ckh + 1), border_radius=4)
    # Vitre chromée avec reflet
    pygame.draw.rect(surf, (95, 155, 200), (ckx + 3, by - ckh + 2, ckw - 6, 8), border_radius=2)
    pygame.draw.line(surf, (175, 215, 240), (ckx + 4, by - ckh + 3), (ckx + ckw - 8, by - ckh + 3), 1)

    # ── Halo de sécurité — chromé/doré ────────
    hcol = (215, 195, 50)
    pygame.draw.rect(surf, hcol, (ckx + 4,       by - ckh - 5, 3, ckh + 3))
    pygame.draw.rect(surf, hcol, (ckx + ckw - 7, by - ckh - 5, 3, ckh + 3))
    pygame.draw.rect(surf, hcol, (ckx + 4,       by - ckh - 5, ckw - 8, 3))
    # Reflet sur le halo
    pygame.draw.line(surf, (240, 225, 120),
                     (ckx + 4, by - ckh - 4), (ckx + ckw - 7, by - ckh - 4), 1)

    # ── Aileron avant — carbone + flap coloré ──
    fw_l = cx + NL - 22
    fw_r = cx + NL + 12
    fw_y = cy + TH - 1
    pygame.draw.rect(surf, CARBON, (fw_l,     fw_y - 5, fw_r - fw_l, 5))      # lame carbone
    pygame.draw.rect(surf, accent, (fw_l - 2, fw_y - 9, fw_r - fw_l + 4, 4))  # flap coloré
    pygame.draw.line(surf, CHR_SPEC, (fw_l, fw_y - 8), (fw_r + 2, fw_y - 8), 1)  # reflet flap
    pygame.draw.rect(surf, CHR_MID, (fw_l - 2, fw_y - 6, 3, 10))  # endplate L chromé
    pygame.draw.rect(surf, CHR_MID, (fw_r,     fw_y - 6, 3, 10))  # endplate R chromé

    # ── Roues — chrome et pneu sombre ─────────
    wy = cy + TH + 5
    for wx in (bx + 16, cx + NL - 16):
        pygame.draw.circle(surf, (22, 22, 26), (wx, wy), 13)           # pneu noir
        pygame.draw.circle(surf, CHR_HIGH,     (wx, wy), 8)            # jante chromée
        # Rayons
        for a in range(0, 360, 72):
            rad = math.radians(a)
            sx  = wx + int(math.cos(rad) * 7)
            sy  = wy + int(math.sin(rad) * 7)
            pygame.draw.line(surf, CHR_MID, (wx, wy), (sx, sy), 2)
        pygame.draw.circle(surf, CHR_SPEC, (wx, wy), 3)                # moyeu vif
        # Reflet sur la jante
        pygame.draw.arc(surf, CHR_SPEC,
                        (wx - 8, wy - 8, 16, 16),
                        math.radians(30), math.radians(150), 2)

    # ── Numéro de course ──────────────────────
    ns = F_TINY.render(str(number), True, (235, 235, 235))
    surf.blit(ns, (cx - 8, by + 2))

    # ── Étiquette ─────────────────────────────
    if label:
        lt = F_TINY.render(label, True, (235, 235, 235))
        surf.blit(lt, (cx - lt.get_width() // 2 + wobble, by - ckh - 22))

# ─────────────────────────────────────────────
#  Traînée de vitesse
# ─────────────────────────────────────────────
def draw_speed_lines(surf, car_cx, car_cy, wpm):
    if wpm < 6:
        return
    intensity = min(1.0, (wpm - 6) / 28)
    max_len   = int(14 + intensity * 68)
    tail_x    = car_cx - 50
    for oy, frac in [(-8, 1.0), (-3, 0.65), (3, 0.82), (8, 0.50)]:
        length = int(max_len * frac)
        if length < 5:
            continue
        gray  = int(55 + 128 * intensity * frac)
        col   = (gray, gray, min(255, gray + 22))
        thick = 2 if abs(oy) < 4 else 1
        pygame.draw.line(surf, col,
                         (tail_x - length - 6, car_cy + oy),
                         (tail_x - 5,          car_cy + oy), thick)

# ─────────────────────────────────────────────
#  Piste de course
# ─────────────────────────────────────────────
def draw_road(surf, scroll=0):
    pygame.draw.rect(surf, GRASS_C,  (0, ROAD_Y - 22, SW, ROAD_H + 44))
    for gx in range(0, SW, 18):
        pygame.draw.rect(surf, GRASS2_C, (gx, ROAD_Y - 22, 9, ROAD_H + 44))

    pygame.draw.rect(surf, ROAD_C,  (TX1 - 22, ROAD_Y,     TW + 44, ROAD_H), border_radius=3)
    pygame.draw.rect(surf, ASPHALT, (TX1 - 22, ROAD_Y + 2, TW + 44, 8))

    div_y  = ROAD_Y + LANE_H
    offset = int(scroll) % 44
    for x in range(TX1 - offset, TX2 + 44, 44):
        if TX1 - 22 <= x <= TX2 + 22:
            pygame.draw.rect(surf, ROAD_LINE, (x, div_y - 2, 26, 4))

    sq = 16
    for row in range(ROAD_H // sq + 1):
        c = KERB_RED if row % 2 == 0 else KERB_WHT
        pygame.draw.rect(surf, c, (TX1 - 22, ROAD_Y + row * sq, 22, min(sq, ROAD_H - row * sq)))
    for row in range(ROAD_H // sq + 1):
        for col in range(2):
            c = WHITE if (row + col) % 2 == 0 else BLACK
            pygame.draw.rect(surf, c, (TX2 + col * sq, ROAD_Y + row * sq, sq, min(sq, ROAD_H - row * sq)))

    pygame.draw.rect(surf, LGRAY, (TX1 - 22, ROAD_Y,              TW + 44, 3))
    pygame.draw.rect(surf, LGRAY, (TX1 - 22, ROAD_Y + ROAD_H - 3, TW + 44, 3))

# ─────────────────────────────────────────────
#  Affichage de la phrase
# ─────────────────────────────────────────────
def render_phrase(surf, phrase, typed, rect, flash_t=0.0):
    lh   = F_TYPE.get_height() + 6
    maxw = rect.width - 32
    x0, y0 = rect.x + 16, rect.y + 14
    cx2, cy2 = x0, y0

    for i, ch in enumerate(phrase):
        if i < len(typed):
            col = CORRECT_C
        elif i == len(typed) and flash_t > 0:
            col = ERROR_FL
        else:
            col = PENDING_C

        if i == len(typed):
            pygame.draw.rect(surf, CURSOR_C, (cx2, cy2 + 3, 2, F_TYPE.get_height() - 4))

        ch_surf = F_TYPE.render(ch, True, col)
        cw2     = ch_surf.get_width()

        if cx2 + cw2 > x0 + maxw:
            cx2  = x0
            cy2 += lh
            if cy2 + lh > rect.bottom - 4:
                break

        surf.blit(ch_surf, (cx2, cy2))
        cx2 += cw2

# ─────────────────────────────────────────────
#  Bouton UI
# ─────────────────────────────────────────────
class Button:
    def __init__(self, rect, text, color, font=None):
        self.rect  = pygame.Rect(rect)
        self.text  = text
        self.color = color
        self.hover = False
        self.font  = font or F_MED_B

    def update(self, mpos):
        self.hover = self.rect.collidepoint(mpos)

    def draw(self, surf):
        c = tuple(min(255, v + 42) for v in self.color) if self.hover else self.color
        pygame.draw.rect(surf, c,     self.rect, border_radius=8)
        pygame.draw.rect(surf, WHITE, self.rect, 2, border_radius=8)
        t = self.font.render(self.text, True, WHITE)
        surf.blit(t, (self.rect.centerx - t.get_width() // 2,
                      self.rect.centery - t.get_height() // 2))

    def clicked(self, mpos, ev):
        return (ev.type == pygame.MOUSEBUTTONDOWN
                and ev.button == 1
                and self.rect.collidepoint(mpos))

# ─────────────────────────────────────────────
#  Jeu
# ─────────────────────────────────────────────
class Game:
    def __init__(self):
        self.all_phrases = load_phrases()
        self.diff  = "Moyen"
        self.state = "menu"
        self._build_buttons()
        self._reset()

    # ── Boutons ───────────────────────────────
    def _build_buttons(self):
        cx = SW // 2

        # Menu principal
        self.diff_btns = {
            name: Button(
                (cx - 170, 262 + i * 95, 340, 70),
                f"{name}  —  {d['label']}",
                tuple(max(0, c - 90) for c in d["col"]),
            )
            for i, (name, d) in enumerate(DIFFS.items())
        }
        self.start_btn = Button((cx - 135, 568, 270, 58), "DÉMARRER", (28, 92, 195))

        # Résultats
        self.retry_btn = Button((cx - 135, SH // 2 + 128, 270, 55), "REJOUER",  (28, 92, 195))
        self.menu_btn  = Button((cx - 135, SH // 2 + 196, 270, 55), "MENU",     (62,  25, 105))

        # HUD pendant la course
        self.pause_btn = Button((SW - 140, HUD_Y + 8, 120, 30), "MENU",
                                (55, 35, 100), font=F_SM)

        # Dialogue de confirmation
        dlg_cx = cx
        dlg_cy = SH // 2
        self.confirm_yes = Button((dlg_cx - 145, dlg_cy + 28, 120, 50),
                                  "OUI", (170, 28, 28))
        self.confirm_no  = Button((dlg_cx +  25, dlg_cy + 28, 120, 50),
                                  "NON", (28, 92, 195))

    # ── Reset ─────────────────────────────────
    def _reset(self):
        self.phrase          = random.choice(self.all_phrases)
        self.typed           = ""
        self.errors          = 0
        self.t_start         = None
        self.t_end           = None

        self.plr_prog        = 0.0
        self.bot_prog        = 0.0
        self.plr_vis         = 0.0
        self.bot_vis         = 0.0

        self.wobble          = 0
        self.wobble_t        = 0.0
        self.flash_t         = 0.0

        self.wpm_raw         = 0.0
        self.wpm_smooth      = 0.0
        self.wpm_final       = 0.0
        self.road_scroll     = 0.0

        self.bot_finish_time = None
        self.plr_finish_time = None

        self.cd              = 3
        self.cd_timer        = 0.0

        self.confirming_exit = False    # fenêtre de confirmation active ?

    # ── WPM ───────────────────────────────────
    def _wpm(self, t_end=None):
        if self.t_start is None:
            return 0.0
        elapsed = (t_end or time.time()) - self.t_start
        if elapsed < 0.5:
            return 0.0
        return (len(self.typed) / 5) / (elapsed / 60)

    # ── Update ────────────────────────────────
    def update(self, dt):
        mpos = pygame.mouse.get_pos()

        if self.state == "menu":
            for b in self.diff_btns.values():
                b.update(mpos)
            self.start_btn.update(mpos)

        elif self.state == "countdown":
            self.cd_timer += dt
            if self.cd_timer >= 1.0:
                self.cd_timer = 0.0
                self.cd -= 1
                if self.cd < 0:
                    self.state   = "racing"
                    self.t_start = time.time()

        elif self.state == "racing":
            # Boutons de confirmation et de pause toujours mis à jour
            self.pause_btn.update(mpos)
            if self.confirming_exit:
                self.confirm_yes.update(mpos)
                self.confirm_no.update(mpos)
                return   # on gèle la logique de course pendant la confirmation

            now     = time.time()
            elapsed = now - self.t_start

            if self.wobble_t > 0:
                self.wobble_t -= dt
                self.wobble = int(math.sin(self.wobble_t * 36) * 5)
            else:
                self.wobble = 0
            if self.flash_t > 0:
                self.flash_t -= dt

            self.plr_prog = len(self.typed) / max(len(self.phrase), 1)

            bwpm  = DIFFS[self.diff]["wpm"]
            bot_c = bwpm * 5 / 60 * elapsed
            self.bot_prog = min(bot_c / max(len(self.phrase), 1), 1.0)

            s = 1 - math.exp(-7 * dt)
            self.plr_vis += (self.plr_prog - self.plr_vis) * s
            self.bot_vis += (self.bot_prog - self.bot_vis) * s

            self.wpm_raw    = self._wpm()
            self.wpm_smooth += (self.wpm_raw - self.wpm_smooth) * min(1.0, dt * 3)
            self.road_scroll += self.wpm_smooth * 0.35 * dt

            if self.bot_prog >= 1.0 and self.bot_finish_time is None:
                self.bot_finish_time = now

            if self.plr_prog >= 1.0 and self.plr_finish_time is None:
                self.plr_finish_time = now
                self.t_end           = now
                self.wpm_final       = self._wpm(now)
                if self.bot_finish_time is None:
                    self.bot_finish_time = (
                        self.t_start + len(self.phrase) / (bwpm * 5 / 60)
                    )
                self.state = "finished"

        elif self.state == "finished":
            self.retry_btn.update(mpos)
            self.menu_btn.update(mpos)

    # ── Événements ────────────────────────────
    def handle_event(self, ev):
        mpos = pygame.mouse.get_pos()

        if self.state == "menu":
            for name, btn in self.diff_btns.items():
                if btn.clicked(mpos, ev):
                    self.diff = name
            if self.start_btn.clicked(mpos, ev):
                self._reset()
                self.state = "countdown"

        elif self.state == "racing":

            # ── Dialogue de confirmation ouvert ───
            if self.confirming_exit:
                if ev.type == pygame.KEYDOWN and ev.key == pygame.K_ESCAPE:
                    self.confirming_exit = False
                    return
                if self.confirm_yes.clicked(mpos, ev):
                    self.state = "menu"
                    self.confirming_exit = False
                    return
                if self.confirm_no.clicked(mpos, ev):
                    self.confirming_exit = False
                    return
                return   # bloquer toute autre entrée pendant la confirmation

            # ── ESC ou bouton MENU → ouvrir confirmation ──
            if ev.type == pygame.KEYDOWN and ev.key == pygame.K_ESCAPE:
                self.confirming_exit = True
                return
            if self.pause_btn.clicked(mpos, ev):
                self.confirming_exit = True
                return

            # ── Frappe ────────────────────────────
            if ev.type == pygame.KEYDOWN:
                if ev.key == pygame.K_BACKSPACE:
                    return   # bloqué
                elif ev.unicode:
                    pos = len(self.typed)
                    if pos < len(self.phrase):
                        if ev.unicode == self.phrase[pos]:
                            self.typed += ev.unicode
                        else:
                            self.errors  += 1
                            self.wobble_t = 0.25
                            self.flash_t  = 0.20

        elif self.state == "finished":
            if self.retry_btn.clicked(mpos, ev):
                self._reset()
                self.state = "countdown"
            if self.menu_btn.clicked(mpos, ev):
                self.state = "menu"

    # ── Rendu ─────────────────────────────────
    def draw(self):
        screen.fill(BG)
        if self.state == "menu":
            self._draw_menu()
        elif self.state == "countdown":
            self._draw_race()
            self._draw_cd()
        elif self.state == "racing":
            self._draw_race()
            if self.confirming_exit:
                self._draw_confirm()
        elif self.state == "finished":
            self._draw_race()
            self._draw_finish()
        pygame.display.flip()

    # ── Menu ──────────────────────────────────
    def _draw_menu(self):
        vgrad(screen, SKY_T, SKY_B, (0, 0, SW, SH))
        draw_sky(screen)
        draw_racing_car(screen, 195, SH - 78, PLR_COL, number=1)
        draw_racing_car(screen, 995, SH - 78, BOT_COL, number=2)

        t1 = F_TITLE.render("NitroType", True, YELLOW)
        t2 = F_TITLE.render(" FR", True, WHITE)
        tw = t1.get_width() + t2.get_width()
        screen.blit(t1, (SW // 2 - tw // 2, 68))
        screen.blit(t2, (SW // 2 - tw // 2 + t1.get_width(), 68))

        sub = F_SM.render("Course de dactylographie en français", True, LGRAY)
        screen.blit(sub, (SW // 2 - sub.get_width() // 2, 155))

        lbl = F_MED.render("Choisissez votre difficulté :", True, WHITE)
        screen.blit(lbl, (SW // 2 - lbl.get_width() // 2, 210))

        for name, btn in self.diff_btns.items():
            if name == self.diff:
                pygame.draw.rect(screen, YELLOW, btn.rect.inflate(10, 10), 3, border_radius=13)
            btn.draw(screen)

        self.start_btn.draw(screen)

        hint = F_TINY.render(
            "Tapez la bonne lettre pour avancer  •  Correction impossible  •  ESC = menu",
            True, GRAY)
        screen.blit(hint, (SW // 2 - hint.get_width() // 2, SH - 26))

    # ── Vue course ────────────────────────────
    def _draw_race(self):
        draw_sky(screen)
        draw_road(screen, self.road_scroll)

        px = TX1 + int(self.plr_vis * TW)
        bx = TX1 + int(self.bot_vis  * TW)

        draw_speed_lines(screen, px, PLR_Y, self.wpm_smooth)
        draw_racing_car(screen, bx, BOT_Y, BOT_COL, label="BOT",  number=2)
        draw_racing_car(screen, px, PLR_Y, PLR_COL, label="VOUS", number=1,
                        wobble=self.wobble)

        # ── HUD ───────────────────────────────
        pygame.draw.rect(screen, UI_BG,     (0, HUD_Y, SW, SH - HUD_Y))
        pygame.draw.line(screen, UI_BORDER2, (0, HUD_Y), (SW, HUD_Y), 2)

        # WPM
        wv = int(self.wpm_smooth)
        ws = F_BIG.render(str(wv), True, YELLOW)
        wl = F_SM.render(" mots/min", True, GRAY)
        screen.blit(ws, (40, HUD_Y + 14))
        screen.blit(wl, (40 + ws.get_width(), HUD_Y + 26))

        # Bouton MENU
        self.pause_btn.draw(screen)

        # Difficulté
        di   = DIFFS[self.diff]
        dt_s = F_SM.render(f"Bot : {di['label']}", True, di["col"])
        screen.blit(dt_s, (SW - dt_s.get_width() - 28, HUD_Y + 42))

        # Bannière bot terminé
        if self.bot_finish_time and not self.plr_finish_time:
            bt  = self.bot_finish_time - self.t_start
            txt = F_SM.render(f"  Bot terminé en {bt:.1f}s — Finissez votre phrase !  ", True, YELLOW)
            bw2 = txt.get_width() + 14
            bx2 = SW // 2 - bw2 // 2
            pygame.draw.rect(screen, (55, 38, 0), (bx2, HUD_Y + 10, bw2, 30), border_radius=6)
            pygame.draw.rect(screen, ORANGE,       (bx2, HUD_Y + 10, bw2, 30), 2, border_radius=6)
            screen.blit(txt, (bx2 + 7, HUD_Y + 14))

        # Barre de progression
        by2 = HUD_Y + 72
        bw2 = SW - 52
        pygame.draw.rect(screen, DARK_BLUE, (26, by2, bw2, 14), border_radius=7)
        pw = max(0, int(bw2 * self.plr_vis))
        if pw > 0:
            pygame.draw.rect(screen, BLUE, (26, by2, pw, 14), border_radius=7)
        pct  = int(self.plr_vis * 100)
        pt_s = F_TINY.render(f"{pct}%", True, LGRAY)
        screen.blit(pt_s, (26 + pw + 5, by2 - 1))

        # Zone de frappe
        ta_y = by2 + 22
        ta   = pygame.Rect(26, ta_y, SW - 52, 120)
        pygame.draw.rect(screen, (18, 28, 60), ta, border_radius=10)
        pygame.draw.rect(screen, UI_BORDER,   ta, 2, border_radius=10)
        render_phrase(screen, self.phrase, self.typed, ta, self.flash_t)

        # Erreurs & chrono
        bot_row = ta_y + 126
        er_s = F_SM.render(f"Erreurs : {self.errors}", True, RED if self.errors else GRAY)
        screen.blit(er_s, (26, bot_row))
        if self.t_start:
            el   = (self.t_end or time.time()) - self.t_start
            tt_s = F_SM.render(f"{el:.1f} s", True, LGRAY)
            screen.blit(tt_s, (SW - tt_s.get_width() - 28, bot_row))

    # ── Décompte ──────────────────────────────
    def _draw_cd(self):
        ov = pygame.Surface((SW, SH), pygame.SRCALPHA)
        ov.fill((0, 0, 0, 115))
        screen.blit(ov, (0, 0))
        txt = str(self.cd) if self.cd > 0 else "PARTEZ !"
        col = YELLOW if self.cd > 0 else GREEN
        tg  = F_TITLE.render(txt, True, tuple(c // 2 for c in col))
        t   = F_TITLE.render(txt, True, col)
        bx2 = SW // 2 - t.get_width() // 2
        by2 = SH // 2 - t.get_height() // 2 - 60
        screen.blit(tg, (bx2 + 3, by2 + 3))
        screen.blit(t,  (bx2,     by2))

    # ── Fenêtre de confirmation quitter ───────
    def _draw_confirm(self):
        # Fond semi-transparent
        ov = pygame.Surface((SW, SH), pygame.SRCALPHA)
        ov.fill((0, 0, 0, 145))
        screen.blit(ov, (0, 0))

        # Panneau
        pw, ph = 420, 195
        px2 = SW // 2 - pw // 2
        py2 = SH // 2 - ph // 2
        pygame.draw.rect(screen, UI_BG,  (px2, py2, pw, ph), border_radius=16)
        pygame.draw.rect(screen, ORANGE, (px2, py2, pw, ph), 3, border_radius=16)

        # Titre
        t1 = F_MED_B.render("Quitter la course ?", True, WHITE)
        screen.blit(t1, (SW // 2 - t1.get_width() // 2, py2 + 22))

        # Sous-titre
        t2 = F_TINY.render("La progression sera perdue.  (ESC = rester)", True, GRAY)
        screen.blit(t2, (SW // 2 - t2.get_width() // 2, py2 + 60))

        self.confirm_yes.draw(screen)
        self.confirm_no.draw(screen)

    # ── Résultats avec classement ──────────────
    def _draw_finish(self):
        ov = pygame.Surface((SW, SH), pygame.SRCALPHA)
        ov.fill((0, 0, 0, 165))
        screen.blit(ov, (0, 0))

        pw, ph = 530, 445
        px2 = SW // 2 - pw // 2
        py2 = SH // 2 - ph // 2 - 18
        pygame.draw.rect(screen, UI_BG,  (px2, py2, pw, ph), border_radius=18)
        pygame.draw.rect(screen, YELLOW, (px2, py2, pw, ph), 3, border_radius=18)

        plr_t = self.plr_finish_time - self.t_start if self.plr_finish_time and self.t_start else 9999
        bot_t = self.bot_finish_time - self.t_start if self.bot_finish_time and self.t_start else 9999
        won   = plr_t <= bot_t
        title = "VICTOIRE !" if won else "Défaite..."
        tcol  = YELLOW if won else RED
        tt    = F_BIG.render(title, True, tcol)
        screen.blit(tt, (SW // 2 - tt.get_width() // 2, py2 + 16))

        cls_s = F_MED_B.render("CLASSEMENT", True, LGRAY)
        screen.blit(cls_s, (SW // 2 - cls_s.get_width() // 2, py2 + 74))

        ranking = sorted([
            ("VOUS", plr_t, int(self.wpm_final), PLR_COL),
            ("BOT",  bot_t, DIFFS[self.diff]["wpm"], BOT_COL),
        ], key=lambda x: x[1])

        medals = [YELLOW, LGRAY]
        for rank_i, (who, t_val, wpm_val, car_col) in enumerate(ranking):
            ry   = py2 + 118 + rank_i * 72
            mcol = medals[rank_i]

            ps = F_BIG.render(f"{rank_i + 1}.", True, mcol)
            screen.blit(ps, (px2 + 26, ry))

            # Mini voiture chromée (couleur accent)
            pygame.draw.rect(screen, CHR_MID,  (px2 + 80, ry + 6,  32, 14), border_radius=4)
            pygame.draw.rect(screen, CHR_HIGH, (px2 + 80, ry + 6,  32, 7),  border_radius=4)
            pygame.draw.line(screen, CHR_SPEC,  (px2 + 83, ry + 8), (px2 + 108, ry + 8), 1)
            pygame.draw.rect(screen, car_col,   (px2 + 84, ry + 8,  24, 3))
            pygame.draw.circle(screen, (22, 22, 26), (px2 + 88,  ry + 22), 5)
            pygame.draw.circle(screen, (22, 22, 26), (px2 + 104, ry + 22), 5)
            pygame.draw.circle(screen, CHR_HIGH, (px2 + 88,  ry + 22), 3)
            pygame.draw.circle(screen, CHR_HIGH, (px2 + 104, ry + 22), 3)

            ns2 = F_MED_B.render(who, True, WHITE)
            screen.blit(ns2, (px2 + 122, ry + 2))

            ts2 = F_MED.render(f"{t_val:.2f} s", True, LGRAY)
            screen.blit(ts2, (px2 + 250, ry + 2))

            ws2 = F_MED.render(f"{wpm_val} mots/min", True, mcol)
            screen.blit(ws2, (px2 + 368, ry + 2))

        sep_y = py2 + 272
        pygame.draw.line(screen, UI_BORDER, (px2 + 20, sep_y), (px2 + pw - 20, sep_y), 1)

        acc  = (len(self.phrase) / max(len(self.phrase) + self.errors, 1)) * 100
        rows = [
            ("Précision", f"{acc:.1f} %",  GREEN if acc >= 90 else ORANGE),
            ("Erreurs",   str(self.errors), RED if self.errors else GREEN),
        ]
        for i, (lbl, val, col) in enumerate(rows):
            ls = F_MED.render(lbl + " :", True, GRAY)
            vs = F_MED_B.render(val,       True, col)
            ry2 = sep_y + 16 + i * 50
            screen.blit(ls, (px2 + 32,  ry2))
            screen.blit(vs, (px2 + pw - vs.get_width() - 32, ry2))

        self.retry_btn.draw(screen)
        self.menu_btn.draw(screen)

# ─────────────────────────────────────────────
#  Point d'entrée
# ─────────────────────────────────────────────
def main():
    game = Game()
    dt   = 0.0
    while True:
        for ev in pygame.event.get():
            if ev.type == pygame.QUIT:
                pygame.quit()
                sys.exit()
            game.handle_event(ev)
        game.update(dt)
        game.draw()
        dt = clock.tick(FPS) / 1000.0

if __name__ == "__main__":
    main()
