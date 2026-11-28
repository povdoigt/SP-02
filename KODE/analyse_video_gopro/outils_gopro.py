"""Outils de l'étude des vidéos GoPro du décollage de SP-02 (deux caméras fixes posées au sol près de la rampe).

Les briques communes sont reprises des études précédentes : lecture image par image avec horodatages
(`../analyse_video/outils_video.py`), correction de la brume, profils le long d'un axe, détection du nez et modèle
de départ (`../analyse_photo/outils_photo.py`). Ce module ajoute ce qui est propre aux GoPro : retrait des bandes
noires du ré-export, inventaire de tous les flux du conteneur, contrôle des images dupliquées.
"""
from __future__ import annotations

import sys
from pathlib import Path

import av
import numpy as np
import pandas as pd

_KODE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(_KODE / "analyse_photo"))
sys.path.insert(0, str(_KODE / "analyse_video"))
import outils_photo as op  # noqa: E402,F401  (correction, profils, détection, cinématique, export)
import outils_video as ov  # noqa: E402  (lecture avec horodatages)


# --------------------------------------------------------------------------------------------
# Inventaire
# --------------------------------------------------------------------------------------------

def inventaire_flux(chemin: Path) -> pd.DataFrame:
    """Tous les flux du conteneur (vidéo, son, données) avec leurs caractéristiques : une GoPro d'origine porte, en
    plus de l'image et du son, un flux de données de télémétrie (« GoPro MET », format GPMF)."""
    lignes = []
    with av.open(str(chemin)) as c:
        for s in c.streams:
            cc = s.codec_context
            ligne = {"flux": s.index, "type": s.type, "codec": cc.name if cc else None,
                     "gestionnaire": s.metadata.get("handler_name", "")}
            if s.type == "video":
                ligne.update(largeur=cc.width, hauteur=cc.height, cadence=float(s.average_rate), images=s.frames)
            elif s.type == "audio":
                ligne.update(echantillonnage_hz=cc.sample_rate, canaux=cc.channels, trames=s.frames)
            lignes.append(ligne)
    return pd.DataFrame(lignes).set_index("flux")


def metadonnees_original(chemin: Path) -> dict:
    """Métadonnées d'un fichier GoPro d'origine, lues dans l'en-tête seulement (aucune image décodée) : date de
    création, micrologiciel, code temporel de la première image, image, cadence, durée et rôle de chaque flux."""
    with av.open(str(chemin)) as c:
        v = c.streams.video[0]
        return {
            "création (heure de la caméra)": c.metadata.get("creation_time", ""),
            "micrologiciel": c.metadata.get("firmware", ""),
            "code temporel de la 1re image": v.metadata.get("timecode", ""),
            "image (px)": f"{v.codec_context.width} × {v.codec_context.height}",
            "cadence (img/s)": round(float(v.average_rate), 3),
            "images": v.frames,
            "durée (s)": round(float(v.duration * v.time_base), 3),
            "débit (Mbit/s)": round(c.bit_rate / 1e6, 1),
            "taille (Go)": round(Path(chemin).stat().st_size / 1e9, 2),
            "flux": ", ".join(s.metadata.get("handler_name", s.type).strip("\x0b ") for s in c.streams),
        }


def extraire(original: Path, debut_s: float, fin_s: float, sortie: Path) -> dict:
    """Copie dans `sortie` les images de `original` comprises entre debut_s et fin_s (temps de l'original), sans
    les décoder ni les ré-encoder : les paquets compressés sont recopiés tels quels. L'extrait commence à l'image
    complète (image clé) qui précède debut_s, seule image décodable sans les précédentes, et s'arrête à l'image
    clé qui suit fin_s. Seule cette portion du fichier est lue. Renvoie le temps de l'original de la première
    image de l'extrait et le nombre d'images."""
    with av.open(str(original)) as entree, av.open(str(sortie), "w") as out:
        vin = entree.streams.video[0]
        tb = vin.time_base
        vout = out.add_stream_from_template(vin)
        entree.seek(int(debut_s / tb), stream=vin, backward=True, any_frame=False)
        premier, n, cles = None, 0, 0
        for p in entree.demux(vin):
            if p.pts is None or (premier is None and not p.is_keyframe):
                continue
            if p.pts * tb > fin_s and p.is_keyframe:
                break
            if premier is None:
                premier = p.pts
            dts = p.dts
            p.pts, p.dts = p.pts - premier, (dts - premier if dts is not None else None)
            p.stream = vout
            out.mux(p)
            n += 1
            cles += int(p.is_keyframe)
        return {"original": Path(original).name, "debut_original_s": float(premier * tb), "images": n,
                "images_cles": cles}


# --------------------------------------------------------------------------------------------
# Image utile
# --------------------------------------------------------------------------------------------

def bornes_utiles(im: np.ndarray, seuil: float = 0.08) -> tuple[int, int, int, int]:
    """Cadre (x0, x1, y0, y1) de l'image utile, bandes noires exclues : colonnes et lignes dont le maximum dépasse
    `seuil` (image BGR dans [0, 1]). x1 et y1 sont exclus, comme dans un découpage Python."""
    col = np.flatnonzero(im.max(axis=(0, 2)) > seuil)
    lig = np.flatnonzero(im.max(axis=(1, 2)) > seuil)
    return int(col[0]), int(col[-1]) + 1, int(lig[0]), int(lig[-1]) + 1


class VideoGoPro(ov.Video):
    """Vidéo GoPro ré-exportée : images recadrées sur la zone utile (`cadre`, bandes noires exclues)."""

    def __init__(self, chemin: Path, cadre: tuple[int, int, int, int] | None = None):
        super().__init__(chemin)
        self.cadre_complet = (self.largeur, self.hauteur)
        self.cadre = cadre if cadre is not None else bornes_utiles(next(ov.Video.images(self, 0, 1))[2])
        x0, x1, y0, y1 = self.cadre
        self.largeur, self.hauteur = x1 - x0, y1 - y0

    def images(self, debut: int = 0, fin: int | None = None, pas: int = 1):
        x0, x1, y0, y1 = self.cadre
        for i, t, im in super().images(debut, fin, pas):
            yield i, t, im[y0:y1, x0:x1]


def parcourir(video: ov.Video, zones: dict[str, tuple[slice, slice]] | None = None,
              petite: tuple[int, int] = (480, 360)) -> dict:
    """Lit toutes les images une seule fois sans les garder en mémoire (210 images de 1920 × 1440 px en flottants
    occuperaient 7 Go). Renvoie : l'écart absolu moyen avec l'image précédente (niveaux sur 255, voir
    `ecarts_successifs`), une version réduite de chaque image (`petite`, uint8) et, pour chaque zone nommée
    (tranches lignes, colonnes), la découpe de chaque image (uint8)."""
    import cv2
    zones = zones or {}
    ecarts, reduites, decoupes, prec = [], [], {nom: [] for nom in zones}, None
    for _, _, im in video.images():
        if prec is not None:
            ecarts.append(float(np.abs(im - prec).mean() * 255))
        prec = im
        reduites.append((cv2.resize(im, petite, interpolation=cv2.INTER_AREA) * 255).round().astype(np.uint8))
        for nom, (ys, xs) in zones.items():
            decoupes[nom].append((im[ys, xs] * 255).round().astype(np.uint8))
    return {"ecarts": np.array(ecarts), "reduites": np.array(reduites),
            "zones": {nom: np.array(v) for nom, v in decoupes.items()}}


def ecarts_successifs(images: np.ndarray) -> np.ndarray:
    """Écart absolu moyen (niveaux sur 255) entre images successives. Une image dupliquée par le ré-export
    donnerait un écart presque nul, très en dessous du bruit de compression des autres paires."""
    return np.array([np.abs(images[k + 1] - images[k]).mean() * 255 for k in range(len(images) - 1)])


# --------------------------------------------------------------------------------------------
# Détection de la fusée : pointe et sortie de la flamme le long de l'axe
# --------------------------------------------------------------------------------------------

def croisement_haut(a: np.ndarray, s: np.ndarray, lo: float, hi: float, seuil: float) -> float:
    """Plus haute position de s (entre lo et hi) où le profil a dépasse le seuil, interpolée entre deux rangées."""
    a = np.where((s < lo) | (s > hi), 0, a)
    idx = np.flatnonzero(a > seuil)
    if len(idx) == 0 or idx.max() + 1 >= len(s):
        return np.nan
    i = idx.max()
    return float(s[i] + (a[i] - seuil) / (a[i] - a[i + 1]) * (s[i + 1] - s[i]))


class DetecteurFusee:
    """Pointe de la fusée, mesurée le long de son axe au repos.

    Repère : origine au culot au repos (`p_culot`), s vers la pointe au repos (`p_nez`), w en travers (px). Les deux
    points sont relevés à l'œil sur une image au repos (`GEOMETRIE`) ; l'axe sert de support à la bande redressée.
    La pointe est le point le plus haut, dans une colonne qui suit le nez, où l'image s'écarte de l'image au repos
    (|I/I_repos − 1| > SEUIL_POINTE), les structures fixes (pylône, câbles) étant exclues : la flamme les éclaire et
    change leur aspect. Recherche entre la pointe précédente et 45 px au-dessus. Avec `pointe_sur_rail=False` (fusée
    vue devant le treillis du pylône), la pointe n'est cherchée qu'au-dessus du sommet du rail, sur fond de ciel.
    L'arrière du corps n'est pas détecté automatiquement : il est pointé à la main (`OutilPointage`)."""

    S = np.arange(-80.0, 1100.0, 0.5)
    W = np.arange(-35.0, 35.5, 0.5)
    SEUIL_POINTE = 0.2

    def __init__(self, p_culot, p_nez, repos, apres, colonne_rail: tuple[float, float] = (2.0, 14.0),
                 pointe_sur_rail: bool = True, **_):
        from scipy.ndimage import binary_dilation
        self.p_culot, self.p_nez = np.asarray(p_culot, float), np.asarray(p_nez, float)
        self.l_repos = float(np.linalg.norm(self.p_nez - self.p_culot))
        self.axe = op.Axe(self.p_culot, (self.p_nez - self.p_culot) / self.l_repos)
        self.pointe_sur_rail = pointe_sur_rail
        s, w = self.S, self.W
        self.repos = np.median([self.bande(im) for im in repos], axis=0)
        self.apres = np.median([self.bande(im) for im in apres], axis=0)
        self.ciel = float(np.nanmedian(self.repos[s > 650]))
        # structures fixes, vues sur l'image prise après le départ (fusée absente)
        self.structure = binary_dilation(np.nan_to_num(self.apres, nan=0) < 0.6 * self.ciel, iterations=2)
        col = (w >= colonne_rail[0]) & (w <= colonne_rail[1])
        self.s_sommet = float(s[np.flatnonzero(self.structure[:, col].any(axis=1) & (s < 700)).max()])

    def bande(self, im: np.ndarray) -> np.ndarray:
        """Bande redressée de luminance linéaire [s, w] d'une image BGR float (caméra fixe : pas de recalage)."""
        return self.axe.bande(op.luminance_lineaire(im.astype(np.float32)), np.eye(2, 3), self.S, self.W)

    def _pointe(self, b, w_c, bas, haut):
        from scipy.ndimage import gaussian_filter
        s, w = self.S, self.W
        D = np.nan_to_num(np.abs(gaussian_filter(b / self.repos - 1, 0.7)))
        D[self.structure] = 0
        t = croisement_haut(D[:, np.abs(w - w_c) <= 4].max(axis=1), s, bas, haut, self.SEUIL_POINTE)
        bord = s[np.flatnonzero(np.isfinite(self.repos[:, np.argmin(np.abs(w - w_c))])).max()]
        if not np.isfinite(t) or t > bord - 5:          # pointe sortie du cadre (bord haut de l'image)
            return np.nan, w_c
        rows, f6 = (s > t - 20) & (s < t - 4), np.abs(w - w_c) <= 6
        d = D[rows][:, f6]
        return t, (float((d * w[f6]).sum() / d.sum()) if d.sum() > 0 else w_c)

    def mesurer(self, images, garder=()) -> pd.DataFrame:
        """`images` : itérable (numéro, image BGR float), dans l'ordre ; `repos` et `apres` (constructeur) : itérables
        d'images où la fusée est au repos, puis partie (seules leurs bandes sont gardées en mémoire). Une ligne par
        image : pointe (px le long de l'axe), colonne w de la fusée ; NaN quand la pointe n'est pas mesurable ;
        colonne `arriere_px` vide, à remplir par les pointages manuels. Les bandes des images de `garder` sont
        conservées dans `self.gardees` pour les figures."""
        self.gardees = {}
        lignes, L = [], self.l_repos
        prec, acquise, w_c = L - 12, False, 0.0
        for k, im in images:
            b = self.bande(im)
            if k in garder:
                self.gardees[k] = b
            if acquise:                                 # suivi : la pointe monte de 45 px au plus d'une image à l'autre
                fen = (prec - 3, prec + 45)
            elif self.pointe_sur_rail:                  # au repos, puis premiers mouvements
                fen = (L - 15, prec + 45)
            else:                                       # fusée devant le pylône : pointe cherchée au-dessus du rail
                fen = (self.s_sommet + 4, self.S[-1])
            t, w_new = self._pointe(b, w_c, *fen)
            if np.isfinite(t):
                acquise = acquise or t > L - 7 or not self.pointe_sur_rail
                prec, w_c = t, w_new
            lignes.append({"image": k, "pointe_px": t, "arriere_px": np.nan, "w_px": w_new if np.isfinite(t) else np.nan})
        return pd.DataFrame(lignes).set_index("image")


def correlation_phase(a: np.ndarray, b: np.ndarray) -> tuple[float, float, float]:
    """Décalage (dx, dy) de b par rapport à a par corrélation de phase (FFT, fenêtre de Hann), affiné au
    sous-pixel par une parabole autour du pic ; renvoie aussi la hauteur du pic (1 = images identiques au décalage
    près). Écrit avec numpy : la fonction équivalente d'OpenCV donne ici des résultats non reproductibles."""
    h, w = a.shape
    fen = np.outer(np.hanning(h), np.hanning(w))
    A, B = np.fft.fft2(a * fen), np.fft.fft2(b * fen)
    R = B * np.conj(A)
    r = np.real(np.fft.ifft2(R / np.maximum(np.abs(R), 1e-12)))
    iy, ix = np.unravel_index(np.argmax(r), r.shape)
    def fin(m, p, c):
        den = m - 2 * c + p
        return 0.0 if den == 0 else 0.5 * (m - p) / den
    dy = iy + fin(r[(iy - 1) % h, ix], r[(iy + 1) % h, ix], r[iy, ix])
    dx = ix + fin(r[iy, (ix - 1) % w], r[iy, (ix + 1) % w], r[iy, ix])
    dy, dx = (dy + h / 2) % h - h / 2, (dx + w / 2) % w - w / 2
    return float(dx), float(dy), float(r[iy, ix])


def deplacement_zone(video: ov.Video, zone: tuple[slice, slice], ref: int, debut: int, fin: int) -> pd.DataFrame:
    """Déplacement (dx, dy en px) d'une zone fixe de l'image par rapport à l'image `ref`, par corrélation de phase
    sur la luminance filtrée (les variations lentes d'éclairage sont retirées)."""
    import cv2
    def prep(im):
        g = op.luminance_lineaire(im[zone].astype(np.float32))
        return (g - cv2.GaussianBlur(g, (0, 0), 6)).astype(np.float64)
    r = prep(video.image(ref))
    lignes = []
    for k, _, im in video.images(debut, fin):
        dx, dy, q = correlation_phase(r, prep(im))
        lignes.append({"image": k, "dx_px": dx, "dy_px": dy, "qualite": q})
    return pd.DataFrame(lignes).set_index("image")


# --------------------------------------------------------------------------------------------
# Géométrie des caméras et pointage manuel
# --------------------------------------------------------------------------------------------

# Axe de la fusée au repos : culot et pointe relevés à l'œil sur l'image 60 de chaque extrait (px de l'image).
GEOMETRIE = {
    "cam1": dict(p_culot=(918.1, 994.0), p_nez=(920.8, 735.0), cote_libre="gauche", colonne_rail=(2, 14),
                 pointe_sur_rail=True),
    "cam2": dict(p_culot=(867.3, 960.0), p_nez=(883.3, 705.0), cote_libre="droite", colonne_rail=(-12, 12),
                 pointe_sur_rail=False),
}
REPERES = ("pointe", "arriere")

# Les trois repères le long de la fusée et leur distance à l'arrière du corps (m). La pointe en aluminium anodisé rouge
# mesure 57 mm ; « pointe blanche » est la fin de la peinture blanche.
HAUTEUR_REPERE = {"pointe": 2.290, "pointe blanche": 2.290 - 0.057, "arrière du corps": 0.0}
REPERE_AUTO = {"pointe": "pointe", "arriere": "arrière du corps"}   # seule la pointe est détectée automatiquement


class Pointages:
    """Positions pointées à la main, en px le long de l'axe de la fusée (même repère que `DetecteurFusee`, avant
    correction du tremblement), conservées en JSON : {"cam1": {"112": {"pointe": 662.3, "arriere": 515.0}}}."""

    def __init__(self, chemin=None):
        import json
        self.chemin = Path(chemin) if chemin else None
        self.donnees = {}
        if self.chemin and self.chemin.exists():
            self.donnees = json.loads(self.chemin.read_text(encoding="utf-8"))

    def valeur(self, cam, image, repere):
        return self.donnees.get(cam, {}).get(str(image), {}).get(repere)

    def pointer(self, cam, image, repere, s):
        import json
        if self.chemin and self.chemin.exists():        # relu avant chaque écriture : deux outils ouverts en même
            self.donnees = json.loads(self.chemin.read_text(encoding="utf-8"))   # temps ne s'effacent pas l'un l'autre
        entree = self.donnees.setdefault(cam, {}).setdefault(str(image), {})
        if s is None:
            entree.pop(repere, None)
            if not entree:
                self.donnees[cam].pop(str(image))
        else:
            entree[repere] = round(float(s), 2)
        self.enregistrer()

    def enregistrer(self):
        import json
        if self.chemin:
            self.chemin.write_text(json.dumps(self.donnees, indent=2, ensure_ascii=False, sort_keys=True),
                                   encoding="utf-8")

    def appliquer(self, cam, detection, reperes_manuels):
        """Remplace les mesures automatiques par les pointages manuels de la caméra. Colonnes `source_pointe` et
        `source_arriere` : « auto », « manuel » ou vide (repère non mesuré) ; colonnes `repere_pointe` et
        `repere_arriere` : le repère effectivement mesuré (voir HAUTEUR_REPERE). `reperes_manuels` : repère visé à la
        main, par exemple {"pointe": "pointe blanche", "arriere": "arrière du corps"} ; une fonction de la position pointée
        (px) est acceptée quand le repère visé dépend de l'endroit où se trouve la fusée."""
        d = detection.copy()
        for rep in REPERES:
            col = f"{rep}_px"
            d[f"source_{rep}"] = np.where(d[col].notna(), "auto", "")
            d[f"repere_{rep}"] = np.where(d[col].notna(), REPERE_AUTO[rep], "")
            for image, v in self.donnees.get(cam, {}).items():
                if rep in v and int(image) in d.index:
                    d.loc[int(image), col] = v[rep]
                    d.loc[int(image), f"source_{rep}"] = "manuel"
                    r = reperes_manuels[rep]
                    d.loc[int(image), f"repere_{rep}"] = r(v[rep]) if callable(r) else r
        d["longueur_px"] = d["pointe_px"] - d["arriere_px"]
        return d


class OutilPointage:
    """Pointage à la main de la pointe et de l'arrière de la fusée, image par image (backend `%matplotlib widget`).

    À gauche, la bande redressée entière (l'axe de la fusée vertical, la pointe vers le haut) : un clic y centre la
    loupe. À droite, la loupe : un clic y pointe le repère choisi (pointe ou arrière du corps), enregistré aussitôt
    dans le fichier JSON. L'arrière n'est pas détecté automatiquement : il ne se mesure que par pointage. Trait
    pointillé : pointe détectée automatiquement ; traits pleins : pointages manuels. Tant qu'un outil de la barre
    (zoom, déplacement) est actif, les clics ne pointent rien."""

    S = np.arange(-80.0, 1100.0, 0.5)
    W = np.arange(-35.0, 35.5, 0.5)

    def __init__(self, videos, fichier_pointages, detection=None, images=range(84, 136), hauteur_loupe=160.0):
        import cv2
        import ipywidgets as Wd
        import matplotlib.pyplot as plt
        self.pointages = Pointages(fichier_pointages)
        self.detection = detection
        self.images = list(images)
        self.hauteur = hauteur_loupe
        self.bandes, self.axes = {}, {}
        for cam, v in videos.items():                   # une lecture par caméra ; bandes RVB gardées en uint8
            g = GEOMETRIE[cam]
            pc, pn = np.asarray(g["p_culot"], float), np.asarray(g["p_nez"], float)
            axe = op.Axe(pc, (pn - pc) / np.linalg.norm(pn - pc))
            SS, WW = np.meshgrid(self.S, self.W, indexing="ij")
            X, Y = axe.vers_image(SS, WW)
            X, Y = X.astype(np.float32), Y.astype(np.float32)
            self.axes[cam], self.bandes[cam] = axe, {}
            for k, _, im in v.images(self.images[0], self.images[-1] + 1):
                b = cv2.remap(im, X, Y, cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT, borderValue=0)
                self.bandes[cam][k] = (np.clip(b[..., ::-1], 0, 1) * 255).astype(np.uint8)
        self.cam, self.k, self.repere = next(iter(videos)), self.images[0], "pointe"
        self.centre = None

        self.w_cam = Wd.ToggleButtons(options=list(videos), description="Caméra")
        self.w_image = Wd.IntSlider(min=self.images[0], max=self.images[-1], description="Image",
                                    continuous_update=False, layout=Wd.Layout(width="420px"))
        self.w_prec = Wd.Button(description="◀", layout=Wd.Layout(width="44px"))
        self.w_suiv = Wd.Button(description="▶", layout=Wd.Layout(width="44px"))
        self.w_manque = Wd.Button(description="Image suivante à compléter", layout=Wd.Layout(width="220px"))
        self.w_repere = Wd.ToggleButtons(options=[("Pointe", "pointe"), ("Arrière", "arriere")], description="Repère")
        self.w_effacer = Wd.Button(description="Effacer le pointage", button_style="warning")
        self.w_etat = Wd.HTML()
        self.w_cam.observe(lambda c: self._changer(cam=c["new"]), "value")
        self.w_image.observe(lambda c: self._changer(k=c["new"]), "value")
        self.w_repere.observe(lambda c: self._changer(repere=c["new"]), "value")
        self.w_prec.on_click(lambda _: self._pas(-1))
        self.w_suiv.on_click(lambda _: self._pas(+1))
        self.w_manque.on_click(lambda _: self._suivante_a_completer())
        self.w_effacer.on_click(lambda _: self._effacer())

        with plt.ioff():
            self.fig, (self.ax_vue, self.ax_loupe) = plt.subplots(
                1, 2, figsize=(9, 8), dpi=90, gridspec_kw=dict(width_ratios=[1, 2.2]))
        self.interactif = isinstance(self.fig.canvas, Wd.DOMWidget)
        if self.interactif:                             # backend ipympl : la figure est elle-même un widget
            self.fig.canvas.header_visible = False
            self.fig.canvas.footer_visible = False
            self.fig.canvas.mpl_connect("button_press_event", self._clic)
            self.sortie = self.fig.canvas
        else:
            self.sortie = Wd.Output()
        self._dessiner()

    # -- données
    def _auto(self, rep, k=None):
        if self.detection is None:
            return np.nan
        try:
            return float(self.detection.loc[(self.cam, self.k if k is None else k), f"{rep}_px"])
        except KeyError:
            return np.nan

    def _centre_defaut(self):
        """Milieu de la fusée : entre les deux repères connus, sinon à 100 px du seul repère connu."""
        v = {}
        for r in REPERES:
            m = self.pointages.valeur(self.cam, self.k, r)
            v[r] = m if m is not None else self._auto(r)
        if np.isfinite(v["pointe"]) and np.isfinite(v["arriere"]):
            return 0.5 * (v["pointe"] + v["arriere"])
        if np.isfinite(v["pointe"]):
            return v["pointe"] - 100.0
        if np.isfinite(v["arriere"]):
            return v["arriere"] + 100.0
        return 300.0

    # -- affichage
    def _dessiner(self):
        b = self.bandes[self.cam][self.k]
        ext = [self.W[0], self.W[-1], self.S[0], self.S[-1]]
        for ax in (self.ax_vue, self.ax_loupe):
            ax.clear()
            ax.imshow(b, origin="lower", extent=ext, aspect="auto", interpolation="nearest")
            for rep, coul in (("pointe", "red"), ("arriere", "cyan")):
                a, m = self._auto(rep), self.pointages.valeur(self.cam, self.k, rep)
                if np.isfinite(a):
                    ax.axhline(a, color=coul, lw=1, ls=":")
                if m is not None:
                    ax.axhline(m, color=coul, lw=1.6)
        c = self.centre if self.centre is not None else self._centre_defaut()
        self.ax_vue.axhspan(c - self.hauteur, c + self.hauteur, color="yellow", alpha=0.15)
        self.ax_vue.set_title("bande entière\n(clic : centre la loupe)", fontsize=9)
        self.ax_vue.set_xticks([])
        self.ax_loupe.set_ylim(c - self.hauteur, c + self.hauteur)
        self.ax_loupe.set_xlim(-25, 25)
        self.ax_loupe.set_ylabel("s le long de l'axe (px)")
        nom = "la pointe" if self.repere == "pointe" else "l'arrière du corps"
        self.ax_loupe.set_title(f"{self.cam}, image {self.k} : un clic pointe {nom}", fontsize=10)
        self.fig.canvas.draw_idle()
        morceaux = []
        for r in REPERES:
            a, m = self._auto(r), self.pointages.valeur(self.cam, self.k, r)
            morceaux.append(f"{r} : auto {a:.1f}" if np.isfinite(a) else f"{r} : auto —")
            morceaux[-1] += f", manuel {m:.1f}" if m is not None else ""
        self.w_etat.value = "<tt>" + " | ".join(morceaux) + "</tt>"
        if not self.interactif:
            from IPython.display import display
            self.sortie.clear_output(wait=True)
            with self.sortie:
                display(self.fig)

    # -- réactions
    def _changer(self, cam=None, k=None, repere=None):
        if cam is not None:
            self.cam = cam
        if k is not None:
            self.k = k
        if repere is not None:
            self.repere = repere
        else:
            self.centre = None
        self._dessiner()

    def _pas(self, d):
        self.w_image.value = int(np.clip(self.k + d, self.images[0], self.images[-1]))

    def _suivante_a_completer(self):
        for k in self.images:
            if k <= self.k:
                continue
            for r in REPERES:
                if self.pointages.valeur(self.cam, k, r) is None and not np.isfinite(self._auto(r, k)):
                    self.w_repere.value = r
                    self.w_image.value = k
                    return

    def _effacer(self):
        self.pointages.pointer(self.cam, self.k, self.repere, None)
        self._dessiner()

    def _clic(self, ev):
        barre = getattr(self.fig.canvas, "toolbar", None)
        if barre is not None and str(getattr(barre, "mode", "")) != "":
            return                                      # zoom ou déplacement en cours
        if ev.inaxes is self.ax_vue and ev.ydata is not None:
            self.centre = float(ev.ydata)
        elif ev.inaxes is self.ax_loupe and ev.ydata is not None:
            self.centre = float(np.mean(self.ax_loupe.get_ylim()))
            self.pointages.pointer(self.cam, self.k, self.repere, float(ev.ydata))
            if self.repere == "pointe":
                self.w_repere.value = "arriere"         # redessine
                return
        self._dessiner()

    @property
    def ui(self):
        import ipywidgets as Wd
        return Wd.VBox([Wd.HBox([self.w_cam, self.w_repere]),
                        Wd.HBox([self.w_prec, self.w_image, self.w_suiv, self.w_manque]),
                        Wd.HBox([self.w_effacer, self.w_etat]), self.sortie])

    def _ipython_display_(self):
        from IPython.display import display
        if not self.interactif:
            print("Backend non interactif : exécuter `%matplotlib widget` avant de créer l'outil pour pointer à la souris.")
        display(self.ui)


# --------------------------------------------------------------------------------------------
# Échelle le long de l'axe : objectif grand-angle et perspective
# --------------------------------------------------------------------------------------------

class EchelleAxe:
    """Loi qui donne la position réelle X (m, le long de la fusée, depuis l'arrière du corps au repos) d'un point de
    l'axe repéré à l'abscisse s (px) dans l'image.

    Deux effets se composent :
    - l'objectif grand-angle (« fisheye ») : un point vu sous l'angle θ par rapport à l'axe optique est imagé à la
      distance r = f·θ du centre de l'image (projection équidistante), au lieu de r = f·tan θ pour un objectif sans
      distorsion. On redresse chaque point : r_redressé = f·tan(r/f) ;
    - la perspective : sur l'image redressée, une droite de l'espace (l'axe de la fusée) est vue en perspective, et
      la position x (px) d'un point le long de son image est liée à sa position réelle X par une homographie de la
      droite, X = a (x − x0) / (1 + c (x − x0)), où x0 est l'image de l'arrière du corps au repos.
    Paramètres : f (px), a (m/px), c (1/px) et s0 (px, arrière du corps au repos), ajustés de sorte que la distance
    réelle entre les deux repères pointés sur chaque image soit la distance connue sur la fusée. L'axe redressé est
    supposé rester droit, ce qui est exact pour une droite passant par le centre de l'image et très proche de la
    réalité ici (l'axe passe à quelques dizaines de pixels du centre)."""

    def __init__(self, p_culot, p_nez, centre=(960.0, 720.0)):
        self.pc, self.pn = np.asarray(p_culot, float), np.asarray(p_nez, float)
        self.u = (self.pn - self.pc) / np.linalg.norm(self.pn - self.pc)
        self.centre = np.asarray(centre, float)
        self.p = None

    def _redresse(self, s, f):
        P = self.pc[None, :] + np.outer(np.atleast_1d(np.asarray(s, float)), self.u) - self.centre
        r = np.hypot(P[:, 0], P[:, 1])
        ru = f * np.tan(np.clip(r / f, 0, 1.5))
        Q = P * (ru / np.maximum(r, 1e-9))[:, None]
        return (Q - (self.pc - self.centre)) @ self.u

    def _X(self, s, p):
        f, a, c, s0 = p
        x, x0 = self._redresse(s, f), self._redresse([s0], f)[0]
        return a * (x - x0) / (1 + c * (x - x0))

    def X(self, s):
        """Position réelle (m) des points d'abscisse s (px)."""
        return self._X(s, self.p)

    def echelle(self, s, ds=0.5):
        """Échelle locale dX/ds (m/px)."""
        s = np.asarray(s, float)
        return (self.X(s + ds) - self.X(s - ds)) / (2 * ds)

    def ajuster(self, s_tete, s_arriere, longueur, repos):
        """s_tete, s_arriere : positions (px) des deux repères sur chaque image ; longueur : distance réelle entre eux
        (m) ; repos : booléens, images où la fusée est au repos (son arrière y est en X = 0)."""
        from scipy.optimize import least_squares
        s_tete, s_arriere, longueur = (np.asarray(v, float) for v in (s_tete, s_arriere, longueur))
        repos = np.asarray(repos, bool)

        def residus(p):
            return np.r_[self._X(s_tete, p) - self._X(s_arriere, p) - longueur, self._X(s_arriere[repos], p)]
        r = least_squares(residus, [1000.0, 0.008, 0.0, float(np.median(s_arriere[repos]))],
                          bounds=([300, 1e-4, -0.01, -30], [5000, 0.1, 0.01, 30]))
        self.p = r.x
        n = len(s_tete)
        self.residus = r.fun[:n]
        ddl = max(len(r.fun) - len(r.x), 1)
        s2 = float(np.sum(r.fun ** 2) / ddl)
        self.cov = np.linalg.inv(r.jac.T @ r.jac) * s2
        self.rms = float(np.sqrt(np.mean(self.residus ** 2)))
        return self

    def incertitude_X(self, s):
        """Incertitude (m) sur X(s) due aux paramètres ajustés (propagation linéaire de la covariance)."""
        s = np.atleast_1d(np.asarray(s, float))
        J = np.empty((len(s), 4))
        for i in range(4):
            h = np.zeros(4); h[i] = 1e-6 * max(abs(self.p[i]), 1e-3)
            J[:, i] = (self._X(s, self.p + h) - self._X(s, self.p - h)) / (2 * h[i])
        return np.sqrt(np.einsum("ij,jk,ik->i", J, self.cov, J))
