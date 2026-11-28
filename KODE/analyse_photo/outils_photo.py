"""Outils de l'étude photographique du décollage de SP-02.

Métadonnées (EXIF standard + MakerNote Panasonic), cadence de la rafale, optique,
chargement orienté et correction de la brume (images au sol et images de ciel).
"""
from __future__ import annotations

import struct
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import cv2
import numpy as np
import pandas as pd
from PIL import Image, ImageOps
from scipy.ndimage import median_filter
from scipy.optimize import least_squares

# --------------------------------------------------------------------------------------------
# Métadonnées
# --------------------------------------------------------------------------------------------

IFD_EXIF = 0x8769
_ORIENTATION, _MAKERNOTE = 0x0112, 0x927C

# Balises Panasonic utiles ici (numérotation d'ExifTool).
_BALISES_PANASONIC = {
    0x0001: "qualite_image",        # 2 = JPEG fin, 7 = RAW
    0x001A: "stabilisation",
    0x0029: "t_allumage_cs",        # temps depuis la mise sous tension, en 1/100 s
    0x002B: "rang_rafale",          # SequenceNumber : 1, 2, 3… dans une rafale
    0x004D: "point_af",             # position du collimateur AF (fractions de l'image capteur)
    0x0077: "cadence_nominale",     # BurstSpeed, images/s
    0x009F: "obturateur",           # 0 = mécanique
}
_TAILLES = {1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 6: 1, 7: 1, 8: 2, 9: 4, 10: 8, 11: 4, 12: 8}


def _makernote_panasonic(chemin: Path) -> dict:
    """Décode l'IFD de la MakerNote Panasonic (décalages relatifs à l'en-tête TIFF de l'EXIF)."""
    data = chemin.read_bytes()[:200_000]
    tiff = data[data.find(b"Exif\x00\x00") + 6:]
    mn = tiff.find(b"Panasonic\x00\x00\x00")
    if mn < 0:
        return {}
    bo = "<" if tiff[:2] == b"II" else ">"
    p = mn + 12
    n = struct.unpack(bo + "H", tiff[p:p + 2])[0]
    sortie = {}
    for k in range(n):
        e = tiff[p + 2 + 12 * k: p + 14 + 12 * k]
        balise, typ, cnt = struct.unpack(bo + "HHI", e[:8])
        if balise not in _BALISES_PANASONIC:
            continue
        taille = _TAILLES.get(typ, 1) * cnt
        brut = e[8:12] if taille <= 4 else tiff[struct.unpack(bo + "I", e[8:12])[0]:][:taille]
        if typ in (3, 4, 8, 9):
            f = {3: "H", 4: "I", 8: "h", 9: "i"}[typ]
            val = struct.unpack(bo + f * cnt, brut[:_TAILLES[typ] * cnt])
            val = val[0] if cnt == 1 else val
        elif typ in (5, 10):
            v = struct.unpack(bo + ("I" if typ == 5 else "i") * 2 * cnt, brut)
            val = tuple(v[2 * j] / v[2 * j + 1] for j in range(cnt))
        else:
            val = brut
        sortie[_BALISES_PANASONIC[balise]] = val
    return sortie


def lire_metadonnees(chemin: Path) -> dict:
    """Métadonnées utiles d'une photo : EXIF standard et MakerNote Panasonic."""
    with Image.open(chemin) as im:
        ex = im.getexif()
        sub = ex.get_ifd(IFD_EXIF)
    heure = datetime.strptime(sub[36867], "%Y:%m:%d %H:%M:%S")
    sous_sec = sub.get(37521, "0").strip() or "0"
    heure = heure.replace(microsecond=int(sous_sec.ljust(6, "0")[:6]))
    mn = _makernote_panasonic(chemin)
    af = mn.get("point_af", (np.nan, np.nan))
    return {
        "numero": int(chemin.stem[-4:]),
        "fichier": chemin.name,
        "heure": heure,
        "rang_rafale": mn.get("rang_rafale"),
        "t_allumage_s": mn.get("t_allumage_cs", np.nan) / 100,
        "pose_ms": float(sub[33434]) * 1000,
        "ouverture": float(sub[33437]),
        "iso": sub.get(34855),
        "focale_mm": float(sub[37386]),
        "focale_35mm": sub.get(41989),
        "largeur_px": sub.get(40962),
        "hauteur_px": sub.get(40963),
        "orientation": ex.get(_ORIENTATION, 1),
        "af_x": af[0],
        "af_y": af[1],
        "obturateur": {0: "mécanique"}.get(mn.get("obturateur"), mn.get("obturateur")),
        "qualite": {2: "JPEG fin", 7: "RAW"}.get(mn.get("qualite_image"), mn.get("qualite_image")),
        "appareil": f"{ex.get(0x010F, '')} {ex.get(0x0110, '')}".strip(),
    }


def inventaire(dossier: Path) -> pd.DataFrame:
    """Tableau des métadonnées de toutes les photos d'un dossier, indexé par numéro."""
    fichiers = sorted(p for p in dossier.iterdir() if p.suffix.lower() in (".jpg", ".jpeg"))
    df = pd.DataFrame([lire_metadonnees(p) for p in fichiers]).set_index("numero")
    df["t_s"] = (df["heure"] - df["heure"].iloc[0]).dt.total_seconds()
    return df


@dataclass
class Cadence:
    periode_ms: float
    t0_ms: float
    residus_ms: np.ndarray

    @property
    def frequence(self) -> float:
        return 1000 / self.periode_ms


def ajuster_cadence(t_ms: np.ndarray) -> Cadence:
    """Droite des moindres carrés t_i = t0 + i·T sur les horodatages d'une rafale."""
    t_ms = np.asarray(t_ms, float)
    i = np.arange(len(t_ms))
    T, t0 = np.polyfit(i, t_ms, 1)
    return Cadence(T, t0, t_ms - (t0 + i * T))


def optique(focale_mm: float, focale_35mm: float, largeur_px: int, hauteur_px: int) -> dict:
    """Capteur, pas pixel et angle vu par un pixel, déduits de la focale réelle et de l'équivalent 24×36.

    Le facteur de recadrage est le rapport des deux focales ; la diagonale du capteur vaut celle du
    24×36 (43,27 mm) divisée par ce facteur, répartie selon le format de l'image.
    """
    recadrage = focale_35mm / focale_mm
    diag = 43.27 / recadrage
    d_px = np.hypot(largeur_px, hauteur_px)
    pas = diag / d_px                                    # mm par pixel sur le capteur
    ifov = pas / focale_mm                               # rad par pixel
    return {
        "facteur de recadrage": recadrage,
        "capteur (mm)": (largeur_px * pas, hauteur_px * pas),
        "pas pixel (µm)": pas * 1e3,
        "angle par pixel (µrad)": ifov * 1e6,
        "champ (°)": (np.degrees(largeur_px * ifov), np.degrees(hauteur_px * ifov)),
    }


# --------------------------------------------------------------------------------------------
# Chargement
# --------------------------------------------------------------------------------------------

_ROTATIONS = {3: cv2.ROTATE_180, 6: cv2.ROTATE_90_CLOCKWISE, 8: cv2.ROTATE_90_COUNTERCLOCKWISE}


def charger(chemin: Path, echelle: float = 1.0) -> np.ndarray:
    """Image BGR float32 dans [0, 1], redressée selon l'orientation EXIF, éventuellement réduite."""
    brut = cv2.imdecode(np.fromfile(chemin, np.uint8), cv2.IMREAD_COLOR | cv2.IMREAD_IGNORE_ORIENTATION)
    with Image.open(chemin) as im:
        orientation = im.getexif().get(_ORIENTATION, 1)
    if orientation in _ROTATIONS:
        brut = cv2.rotate(brut, _ROTATIONS[orientation])
    if echelle != 1.0:
        brut = cv2.resize(brut, None, fx=echelle, fy=echelle, interpolation=cv2.INTER_AREA)
    return brut.astype(np.float32) / 255.0


def vignette(chemin: Path, largeur: int = 300) -> np.ndarray:
    """Vignette RGB uint8 redressée, décodée en basse résolution (rapide)."""
    with Image.open(chemin) as im:
        im.draft("RGB", (im.width // 8, im.height // 8))
        im = ImageOps.exif_transpose(im).convert("RGB")
        im.thumbnail((largeur, 4 * largeur))
        return np.asarray(im)


def rgb(im: np.ndarray) -> np.ndarray:
    """BGR float [0, 1] -> RGB pour l'affichage matplotlib."""
    return np.clip(im[..., ::-1], 0, 1)


def planche_contact(chemins: list[Path], titres: list[str], couleurs: list | None = None,
                    ncol: int = 8, largeur: int = 200, taille_titre: float = 8):
    """Planche contact matplotlib des images, une vignette par case."""
    import matplotlib.pyplot as plt
    nlig = -(-len(chemins) // ncol)
    fig, axs = plt.subplots(nlig, ncol, figsize=(1.55 * ncol, 2.15 * nlig), layout="constrained",
                            squeeze=False)
    for k, ax in enumerate(axs.flat):
        ax.set_axis_off()
        if k < len(chemins):
            ax.imshow(vignette(chemins[k], largeur))
            ax.set_title(titres[k], fontsize=taille_titre, color=couleurs[k] if couleurs else "k")
    return fig


# --------------------------------------------------------------------------------------------
# Correction des images au sol : modèle de brume à transmission uniforme
# --------------------------------------------------------------------------------------------

@dataclass
class Niveaux:
    noir: np.ndarray        # BGR, dans [0, 1]
    blanc: np.ndarray       # BGR, dans [0, 1]
    gamma: float = 0.85
    saturation: float = 1.35


def estimer_niveaux(images: list[np.ndarray], p_noir: float = 0.5, p_blanc: float = 99.7,
                    **kw) -> Niveaux:
    """Points noir et blanc par canal, communs à toutes les images (centiles des pixels réunis)."""
    px = np.concatenate([im.reshape(-1, 3) for im in images])
    return Niveaux(np.percentile(px, p_noir, axis=0), np.percentile(px, p_blanc, axis=0), **kw)


def corriger_sol(im: np.ndarray, n: Niveaux) -> np.ndarray:
    """J = ((I - noir) / (blanc - noir))^gamma par canal, puis saturation × n.saturation."""
    noir, blanc = np.float32(n.noir), np.float32(n.blanc)      # float32 : 5× plus rapide qu'en float64
    j = cv2.pow(np.clip((im - noir) / (blanc - noir), 0, 1), n.gamma)
    hsv = cv2.cvtColor(j, cv2.COLOR_BGR2HSV)
    hsv[..., 1] = np.clip(hsv[..., 1] * n.saturation, 0, 1)
    return cv2.cvtColor(hsv, cv2.COLOR_HSV2BGR)


# --------------------------------------------------------------------------------------------
# Correction des images de ciel : champ plat puis étirement de la luminance
# --------------------------------------------------------------------------------------------

def fond_lisse(canal: np.ndarray, reduction: int = 16, taille_mediane: int = 21,
               sigma: float = 6.0) -> np.ndarray:
    """Fond lentement variable d'un canal : médiane en basse résolution (rejette la fusée et son
    sillage, fins), lissée puis remise à la taille d'origine."""
    h, w = canal.shape
    petit = cv2.resize(canal, (max(w // reduction, 1), max(h // reduction, 1)), interpolation=cv2.INTER_AREA)
    petit = median_filter(petit, size=taille_mediane, mode="nearest")
    petit = cv2.GaussianBlur(petit, (0, 0), sigma)
    return cv2.resize(petit, (w, h), interpolation=cv2.INTER_CUBIC)


@dataclass
class ParamsCiel:
    gain: float                 # amplification de l'écart relatif de luminance au fond
    niveau_ciel: float = 0.88   # luminance de sortie du ciel (0-1)
    gain_chroma: float = 2.0
    sigma_lum_px: float = 1.5   # lissage du grain de luminance (pixels pleine résolution)
    sigma_chroma_px: float = 3.0


def _rapport_lum(im: np.ndarray, sigma_px: float):
    lab = cv2.cvtColor(im.astype(np.float32), cv2.COLOR_BGR2LAB)
    r = lab[..., 0] / np.maximum(fond_lisse(lab[..., 0]), 1e-3)
    if sigma_px > 0:
        r = cv2.GaussianBlur(r, (0, 0), sigma_px)
    return lab, r


def estimer_ciel(images: list[np.ndarray], echelle: float, sombre: float = 0.10,
                 centile: float = 0.02, **kw) -> ParamsCiel:
    """Gain commun aux images de ciel : les pixels les plus sombres (centile) sortent à `sombre`."""
    p = ParamsCiel(gain=1.0, **kw)
    r = np.concatenate([_rapport_lum(im, p.sigma_lum_px * echelle)[1].ravel() for im in images])
    p.gain = (p.niveau_ciel - sombre) / (1 - np.percentile(r, centile))
    return p


def corriger_ciel(im: np.ndarray, p: ParamsCiel, echelle: float = 1.0) -> np.ndarray:
    """Divise la luminance par le fond (supprime le vignetage), amplifie l'écart au fond avec une
    épaule douce pour les hautes lumières (flamme), et neutralise la dominante de couleur du ciel."""
    lab, r = _rapport_lum(im, p.sigma_lum_px * echelle)
    x = np.float32(p.gain) * (r - 1)
    s = np.float32(p.niveau_ciel)
    lum = np.where(x < 0, s + x, s + (1 - s) * np.tanh(x / (1 - s)))
    sortie = np.empty_like(lab)
    sortie[..., 0] = np.clip(lum, 0, 1) * 100
    for c in (1, 2):
        ch = (lab[..., c] - fond_lisse(lab[..., c])) * np.float32(p.gain_chroma)
        sortie[..., c] = cv2.GaussianBlur(ch, (0, 0), max(p.sigma_chroma_px * echelle, 0.5))
    return np.clip(cv2.cvtColor(sortie, cv2.COLOR_LAB2BGR), 0, 1)


# --------------------------------------------------------------------------------------------
# Recalage : transformation rigide (rotation + translation) de chaque image vers la référence
# --------------------------------------------------------------------------------------------

def luminance(im: np.ndarray) -> np.ndarray:
    """Luminance float32 d'une image BGR float."""
    return cv2.cvtColor(im.astype(np.float32), cv2.COLOR_BGR2GRAY)


def passe_bande(lum: np.ndarray, s1: float = 1.0, s2: float = 10.0) -> np.ndarray:
    """Différence de gaussiennes normalisée par l'écart-type local, en uint8.

    Garde la texture d'échelle intermédiaire (cimes, herbes, rampe), retire le bruit fin et les variations
    lentes (voile de brume), et égalise le contraste entre zones sombres (forêt) et claires (prairie)."""
    b = cv2.GaussianBlur(lum, (0, 0), s1) - cv2.GaussianBlur(lum, (0, 0), s2)
    sd = np.sqrt(cv2.GaussianBlur(b * b, (0, 0), 3 * s2)) + 1e-4
    return np.clip(b / sd * 40 + 128, 0, 255).astype(np.uint8)


def _rigide(src: np.ndarray, dst: np.ndarray) -> np.ndarray:
    """Rotation + translation des moindres carrés envoyant src sur dst (Kabsch 2D)."""
    cs, cd = src.mean(0), dst.mean(0)
    H = (src - cs).T @ (dst - cd)
    a = np.arctan2(H[0, 1] - H[1, 0], H[0, 0] + H[1, 1])
    R = np.array([[np.cos(a), -np.sin(a)], [np.sin(a), np.cos(a)]])
    return np.hstack([R, (cd - R @ cs)[:, None]])


def _echelle_libre(src: np.ndarray, dst: np.ndarray) -> float:
    """Facteur d'échelle de la similitude des moindres carrés (Umeyama) : contrôle du modèle rigide."""
    s0, d0 = src - src.mean(0), dst - dst.mean(0)
    H = s0.T @ d0
    return np.hypot(H[0, 0] + H[1, 1], H[0, 1] - H[1, 0]) / (s0 ** 2).sum()


def _appliquer(M: np.ndarray, p: np.ndarray) -> np.ndarray:
    return p @ M[:, :2].T + M[:, 2]


def _ransac_rigide(src, dst, seuil, iterations=3000, graine=0):
    """RANSAC à deux points pour une transformation rigide, puis moindres carrés sur les inliers."""
    rng = np.random.default_rng(graine)
    meilleurs = np.zeros(len(src), bool)
    for _ in range(iterations):
        i = rng.choice(len(src), 2, replace=False)
        if np.hypot(*(src[i[0]] - src[i[1]])) < 20:
            continue
        inl = np.hypot(*(_appliquer(_rigide(src[i], dst[i]), src) - dst).T) < seuil
        if inl.sum() > meilleurs.sum():
            meilleurs = inl
    return _rigide(src[meilleurs], dst[meilleurs]), meilleurs


@dataclass
class Recalage:
    """Transformation d'une image vers la référence, en pixels pleine résolution : p_ref = M · [p, 1]."""
    numero: int
    M: np.ndarray
    n_points: int            # correspondances retenues (fond fixe)
    rms_px: float            # écart quadratique moyen des correspondances au modèle
    sigma_t_px: float        # incertitude statistique sur la translation
    echelle_libre: float     # facteur d'échelle si on le laisse libre (≈ 1 si le modèle rigide est juste)
    part_masquee: float      # fraction de l'image exclue (fumée, fusée, bord)
    largeur_pleine: int      # largeur des images en pleine résolution
    masque: np.ndarray | None = None   # zones changées, en coordonnées de la référence (basse résolution)

    @property
    def tx(self) -> float:
        return self.M[0, 2]

    @property
    def ty(self) -> float:
        return self.M[1, 2]

    @property
    def rotation_mrad(self) -> float:
        return 1000 * np.arctan2(self.M[1, 0], self.M[0, 0])

    @classmethod
    def identite(cls, numero: int, largeur_pleine: int) -> "Recalage":
        """Recalage de la référence sur elle-même."""
        return cls(numero, np.eye(2, 3), 0, 0.0, 0.0, 1.0, 0.0, largeur_pleine)

    def redresser(self, im: np.ndarray) -> np.ndarray:
        """Image ramenée dans le repère de la référence, à la résolution de `im` (pleine ou réduite)."""
        h, w = im.shape[:2]
        M = self.M.copy()
        M[:, 2] *= w / self.largeur_pleine
        return cv2.warpAffine(im, M, (w, h), flags=cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT)


class Recaleur:
    """Recale des images sur une référence, en deux passes :

    1. points SIFT sur l'image passe-bande réduite, appariés à ceux de la référence, puis RANSAC rigide ;
    2. masque des zones qui ont changé (fumée, flamme, fusée) par différence avec la référence une fois
       l'image grossièrement recalée, et nouvel ajustement sur les seuls points du fond fixe."""

    def __init__(self, lum_ref: np.ndarray, echelle: float = 0.25, seuil_px: float = 4.0,
                 seuil_changement: float = 0.15, n_points: int = 8000):
        """`seuil_px` : tolérance RANSAC en pixels pleine résolution (1 px dans l'image réduite au 1/4) ;
        `seuil_changement` : écart de luminance (0-1, image corrigée) au-delà duquel une zone est exclue."""
        self.echelle, self.seuil_px, self.seuil_changement = echelle, seuil_px, seuil_changement
        self.largeur_pleine = lum_ref.shape[1]
        self._sift = cv2.SIFT_create(nfeatures=n_points, contrastThreshold=0.02)
        self._flann = cv2.FlannBasedMatcher({"algorithm": 1, "trees": 5}, {"checks": 64})
        self.lum_ref = self._reduire(lum_ref)
        self._kp_ref, self._desc_ref = self._sift.detectAndCompute(passe_bande(self.lum_ref), None)

    N_MIN = 30   # en dessous, le fond fixe est trop pauvre pour un recalage fiable

    def _reduire(self, lum):
        return cv2.resize(lum, None, fx=self.echelle, fy=self.echelle, interpolation=cv2.INTER_AREA)

    @property
    def points_ref(self) -> np.ndarray:
        """Points SIFT de la référence, dans l'image réduite."""
        return np.float32([k.pt for k in self._kp_ref])

    def recaler(self, lum: np.ndarray, numero: int = -1) -> Recalage:
        e = self.echelle
        petit = self._reduire(lum)
        h, w = self.lum_ref.shape
        kp, desc = self._sift.detectAndCompute(passe_bande(petit), None)
        bons = [a for a, b in self._flann.knnMatch(desc, self._desc_ref, k=2) if a.distance < 0.8 * b.distance]
        src = np.float32([kp[a.queryIdx].pt for a in bons])
        dst = np.float32([self._kp_ref[a.trainIdx].pt for a in bons])
        if len(bons) < self.N_MIN:
            raise ValueError(f"image {numero} : {len(bons)} correspondances, recalage impossible")
        # passe 1 : tous les points
        M0, _ = _ransac_rigide(src, dst, self.seuil_px * e)
        # masque des changements forts, dans le repère de la référence
        redresse = cv2.warpAffine(petit, M0, (w, h), borderValue=-1)
        diff = np.where(redresse < 0, 1.0, np.abs(redresse - self.lum_ref)).astype(np.float32)
        masque = cv2.GaussianBlur(diff, (0, 0), 4) > self.seuil_changement
        masque = cv2.dilate(masque.astype(np.uint8), np.ones((31, 31), np.uint8)).astype(bool)
        xi = np.clip(dst[:, 0].astype(int), 0, w - 1)
        yi = np.clip(dst[:, 1].astype(int), 0, h - 1)
        fond = ~masque[yi, xi]
        if fond.sum() < self.N_MIN:
            raise ValueError(f"image {numero} : {fond.sum()} points sur le fond fixe, recalage impossible")
        # passe 2 : points du fond fixe seulement
        M, inl = _ransac_rigide(src[fond], dst[fond], self.seuil_px * e)
        if inl.sum() < self.N_MIN:
            raise ValueError(f"image {numero} : {inl.sum()} points cohérents, recalage impossible")
        s, q = src[fond][inl], dst[fond][inl]
        r = (_appliquer(M, s) - q) / e
        rms = float(np.sqrt((r ** 2).sum(1).mean()))
        M_plein = M.copy()
        M_plein[:, 2] /= e
        return Recalage(numero, M_plein, int(inl.sum()), rms, rms / np.sqrt(2 * inl.sum()),
                        float(_echelle_libre(s, q)), float(masque.mean()), self.largeur_pleine, masque)


def recalages_en_tableau(recalages: list[Recalage]) -> pd.DataFrame:
    """Tableau des recalages (pleine résolution), indexé par numéro d'image."""
    return pd.DataFrame([{
        "numero": r.numero, "tx_px": r.tx, "ty_px": r.ty, "rotation_mrad": r.rotation_mrad,
        "n_points": r.n_points, "rms_px": r.rms_px, "sigma_t_px": r.sigma_t_px,
        "echelle_libre_m1_e4": 1e4 * (r.echelle_libre - 1), "part_masquee": r.part_masquee,
        "m00": r.M[0, 0], "m01": r.M[0, 1], "m02": r.M[0, 2], "m10": r.M[1, 0], "m11": r.M[1, 1], "m12": r.M[1, 2],
    } for r in recalages]).set_index("numero")


# --------------------------------------------------------------------------------------------
# Détection de la fusée : profil de couverture le long de son axe, ajusté par un gabarit flouté
# --------------------------------------------------------------------------------------------

def luminance_lineaire(im: np.ndarray) -> np.ndarray:
    """Luminance en lumière linéaire (sRGB décodé) d'une image BGR float [0, 1].

    Le flou de mouvement et le voile de brume sont des sommes de lumière : ils ne sont additifs qu'en lumière
    linéaire, pas dans les niveaux JPEG, codés avec un gamma."""
    lin = np.where(im <= 0.04045, im / 12.92, ((im + 0.055) / 1.055) ** 2.4).astype(np.float32)
    return 0.2126 * lin[..., 2] + 0.7152 * lin[..., 1] + 0.0722 * lin[..., 0]


@dataclass
class Axe:
    """Repère lié à la rampe, dans le repère de l'image de référence : origine `P0` (nez au repos), `u` unitaire
    vers le haut le long de la fusée, `n` unitaire perpendiculaire (vers la droite de l'image)."""
    P0: np.ndarray
    u: np.ndarray

    @property
    def n(self) -> np.ndarray:
        return np.array([-self.u[1], self.u[0]])

    def vers_image(self, s, w):
        """Coordonnées (x, y) dans la référence du point d'abscisse s et d'écart w."""
        s, w = np.asarray(s, float), np.asarray(w, float)
        return self.P0[0] + s * self.u[0] + w * self.n[0], self.P0[1] + s * self.u[1] + w * self.n[1]

    def bande(self, lum: np.ndarray, M: np.ndarray, s: np.ndarray, w: np.ndarray) -> np.ndarray:
        """Bande redressée [s, w] prélevée dans l'image `lum` (non recalée) de recalage `M` (image -> réf)."""
        SS, WW = np.meshgrid(s, w, indexing="ij")
        X, Y = self.vers_image(SS, WW)
        Mi = cv2.invertAffineTransform(M)
        xi = Mi[0, 0] * X + Mi[0, 1] * Y + Mi[0, 2]
        yi = Mi[1, 0] * X + Mi[1, 1] * Y + Mi[1, 2]
        return cv2.remap(lum, xi.astype(np.float32), yi.astype(np.float32), cv2.INTER_LINEAR,
                         borderMode=cv2.BORDER_CONSTANT, borderValue=np.nan)


@dataclass
class MesureNez:
    numero: int
    d: float                 # déplacement du nez le long de l'axe depuis le repos, au milieu de la pose (px)
    sigma_d: float           # incertitude retenue (px)
    b: float                 # longueur de flou ajustée (px), paramètre de nuisance
    w: float                 # écart latéral du nez par rapport à sa position au repos (px)
    pente_mrad: float        # inclinaison de la fusée par rapport à sa position au repos
    d_nez: float             # ajustement restreint au nez
    d_ailerons: float        # ajustement restreint au jeu d'ailerons du 2e étage
    rms: float               # écart moyen du profil au modèle
    A: np.ndarray | None = None
    modele: np.ndarray | None = None


class Detecteur:
    """Mesure la position du nez dans chaque image recalée.

    Profil de couverture : sur chaque rangée perpendiculaire à l'axe, α = (I − B)/(R − B) est la part de chaque
    pixel couverte par la fusée (I : image, B : fond, R : luminance de la fusée), et A(s) = Σ α. Le profil
    des images immobiles sert de gabarit T ; dans une image en mouvement, la fusée occupe pendant la pose toutes
    les positions d'un segment de longueur b, d'où le modèle A(s) = k·(T ⊛ boîte_b)(s − d) + c, dont le
    paramètre d est la position au milieu de la pose."""

    S = np.arange(-750.0, 3500.0)          # abscisses le long de l'axe (px)
    W = np.arange(-80.0, 81.0)             # écarts latéraux (px)
    FENETRE = (-420.0, 200.0)              # fenêtre d'ajustement autour du nez
    SOUS_FENETRES = {"nez": (-60.0, 200.0), "ailerons": (-390.0, -260.0)}   # ailerons du 2e étage
    DEMI_LARGEUR = 17                      # demi-largeur de la fenêtre transversale (fusée ≈ 24 px)
    MARGE = (22.0, 40.0)                   # marge de fond latérale, à droite de la fusée (le pylône est à gauche)
    SIGMA_MIN = 0.8                        # dispersion mesurée sur les images immobiles 233-239 (px)

    def __init__(self, axe: Axe, ref: np.ndarray, statiques: list[np.ndarray]):
        """`ref` et `statiques` : bandes (lumière linéaire) de la référence et des images où la fusée est immobile."""
        self.axe, self.ref = axe, ref
        s = self.S
        self.C_corps = float(np.nanmedian(self._contraste(ref)[(s > -260) & (s < -120)]))
        # position latérale au repos, mesurée comme dans les images en mouvement
        self.w_repos, self.pente_repos = self._lateral(ref, self._fond(ref, avec_ref=False), 0.0, 0.0)
        profils = [self._profil(b, self._fond(b, avec_ref=False), 0.0, self.w_repos, self.pente_repos)
                   for b in statiques]
        self.T = np.mean(profils, axis=0)
        self._CT = np.concatenate([[0.0], np.cumsum(self.T)])
        self._bords = np.concatenate([s - 0.5, [s[-1] + 0.5]])
        # pointe au repos : passage du gabarit à mi-hauteur du corps, près de l'origine
        moitie = 0.5 * np.median(self.T[(s > -260) & (s < -120)])
        i = np.where((self.T[:-1] >= moitie) & (self.T[1:] < moitie) & (np.abs(s[:-1]) < 60))[0][-1]
        self.s_pointe = float(s[i] + (self.T[i] - moitie) / (self.T[i] - self.T[i + 1]))

    # -- briques
    def _iw(self, a, b):
        return (self.W >= a) & (self.W <= b)

    def _contraste(self, bande):
        fond = np.nanmedian(bande[:, self._iw(*self.MARGE)], axis=1)
        return np.nanmean(bande[:, self._iw(-6, 6)], axis=1) - fond

    def _fond(self, bande, avec_ref=True):
        """Fond : l'image de référence là où elle ne montre pas encore la fusée (au-dessus du nez au repos),
        sinon le niveau de la marge latérale droite de chaque rangée."""
        B = np.repeat(np.nanmedian(bande[:, self._iw(*self.MARGE)], axis=1)[:, None], len(self.W), 1)
        if avec_ref:
            dessus = self.S > 15
            B[dessus] = self.ref[dessus]
        return B

    def _profil(self, bande, B, s_nez, w0, pente):
        """A(s) : somme de α dans une fenêtre transversale qui suit la fusée (centre w0, inclinaison `pente`)."""
        s = self.S
        corps = (s > s_nez - 250) & (s < s_nez - 130)
        centre = w0 + pente * (s - s_nez)
        coeur = np.abs(self.W[None, :] - centre[:, None]) <= 5
        R = np.nanmedian(np.where(coeur, bande, np.nan)[corps])
        alpha = np.clip((bande - B) / (R - B), -0.5, 1.5)
        dans = np.abs(self.W[None, :] - centre[:, None]) <= self.DEMI_LARGEUR
        return np.nansum(np.where(dans, alpha, 0.0), axis=1)

    def _gabarit_flou(self, x, b):
        return (np.interp(x + b / 2, self._bords, self._CT) - np.interp(x - b / 2, self._bords, self._CT)) / b

    def _ajuster(self, A, d0, b0, fen):
        s = self.S
        sel = (s >= d0 + fen[0]) & (s <= d0 + fen[1])
        xs, ys = s[sel], A[sel]

        def residus(p):
            d, b, k, c = p
            return k * self._gabarit_flou(xs - d, b) + c - ys

        meilleur = None
        for bi in sorted({b0, 1.0, 40.0, 100.0, 180.0}):
            r = least_squares(residus, [d0, max(bi, 0.3), 1.0, 0.0], x_scale=[5, 10, 0.05, 0.5],
                              bounds=([d0 - 300, 0.2, 0.5, -10], [d0 + 300, 400, 2.0, 10]))
            if meilleur is None or r.cost < meilleur.cost:
                meilleur = r
        J = meilleur.jac
        libres = [0, 2, 3] if meilleur.x[1] < 5.0 else [0, 1, 2, 3]   # flou non résolu : paramètre figé
        cov = np.linalg.inv(J[:, libres].T @ J[:, libres]) * (2 * meilleur.cost / max(len(ys) - 4, 1))
        err = np.full(4, np.nan)
        err[libres] = np.sqrt(np.diag(cov))
        return meilleur.x, err, float(np.sqrt(2 * meilleur.cost / len(ys)))

    # -- détection grossière et position latérale
    def _grossier(self, bande):
        """Nez grossier : rangée la plus haute où la différence avec la référence dépasse la moitié du contraste
        de la fusée, cherchée sur toute la largeur de la bande. Renvoie (s, w) ou (0, 0) si rien n'a bougé."""
        s = self.S
        D = cv2.GaussianBlur(np.nan_to_num(bande - self.ref).astype(np.float32), (0, 0), 3)
        D[s <= 15] = 0
        ligne = D.max(axis=1)
        ok = np.where(ligne > 0.5 * self.C_corps)[0]
        if len(ok) == 0:
            return 0.0, 0.0
        i = ok.max()
        return float(s[i]), float(self.W[np.argmax(D[i])])

    def _lateral(self, bande, B, s_nez, w_guess):
        """Centre de la fusée rangée par rangée sur le corps, puis droite w = w0 + pente·(s − s_nez)."""
        s = self.S
        rangs = np.where((s > s_nez - 260) & (s < s_nez - 60))[0]
        sel = self._iw(w_guess - 25, w_guess + 25)
        x = (bande - B)[rangs][:, sel]
        x = np.clip(np.nan_to_num(x), 0, None)
        poids = x.sum(axis=1)
        ok = poids > 0.3 * np.median(poids)
        cent = (x * self.W[sel]).sum(axis=1)[ok] / poids[ok]
        pente, w0 = np.polyfit(s[rangs][ok] - s_nez, cent, 1)
        return float(w0), float(pente)

    # -- mesure
    def mesurer(self, bande: np.ndarray, numero: int = -1, garder_profil: bool = False) -> MesureNez | None:
        s_g, w_g = self._grossier(bande)
        immobile = s_g == 0.0
        if not immobile:
            i = np.searchsorted(self.S, s_g + self.FENETRE[1])
            if i >= len(self.S) or np.isnan(bande[i, np.searchsorted(self.W, w_g)]):
                return None                                   # nez trop près du bord de l'image
        B = self._fond(bande, avec_ref=not immobile)
        w0, pente = self._lateral(bande, B, s_g, w_g if not immobile else self.w_repos)
        A = self._profil(bande, B, s_g, w0, pente)
        (d, b, k, c), err, rms = self._ajuster(A, s_g, 1.0, self.FENETRE)
        sous = {nom: self._ajuster(A, d, b, f)[0][0] for nom, f in self.SOUS_FENETRES.items()}
        # incertitude : statistique, ou écart entre l'ajustement global et celui du nez seul (le plus net)
        sigma = max(self.SIGMA_MIN, err[0], abs(d - sous["nez"]))
        mod = k * self._gabarit_flou(self.S - d, b) + c if garder_profil else None
        w_nez = w0 + pente * (d - s_g) - self.w_repos
        return MesureNez(numero, float(d), float(sigma), float(b), float(w_nez),
                         1000 * float(np.arctan(pente) - np.arctan(self.pente_repos)),
                         float(sous["nez"]), float(sous["ailerons"]), rms, A if garder_profil else None, mod)


def raffiner_axe(axe: Axe, ref_lum: np.ndarray, M_ref: np.ndarray, s_corps=(-600.0, -30.0)) -> Axe:
    """Recentre l'axe sur la fusée immobile : centre transversal de la fusée rangée par rangée sur le corps,
    droite ajustée, puis origine et direction corrigées."""
    s = np.arange(*s_corps)
    w = np.arange(-40.0, 41.0)
    b = axe.bande(ref_lum, M_ref, s, w)
    fond = np.nanmedian(b[:, (w >= 22) & (w <= 40)], axis=1)
    x = np.clip(b - fond[:, None], 0, None)
    sel = (w >= -25) & (w <= 20)
    cent = (x[:, sel] * w[sel]).sum(axis=1) / x[:, sel].sum(axis=1)
    pente, w0 = np.polyfit(s, cent, 1)
    a = np.arctan(pente)
    u = np.cos(a) * axe.u + np.sin(a) * axe.n
    return Axe(axe.P0 + w0 * axe.n, u / np.linalg.norm(u))


def mesures_en_tableau(mesures: list[MesureNez], det: Detecteur) -> pd.DataFrame:
    """Tableau des mesures, avec la position de la pointe dans le repère de la référence (x, y)."""
    lignes = []
    for m in mesures:
        x, y = det.axe.vers_image(det.s_pointe + m.d, m.w + det.w_repos)
        lignes.append({"numero": m.numero, "d_px": m.d, "sigma_d_px": m.sigma_d, "d_nez_px": m.d_nez,
                       "d_ailerons_px": m.d_ailerons, "w_px": m.w, "pente_mrad": m.pente_mrad, "flou_px": m.b,
                       "rms": m.rms, "x_ref": float(x), "y_ref": float(y)})
    return pd.DataFrame(lignes).set_index("numero")


# --------------------------------------------------------------------------------------------
# Échelle : repères le long de l'axe (pointe, culot, ailerons, sommet du rail)
# --------------------------------------------------------------------------------------------

def bord_axial(profil: np.ndarray, s: np.ndarray, zone: tuple[float, float], cote_clair: str,
               plateau: float = 40.0) -> float:
    """Abscisse où `profil` passe à mi-chemin entre ses niveaux de part et d'autre de `zone`.

    `cote_clair` ("bas" ou "haut") indique de quel côté de la zone se trouve l'objet clair. Le flou d'optique
    étale un bord droit de façon symétrique : le passage à mi-hauteur reste à la position du bord."""
    a, b = zone
    bas = np.nanmedian(profil[(s > a - plateau) & (s < a)])
    haut = np.nanmedian(profil[(s > b) & (s < b + plateau)])
    m = 0.5 * (bas + haut)
    sel = (s >= a) & (s <= b)
    x, y = s[sel], profil[sel]
    i = np.where(np.diff(np.sign(y - m)) != 0)[0]
    if len(i) == 0:
        return np.nan
    i = i[-1] if cote_clair == "bas" else i[0]   # le plus éloigné de l'objet clair
    return float(x[i] + (m - y[i]) / (y[i + 1] - y[i]) * (x[i + 1] - x[i]))


def profil_axial(bande: np.ndarray, s: np.ndarray, w: np.ndarray, w_centre: float, demi: float = 3.0,
                 lissage: float = 2.0) -> np.ndarray:
    """Profil de luminosité le long de l'axe, moyenné sur une fine bande centrée en `w_centre`."""
    p = np.nanmean(bande[:, np.abs(w - w_centre) <= demi], axis=1)
    return cv2.GaussianBlur(p[:, None].astype(np.float32), (0, 0), lissage)[:, 0]


def centre_transversal(bande: np.ndarray, s: np.ndarray, w: np.ndarray, zone_s=(-250.0, -100.0),
                       fond_w=(15.0, 40.0), zone_w=(-25.0, 15.0)) -> float:
    """Centre de la fusée en travers de l'axe : barycentre du contraste sur une portion du corps."""
    fond = np.nanmedian(bande[:, (w > fond_w[0]) & (w < fond_w[1])], axis=1)
    corps = (s > zone_s[0]) & (s < zone_s[1])
    x = np.clip(np.nanmean(bande[corps], axis=0) - np.nanmedian(fond[corps]), 0, None)
    sel = (w > zone_w[0]) & (w < zone_w[1])
    return float(np.sum(x[sel] * w[sel]) / np.sum(x[sel]))


# --------------------------------------------------------------------------------------------
# Cinématique
# --------------------------------------------------------------------------------------------

@dataclass
class Mouvement:
    """Départ arrêté à t0 puis s(τ) = a τ²/2 + j τ³/6, τ = t − t0 (j = 0 : accélération constante)."""
    t0: float
    a: float
    j: float
    cov: np.ndarray
    chi2_red: float
    residus: np.ndarray

    def _tau(self, t):
        return np.clip(np.asarray(t, float) - self.t0, 0, None)

    def position(self, t):
        tau = self._tau(t)
        return 0.5 * self.a * tau ** 2 + self.j * tau ** 3 / 6

    def vitesse(self, t):
        tau = self._tau(t)
        return self.a * tau + 0.5 * self.j * tau ** 2

    def acceleration(self, t):
        tau = self._tau(t)
        return np.where(tau > 0, self.a + self.j * tau, 0.0)

    def instant_a_distance(self, s: float, tau_max: float = 2.0) -> float:
        """Premier instant où la distance parcourue atteint s (recherche sur τ ∈ ]0, tau_max])."""
        from scipy.optimize import brentq
        tau = np.linspace(1e-6, tau_max, 2001)
        i = np.argmax(self.position(self.t0 + tau) >= s)
        if self.position(self.t0 + tau[i]) < s:
            return np.nan
        return brentq(lambda t: self.position(t) - s, self.t0 + tau[max(i - 1, 0)], self.t0 + tau[i])

    @property
    def erreurs(self) -> np.ndarray:
        return np.sqrt(np.diag(self.cov))


def ajuster_mouvement(t: np.ndarray, s: np.ndarray, sigma: np.ndarray, secousse: bool = False) -> Mouvement:
    """Moindres carrés pondérés (1/σ²) du modèle de départ arrêté. L'incertitude des paramètres est
    multipliée par √χ²_réduit quand celui-ci dépasse 1 (écarts au modèle plus grands que les barres d'erreur)."""
    t, s, sigma = (np.asarray(x, float) for x in (t, s, sigma))
    p0 = [t[0] - 0.05, 2 * s[-1] / (t[-1] - t[0] + 0.05) ** 2] + ([0.0] if secousse else [])

    def modele(p):
        tau = np.clip(t - p[0], 0, None)
        return 0.5 * p[1] * tau ** 2 + (p[2] * tau ** 3 / 6 if secousse else 0.0)

    r = least_squares(lambda p: (modele(p) - s) / sigma, p0)
    ddl = max(len(t) - len(p0), 1)
    chi2 = 2 * r.cost / ddl
    cov = np.linalg.inv(r.jac.T @ r.jac) * max(1.0, chi2)
    t0, a = r.x[0], r.x[1]
    j = r.x[2] if secousse else 0.0
    if not secousse:
        cov = np.pad(cov, ((0, 1), (0, 1)))
    return Mouvement(float(t0), float(a), float(j), cov, float(chi2), modele(r.x) - s)


def lire_openrocket(chemin: Path, simulation: str) -> tuple[dict, dict]:
    """Séries temporelles (premier étage) et événements d'une simulation enregistrée dans un fichier .ork.

    Renvoie ({grandeur: série}, {événement: instant}). La distance parcourue le long de la rampe est
    ajoutée sous le nom « Distance parcourue » (√(altitude² + distance latérale²))."""
    import xml.etree.ElementTree as ET
    import zipfile
    with zipfile.ZipFile(chemin) as z:
        racine = ET.fromstring(z.read("rocket.ork"))
    sim = next(x for x in racine.find("simulations").findall("simulation") if x.findtext("name") == simulation)
    branche = sim.find("flightdata").findall("databranch")[0]
    types = branche.get("types").split(",")
    pts = np.array([[float(v) if v not in ("NaN", "") else np.nan for v in p.text.split(",")]
                    for p in branche.findall("datapoint")])
    series = {nom: pts[:, i] for i, nom in enumerate(types)}
    series["Distance parcourue"] = np.hypot(series["Altitude"], series["Distance latérale"])
    evenements = {}
    for e in branche.findall("event"):
        evenements.setdefault(e.get("type"), float(e.get("time")))
    conditions = {c.tag: c.text for c in sim.find("conditions") if c.text and c.text.strip()}
    evenements["_conditions"] = conditions
    return series, evenements


# --------------------------------------------------------------------------------------------
# Planches et animations
# --------------------------------------------------------------------------------------------

def extrait_recale(im: np.ndarray, rec: "Recalage", zone: tuple[int, int, int, int], echelle: float) -> np.ndarray:
    """Zone (x0, x1, y0, y1), en pixels de la référence, d'une image pleine résolution ramenée dans le repère
    de la référence, puis réduite. Seule la zone est calculée."""
    x0, x1, y0, y1 = zone
    M = rec.M.copy()
    M[:, 2] -= (x0, y0)                                   # p_extrait = M · p_image − (x0, y0)
    z = cv2.warpAffine(im, M, (x1 - x0, y1 - y0), flags=cv2.INTER_LINEAR)
    return z if echelle == 1 else cv2.resize(z, None, fx=echelle, fy=echelle, interpolation=cv2.INTER_AREA)


def planche_rafale(extraits: dict[int, np.ndarray], pas_graduation: float | None = None) -> np.ndarray:
    """Extraits (BGR float) accolés de gauche à droite, numérotés en jaune, avec une graduation rouge tous les
    `pas_graduation` pixels de l'extrait. Renvoie une image RGB uint8."""
    bandes = []
    for n, b in extraits.items():
        b = (np.clip(b, 0, 1) * 255).astype(np.uint8).copy()
        cv2.putText(b, str(n), (6, 26), cv2.FONT_HERSHEY_SIMPLEX, 0.8, (0, 255, 255), 2, cv2.LINE_AA)
        if pas_graduation:
            for yy in np.arange(0, b.shape[0], pas_graduation).astype(int):
                cv2.line(b, (0, yy), (14, yy), (0, 0, 255), 1)
        bandes.append(b)
    return np.hstack(bandes)[..., ::-1]


def enregistrer_gif(images: list[np.ndarray], chemin: Path, duree_ms: int = 250) -> float:
    """Animation GIF (boucle infinie) à partir d'images RGB float [0, 1] ou uint8 ; renvoie la taille en Mo."""
    pil = [Image.fromarray(im if im.dtype == np.uint8 else (np.clip(im, 0, 1) * 255).astype(np.uint8))
           for im in images]
    chemin.parent.mkdir(parents=True, exist_ok=True)
    pil[0].save(chemin, save_all=True, append_images=pil[1:], duration=duree_ms, loop=0)
    return chemin.stat().st_size / 1e6


# --------------------------------------------------------------------------------------------
# Export
# --------------------------------------------------------------------------------------------

def enregistrer(im: np.ndarray, destination: Path, source: Path, qualite: int = 95) -> None:
    """JPEG corrigé, avec l'EXIF de l'original (heure, réglages) mis en cohérence : orientation 1,
    dimensions réelles, MakerNote retirée (ses décalages internes ne survivent pas à la réécriture)."""
    pil = Image.fromarray((np.clip(im, 0, 1)[..., ::-1] * 255 + 0.5).astype(np.uint8))
    with Image.open(source) as src:
        ex = src.getexif()
        sub = ex.get_ifd(IFD_EXIF)
    ex[_ORIENTATION] = 1
    sub.pop(_MAKERNOTE, None)
    sub[40962], sub[40963] = pil.width, pil.height
    destination.parent.mkdir(parents=True, exist_ok=True)
    pil.save(destination, quality=qualite, exif=ex)


def exporter_figure(objet, dossier: Path | None, nom: str, largeur_max: int = 2400, qualite: int = 85,
                    format: str = "pdf") -> Path | None:
    """Exporte une figure pour le rapport dans `dossier` (rien si `dossier` vaut None).

    Figure matplotlib -> PDF vectoriel, ou JPEG de `largeur_max` pixels de large si `format` vaut "jpg" (figures
    faites de photos, bien plus légères ainsi) ; image (tableau RGB uint8 ou float [0, 1]) -> JPEG réduit à
    `largeur_max` pixels de large, pour garder un PDF de rapport léger. Renvoie le chemin écrit."""
    if dossier is None:
        return None
    dossier = Path(dossier)
    dossier.mkdir(parents=True, exist_ok=True)
    if hasattr(objet, "savefig"):
        if format == "jpg":
            chemin = dossier / f"{nom}.jpg"
            objet.savefig(chemin, dpi=largeur_max / objet.get_figwidth(), bbox_inches="tight",
                          pil_kwargs={"quality": qualite})
            return chemin
        chemin = dossier / f"{nom}.pdf"
        objet.savefig(chemin, bbox_inches="tight")
        return chemin
    im = objet if objet.dtype == np.uint8 else (np.clip(objet, 0, 1) * 255).astype(np.uint8)
    pil = Image.fromarray(im)
    if pil.width > largeur_max:
        pil = pil.resize((largeur_max, round(pil.height * largeur_max / pil.width)), Image.LANCZOS)
    chemin = dossier / f"{nom}.jpg"
    pil.save(chemin, quality=qualite)
    return chemin
