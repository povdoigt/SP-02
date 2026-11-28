"""Outils de l'étude de la vidéo du lancement de SP-02 prise depuis la zone publique.

Lecture image par image avec les horodatages exacts (la cadence de l'iPhone est variable), correction de l'image,
suivi de la fusée dans le ciel et mesures le long de son axe. Les briques communes avec l'étude de la rafale
(correction de la brume, recalage, profils, ajustements) sont reprises de `../analyse_photo/outils_photo.py`.
"""
from __future__ import annotations

import sys
from dataclasses import dataclass
from fractions import Fraction
from pathlib import Path

import av
import cv2
import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "analyse_photo"))
import outils_photo as op  # noqa: E402  (briques communes : correction, recalage, profils, export)


# --------------------------------------------------------------------------------------------
# Lecture
# --------------------------------------------------------------------------------------------

class Video:
    """Accès aux images d'une vidéo avec leur horodatage (s) ; les images sont en BGR float32 dans [0, 1]."""

    def __init__(self, chemin: Path):
        self.chemin = Path(chemin)
        with av.open(str(self.chemin)) as c:
            vs = c.streams.video[0]
            self.largeur, self.hauteur = vs.codec_context.width, vs.codec_context.height
            self.codec = vs.codec_context.name
            self.base_temps = vs.time_base
            self.metadonnees = {**dict(c.metadata), **{f"video:{k}": v for k, v in vs.metadata.items()}}
            self.duree = c.duration / 1e6 if c.duration else np.nan
            self.debit = c.bit_rate
            images = []
            for f in c.decode(vs):
                images.append((f.pts, f.key_frame))
        pts = np.array([p for p, _ in images])
        self.pts = pts
        self.t = pts * float(self.base_temps)
        self.cle = np.array([k for _, k in images], bool)

    def __len__(self):
        return len(self.t)

    def tableau(self) -> pd.DataFrame:
        """Une ligne par image : horodatage, intervalle avec la précédente, image clé."""
        dt = np.r_[np.nan, np.diff(self.t)]
        return pd.DataFrame({"t_s": self.t, "dt_ms": dt * 1000, "image_cle": self.cle}).rename_axis("image")

    def images(self, debut: int = 0, fin: int | None = None, pas: int = 1):
        """Générateur (indice, temps, image BGR float32) pour les images debut, debut+pas, … < fin."""
        fin = len(self) if fin is None else fin
        with av.open(str(self.chemin)) as c:
            vs = c.streams.video[0]
            for i, f in enumerate(c.decode(vs)):
                if i >= fin:
                    break
                if i >= debut and (i - debut) % pas == 0:
                    yield i, float(f.pts * vs.time_base), f.to_ndarray(format="bgr24").astype(np.float32) / 255

    def image(self, i: int) -> np.ndarray:
        return next(self.images(i, i + 1))[2]


def ecrire_video(chemin: Path, images, temps: np.ndarray, qualite: int = 20) -> float:
    """Écrit une vidéo H.264 en conservant les horodatages d'origine (cadence variable). `images` : itérable
    d'images BGR (float [0, 1] ou uint8) de même taille, paire. Renvoie la taille du fichier en Mo."""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    base = Fraction(1, 600)
    with av.open(str(chemin), "w") as c:
        flux = None
        for im, t in zip(images, temps):
            im = im if im.dtype == np.uint8 else (np.clip(im, 0, 1) * 255 + 0.5).astype(np.uint8)
            if flux is None:
                flux = c.add_stream("libx264", rate=60)
                flux.width, flux.height = im.shape[1] - im.shape[1] % 2, im.shape[0] - im.shape[0] % 2
                flux.pix_fmt = "yuv420p"
                flux.time_base = base
                flux.options = {"crf": str(qualite)}
            f = av.VideoFrame.from_ndarray(np.ascontiguousarray(im[:flux.height, :flux.width]), format="bgr24")
            f.pts = int(round(t / base))
            f.time_base = base
            for paquet in flux.encode(f):
                c.mux(paquet)
        for paquet in flux.encode():
            c.mux(paquet)
    return chemin.stat().st_size / 1e6


def planche(images: list[np.ndarray], titres: list[str], ncol: int = 10, largeur: int = 160,
            couleurs: list | None = None, taille_titre: float = 7, pouces: float = 1.25):
    """Planche contact matplotlib d'images BGR float (`pouces` : largeur d'une case, comme op.planche_contact)."""
    import matplotlib.pyplot as plt
    nlig = -(-len(images) // ncol)
    h = largeur * images[0].shape[0] / images[0].shape[1]
    fig, axs = plt.subplots(nlig, ncol, figsize=(pouces * ncol, nlig * (pouces * h / largeur + 1.8 * taille_titre / 72)),
                            layout="constrained", squeeze=False)
    for k, ax in enumerate(axs.flat):
        ax.set_axis_off()
        if k < len(images):
            ax.imshow(op.rgb(images[k]))
            ax.set_title(titres[k], fontsize=taille_titre, color=couleurs[k] if couleurs else "k")
    return fig


# --------------------------------------------------------------------------------------------
# Phases de la vidéo
# --------------------------------------------------------------------------------------------

def statistiques(video: Video) -> pd.DataFrame:
    """Luminance de chaque image : moyenne, médianes du haut et du bas, centiles 1 et 99."""
    lignes = []
    for i, t, im in video.images():
        g = cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)
        lignes.append({"image": i, "t_s": t, "moyenne": g.mean(), "haut": np.median(g[:250]),
                       "bas": np.median(g[-250:]), "p1": np.percentile(g, 1), "p99": np.percentile(g, 99)})
    return pd.DataFrame(lignes).set_index("image")


# --------------------------------------------------------------------------------------------
# Suivi de la fusée dans le ciel
# --------------------------------------------------------------------------------------------

def residu_ciel(im: np.ndarray, sigma_fond: float = 12.0) -> np.ndarray:
    """Écart relatif de luminance au fond de ciel, I/fond − 1 (lumière linéaire) : négatif sur la silhouette
    sombre de la fusée, positif sur la flamme ; insensible aux changements d'exposition automatique."""
    lum = op.luminance_lineaire(im)
    fond = cv2.GaussianBlur(lum, (0, 0), sigma_fond)
    return lum / np.maximum(fond, 1e-4) - 1


@dataclass
class Silhouette:
    """Fusée (ou étage) repérée dans une image : centre, axe principal, longueur et contrastes."""
    x: float
    y: float
    angle: float             # direction de l'axe (rad, sens image), orientée vers le nez
    longueur: float          # étendue le long de l'axe (px)
    sombre: float            # contraste intégré de la silhouette (somme de −résidu)
    flamme: float            # flux de la flamme (somme des résidus positifs près du culot)
    eclat: float             # éclat de la flamme : résidu maximal près du culot (1 = deux fois plus clair que le ciel)
    panache: float           # taille du panache : nombre de pixels plus clairs que le ciel de plus de 15 %


def reperer_fusee(res: np.ndarray, precedent: tuple[float, float] | None = None, rayon: int = 60,
                  seuil: float = 0.08) -> Silhouette | None:
    """Silhouette sombre principale : pixels sous −seuil, dans un disque de `rayon` autour de la position
    précédente (ou dans toute l'image), regroupés ; axe et longueur par les moments d'ordre 2."""
    h, w = res.shape
    masque = res < -seuil
    masque[:8], masque[-8:], masque[:, :8], masque[:, -8:] = False, False, False, False
    if precedent is not None:
        yy, xx = np.mgrid[:h, :w]
        masque &= (xx - precedent[0]) ** 2 + (yy - precedent[1]) ** 2 < rayon ** 2
    n, lab, stats, cent = cv2.connectedComponentsWithStats(masque.astype(np.uint8), connectivity=8)
    if n <= 1:
        return None
    poids = np.array([-res[lab == k].sum() for k in range(1, n)])
    k = 1 + int(np.argmax(poids))
    # regroupe les composantes proches de la principale (étages séparés, ailerons)
    garde = np.zeros(n, bool)
    garde[k] = True
    for j in range(1, n):
        if j != k and np.hypot(*(cent[j] - cent[k])) < 40 and poids[j - 1] > 0.05 * poids[k - 1]:
            garde[j] = True
    sel = garde[lab]
    ys, xs = np.nonzero(sel)
    if len(xs) < 5:
        return None
    wts = -res[ys, xs]
    xc, yc = np.average(xs, weights=wts), np.average(ys, weights=wts)
    cov = np.cov(np.vstack([xs - xc, ys - yc]), aweights=wts)
    val, vec = np.linalg.eigh(cov)
    u = vec[:, 1]
    proj = (xs - xc) * u[0] + (ys - yc) * u[1]
    # flamme : résidus positifs dans un voisinage du bout le plus bas (le culot est vers le bas de l'image)
    if u[1] > 0:                 # oriente l'axe vers le haut de l'image (nez)
        u, proj = -u, -proj
    xq, yq = xc + u[0] * proj.min(), yc + u[1] * proj.min()          # culot : bout opposé au nez
    y0, y1, x0, x1 = int(max(yq - 12, 0)), int(min(yq + 13, h)), int(max(xq - 12, 0)), int(min(xq + 13, w))
    carre = res[y0:y1, x0:x1]
    flamme = float(np.clip(carre, 0, None).sum())
    lisse = cv2.GaussianBlur(carre.astype(np.float32), (0, 0), 0.7)   # atténue le bruit de compression
    return Silhouette(float(xc), float(yc), float(np.arctan2(u[1], u[0])), float(np.ptp(proj)),
                      float(wts.sum()), flamme, float(lisse.max()), float((carre > 0.15).sum()))


def profil_le_long(res: np.ndarray, x: float, y: float, angle: float, demi_longueur: float = 40.0,
                   demi_largeur: float = 3.0, pas: float = 0.25):
    """Profil de −résidu (assombrissement) le long d'une droite passant par (x, y) de direction `angle`,
    sommé sur une bande de ±demi_largeur px. Renvoie (s, profil), s croissant vers le nez."""
    s = np.arange(-demi_longueur, demi_longueur + pas, pas)
    wv = np.arange(-demi_largeur, demi_largeur + 0.5, 0.5)
    ux, uy = np.cos(angle), np.sin(angle)
    SS, WW = np.meshgrid(s, wv, indexing="ij")
    X = x + SS * ux - WW * uy
    Y = y + SS * uy + WW * ux
    b = cv2.remap(-res.astype(np.float32), X.astype(np.float32), Y.astype(np.float32), cv2.INTER_LINEAR,
                  borderMode=cv2.BORDER_CONSTANT, borderValue=0)
    return s, b.sum(axis=1) * 0.5


# --------------------------------------------------------------------------------------------
# Phase rampe : recalage, apparition des fumées, départ de la fusée
# --------------------------------------------------------------------------------------------

def recaler_images(video: Video, indices, ref_index: int, seuil_px: float = 2.0) -> dict:
    """Recalage rigide de chaque image sur l'image `ref_index` (décor fixe), à pleine résolution."""
    rc = op.Recaleur(op.luminance(video.image(ref_index)), echelle=1.0, seuil_px=seuil_px)
    sortie = {ref_index: op.Recalage.identite(ref_index, video.largeur)}
    indices = set(indices) - {ref_index}
    for i, _, im in video.images(min(indices), max(indices) + 1):
        if i in indices:
            sortie[i] = rc.recaler(op.luminance(im), i)
    return dict(sorted(sortie.items()))


def nez_par_difference(rapport: np.ndarray, s: np.ndarray, seuil: float = 0.5, s_min: float = -5.0) -> np.ndarray:
    """Position du nez sur chaque rangée d'un kymogramme de différence normalisé (image − référence, divisé par le
    contraste de la fusée) : passage à `seuil` le plus haut le long de l'axe, au-dessus de `s_min`. NaN si la fusée
    n'a pas bougé ou si le nez sort de la zone couverte."""
    nez = np.full(len(rapport), np.nan)
    for j, p in enumerate(rapport):
        ok = np.where((np.nan_to_num(p) > seuil) & (s > s_min))[0]
        if len(ok) == 0 or ok.max() + 4 >= len(s) or np.isnan(p[ok.max() + 4]):
            continue
        i = ok.max()
        nez[j] = s[i] + (p[i] - seuil) / (p[i] - p[i + 1]) * (s[i + 1] - s[i])
    return nez


def premier_depassement(t: np.ndarray, y: np.ndarray, t_calme: float, k: float = 6.0) -> float:
    """Premier instant où `y` dépasse de k écarts-types son niveau de la période calme (t < t_calme)."""
    calme = t < t_calme
    m, sd = np.median(y[calme]), np.std(y[calme])
    au_dela = np.where((t >= t_calme) & (y > m + k * sd))[0]
    return float(t[au_dela[0]]) if len(au_dela) else np.nan


def ajuster_depart(t, x, sigma, secousse: bool = False, echelle_robuste: float | None = None,
                   origine_libre: bool = False):
    """Départ arrêté à t0 : x(t) = x0 + a τ²/2 (+ j τ³/6), τ = t − t0 > 0, x = x0 avant.

    `origine_libre` : la position de repos x0 est ajustée elle aussi (sinon x0 = 0). `echelle_robuste` : perte
    soft L1 de cette échelle (en unités de σ), pour que des points aberrants pèsent moins qu'en moindres carrés.
    Renvoie (mouvement, x0, incertitude de x0) ; le mouvement est compté depuis x0."""
    from scipy.optimize import least_squares
    t, x, sigma = (np.asarray(v, float) for v in (t, x, sigma))
    p0 = [t[0] - 0.05, 2 * (x[-1] - x[0]) / (t[-1] - t[0] + 0.05) ** 2] + ([0.0] if secousse else []) \
        + ([0.0] if origine_libre else [])

    def modele(p):
        tau = np.clip(t - p[0], 0, None)
        return (p[-1] if origine_libre else 0.0) + 0.5 * p[1] * tau ** 2 + (p[2] * tau ** 3 / 6 if secousse else 0.0)

    kw = {} if echelle_robuste is None else {"loss": "soft_l1", "f_scale": echelle_robuste}
    r = least_squares(lambda p: (modele(p) - x) / sigma, p0, **kw)
    ddl = max(len(t) - len(p0), 1)
    res = (modele(r.x) - x) / sigma
    chi2 = float(np.sum(res ** 2) / ddl)
    cov_tout = np.linalg.inv(r.jac.T @ r.jac) * max(1.0, chi2)
    n = 3 if secousse else 2
    cov = cov_tout[:n, :n] if secousse else np.pad(cov_tout[:2, :2], ((0, 1), (0, 1)))
    x0 = float(r.x[-1]) if origine_libre else 0.0
    sx0 = float(np.sqrt(cov_tout[-1, -1])) if origine_libre else 0.0
    mvt = op.Mouvement(float(r.x[0]), float(r.x[1]), float(r.x[2]) if secousse else 0.0, cov, chi2, modele(r.x) - x)
    return mvt, x0, sx0


# --------------------------------------------------------------------------------------------
# Extinction et séparation
# --------------------------------------------------------------------------------------------

@dataclass
class Extinction:
    t: float           # milieu de la décroissance de la flamme (s)
    tau: float         # constante de temps de la décroissance (s) ; 10 % -> 90 % en 4,4 τ
    avant: float
    apres: float
    erreurs: np.ndarray

    def modele(self, t):
        return self.apres + (self.avant - self.apres) / (1 + np.exp((np.asarray(t) - self.t) / self.tau))


@dataclass
class Rampe:
    t1: float          # fin du plateau : début de la décroissance (s)
    t2: float          # début du plancher : fin de la décroissance (s)
    haut: float
    bas: float
    erreurs: np.ndarray

    def modele(self, t):
        t = np.asarray(t, float)
        return np.where(t < self.t1, self.haut, np.where(t > self.t2, self.bas,
                        self.haut + (self.bas - self.haut) * (t - self.t1) / (self.t2 - self.t1)))


def ajuster_rampe(t: np.ndarray, y: np.ndarray, echelle_robuste: float) -> Rampe:
    """Plateau, décroissance linéaire, plancher : y = haut avant t1, bas après t2, droite entre les deux.
    Perte soft L1 (échelle `echelle_robuste`) pour limiter le poids des images aberrantes."""
    from scipy.optimize import least_squares
    t, y = np.asarray(t, float), np.asarray(y, float)
    ok = ~np.isnan(y)
    t, y = t[ok], y[ok]
    p0 = [np.percentile(t, 30), np.percentile(t, 70), np.percentile(y, 95), np.percentile(y, 5)]
    f = lambda p: Rampe(p[0], p[1], p[2], p[3], None).modele(t) - y
    r = least_squares(f, p0, loss="soft_l1", f_scale=echelle_robuste)
    s2 = np.sum(r.fun ** 2) / max(len(t) - 4, 1)
    err = np.sqrt(np.diag(np.linalg.inv(r.jac.T @ r.jac) * s2))
    return Rampe(float(r.x[0]), float(r.x[1]), float(r.x[2]), float(r.x[3]), err)


def premier_retour(t: np.ndarray, y: np.ndarray, t_apres: float, k: float = 5.0, duree: int = 6) -> tuple[float, float]:
    """Premier instant à partir duquel `y` reste, sur `duree` images, sous le plancher (y après `t_apres`) plus k
    écarts-types. Renvoie (instant, seuil)."""
    plancher = y[t > t_apres]
    seuil = float(np.nanmedian(plancher) + k * np.nanstd(plancher))
    dessous = np.nan_to_num(y, nan=np.inf) < seuil
    for j in range(len(t) - duree):
        if dessous[j:j + duree].all() and t[j] < t_apres:
            return float(t[j]), seuil
    return np.nan, seuil


def ajuster_extinction(t: np.ndarray, flux: np.ndarray) -> Extinction:
    """Marche descendante adoucie (logistique) ajustée sur le flux de la flamme."""
    from scipy.optimize import curve_fit
    f = lambda t, te, tau, a, b: b + (a - b) / (1 + np.exp((t - te) / tau))
    ok = ~np.isnan(flux)
    p0 = [t[ok][np.argmin(np.abs(flux[ok] - 0.5 * (np.nanmax(flux) + np.nanmin(flux))))], 0.05,
          np.nanpercentile(flux, 90), np.nanpercentile(flux, 10)]
    p, cov = curve_fit(f, t[ok], flux[ok], p0=p0, maxfev=20000)
    return Extinction(float(p[0]), float(abs(p[1])), float(p[2]), float(p[3]), np.sqrt(np.diag(cov)))


def suivre_pics(K: np.ndarray, s: np.ndarray, depart: list[float], fenetre: float = 3.0,
                saut_max: float = 2.5) -> np.ndarray:
    """Suit des maxima (un par position de `depart`) d'une ligne à la suivante d'un kymogramme : maximum local le
    plus proche de la position précédente, affiné par une parabole. NaN dès qu'un pic se perd."""
    pos = np.full((len(K), len(depart)), np.nan)
    prec = np.array(depart, float)
    pas = s[1] - s[0]
    for j, p in enumerate(K):
        for k, s0 in enumerate(prec):
            if np.isnan(s0):
                continue
            sel = np.where(np.abs(s - s0) <= fenetre)[0]
            i = sel[np.argmax(p[sel])]
            if 0 < i < len(s) - 1:
                a, b, c = p[i - 1], p[i], p[i + 1]
                d = 0.5 * (a - c) / (a - 2 * b + c) if (a - 2 * b + c) != 0 else 0.0
                x = s[i] + np.clip(d, -1, 1) * pas
            else:
                x = s[i]
            if abs(x - s0) > saut_max:
                prec[k] = np.nan
                continue
            pos[j, k] = prec[k] = x
    return pos


def ajuster_separation(t: np.ndarray, x: np.ndarray, sigma: np.ndarray, vitesse_initiale: bool = True):
    """Écart entre étages x(t) = v0 τ + a τ²/2 pour τ = t − t_sep > 0, nul avant ; v0 ≥ 0 (une poussée ne peut
    pas rapprocher les étages). Renvoie (paramètres, incertitudes, χ²/ddl, modèle) avec paramètres = (t_sep, v0, a) ;
    l'incertitude de v0 vaut NaN s'il reste en butée à 0."""
    from scipy.optimize import least_squares
    t, x, sigma = (np.asarray(v, float) for v in (t, x, sigma))

    def modele(p):
        tau = np.clip(t - p[0], 0, None)
        v0 = p[1] if vitesse_initiale else 0.0
        return v0 * tau + 0.5 * p[-1] * tau ** 2

    p0 = [t[np.argmax(x > 0.1 * np.nanmax(x))] - 0.05] + ([0.5] if vitesse_initiale else []) + [3.0]
    bornes = ([-np.inf, 0.0, -np.inf], [np.inf, np.inf, np.inf]) if vitesse_initiale else (-np.inf, np.inf)
    r = least_squares(lambda p: (modele(p) - x) / sigma, p0, bounds=bornes)
    ddl = max(len(t) - len(p0), 1)
    chi2 = float(2 * r.cost / ddl)
    en_butee = vitesse_initiale and r.x[1] < 1e-6
    libres = [0, 2] if en_butee else list(range(len(r.x)))
    cov = np.linalg.inv(r.jac[:, libres].T @ r.jac[:, libres]) * max(1.0, chi2)
    err = np.full(len(r.x), np.nan)
    err[libres] = np.sqrt(np.diag(cov))
    p = list(r.x) if vitesse_initiale else [r.x[0], 0.0, r.x[1]]
    e = list(err) if vitesse_initiale else [err[0], 0.0, err[1]]
    return np.array(p), np.array(e), chi2, modele


# --------------------------------------------------------------------------------------------
# Suivi dans le ciel et kymogrammes
# --------------------------------------------------------------------------------------------

def suivre_fusee(video: Video, debut: int, fin: int, rayon: int = 60) -> pd.DataFrame:
    """Silhouette de la fusée image par image (voir `reperer_fusee`), en partant de la plus marquée."""
    lignes, prec = [], None
    for i, t, im in video.images(debut, fin):
        sil = reperer_fusee(residu_ciel(im), prec, rayon)
        if sil is None:
            lignes.append({"image": i, "t_s": t})
            prec = None
            continue
        prec = (sil.x, sil.y)
        lignes.append({"image": i, "t_s": t, "x": sil.x, "y": sil.y, "angle_deg": np.degrees(sil.angle),
                       "longueur_px": sil.longueur, "sombre": sil.sombre, "flamme": sil.flamme,
                       "eclat": sil.eclat, "panache": sil.panache})
    return pd.DataFrame(lignes).set_index("image")


def kymogramme(video: Video, suivi: pd.DataFrame, debut: int, fin: int, demi_longueur: float = 60.0,
               demi_largeur: float = 3.0):
    """Profils d'assombrissement le long de l'axe de la silhouette suivie, une ligne par image : (s, K, t)."""
    lignes, temps, s = [], [], None
    for i, t, im in video.images(debut, fin):
        if i not in suivi.index or np.isnan(suivi.loc[i, "x"]):
            continue
        r = suivi.loc[i]
        s, p = profil_le_long(residu_ciel(im), r.x, r.y, np.radians(r.angle_deg), demi_longueur, demi_largeur)
        lignes.append(p)
        temps.append(t)
    return s, np.array(lignes), np.array(temps)


def longueurs_etages(video: Video, suivi: pd.DataFrame, debut: int, fin: int, seuil: float = 0.12,
                     rayon: float = 60.0) -> pd.DataFrame:
    """Silhouettes sombres le long de l'axe suivi : pixels sous −seuil, regroupés en morceaux le long de l'axe
    (deux morceaux distants de moins de 2,5 px sont réunis : ailerons et corps d'un même étage). Pour chaque image :
    longueur totale, et, s'il y a deux morceaux, longueurs de l'étage du haut et de celui du bas et trou qui les
    sépare, en px le long de l'axe."""
    lignes = []
    for i, t, im in video.images(debut, fin):
        if i not in suivi.index or np.isnan(suivi.loc[i, "x"]):
            continue
        r = suivi.loc[i]
        res = residu_ciel(im)
        a = np.radians(r.angle_deg)
        u = np.array([np.cos(a), np.sin(a)])
        m = (res < -seuil).astype(np.uint8)
        yy, xx = np.mgrid[:m.shape[0], :m.shape[1]]
        m[(xx - r.x) ** 2 + (yy - r.y) ** 2 > rayon ** 2] = 0
        n, lab, _, _ = cv2.connectedComponentsWithStats(m, connectivity=8)
        morceaux = []
        for k in range(1, n):
            ys, xs = np.nonzero(lab == k)
            s = (xs - r.x) * u[0] + (ys - r.y) * u[1]
            w = -(xs - r.x) * u[1] + (ys - r.y) * u[0]
            if len(xs) >= 3 and abs(np.median(w)) <= 6:          # sur l'axe de la fusée
                morceaux.append([s.min(), s.max(), len(xs)])
        morceaux.sort()
        reunis = []
        for mc in morceaux:
            if reunis and mc[0] - reunis[-1][1] < 2.5:
                reunis[-1] = [reunis[-1][0], max(reunis[-1][1], mc[1]), reunis[-1][2] + mc[2]]
            else:
                reunis.append(mc)
        reunis = [mc for mc in reunis if mc[2] >= 4]
        ligne = {"image": i, "t_s": t, "morceaux": len(reunis)}
        if reunis:
            ligne["L_tot_px"] = reunis[-1][1] - reunis[0][0] + 1
        if len(reunis) >= 2:
            ligne.update(L_haut_px=reunis[-1][1] - reunis[-1][0] + 1, L_bas_px=reunis[-2][1] - reunis[-2][0] + 1,
                         trou_px=reunis[-1][0] - reunis[-2][1] - 1)
        lignes.append(ligne)
    return pd.DataFrame(lignes).set_index("image")


def bout_avant(profil: np.ndarray, s: np.ndarray, s_arriere: float, corps=(3.0, 9.0), portee: float = 30.0) -> float:
    """Bout avant d'un étage dans un profil d'assombrissement : dernier passage, devant `s_arriere` (ses
    ailerons), à mi-hauteur entre le niveau du corps et celui du ciel."""
    niveau = np.median(profil[(s > s_arriere + corps[0]) & (s < s_arriere + corps[1])])
    ciel = np.median(profil[s > s_arriere + portee])
    m = 0.5 * (niveau + ciel)
    sel = np.where((s > s_arriere + corps[0]) & (s < s_arriere + portee))[0]
    dessus = sel[profil[sel] > m]
    if len(dessus) == 0 or dessus.max() + 1 >= len(s):
        return np.nan
    i = dessus.max()
    return float(s[i] + (profil[i] - m) / (profil[i] - profil[i + 1]) * (s[i + 1] - s[i]))


# --------------------------------------------------------------------------------------------
# OpenRocket : les deux étages après la séparation
# --------------------------------------------------------------------------------------------

def lire_branches_openrocket(chemin: Path, simulation: str) -> dict:
    """Toutes les branches (étages) d'une simulation enregistrée : {nom: ({grandeur: série}, {événement: t})}."""
    import xml.etree.ElementTree as ET
    import zipfile
    with zipfile.ZipFile(chemin) as z:
        racine = ET.fromstring(z.read("rocket.ork"))
    sim = next(x for x in racine.find("simulations").findall("simulation") if x.findtext("name") == simulation)
    sortie = {}
    for b in sim.find("flightdata").findall("databranch"):
        types = b.get("types").split(",")
        pts = np.array([[float(v) if v not in ("NaN", "") else np.nan for v in p.text.split(",")]
                        for p in b.findall("datapoint")])
        ev = {}
        for e in b.findall("event"):
            ev.setdefault(e.get("type"), float(e.get("time")))
        sortie[b.get("name")] = ({n: pts[:, i] for i, n in enumerate(types)}, ev)
    return sortie


def ecart_etages_openrocket(branches: dict, haut: str = "BETA", bas: str = "ALPHA") -> pd.DataFrame:
    """Distance entre les deux étages simulés après la séparation, et leurs vitesses et accélérations."""
    (h, ev), (b, _) = branches[haut], branches[bas]
    t_sep = ev["stageseparation"]
    t = h["Temps"][h["Temps"] >= t_sep]
    pos = lambda d: np.vstack([np.interp(t, d["Temps"], d[c]) for c in
                               ("Position à l'est du lancement", "Position au nord du lancement", "Altitude")])
    dist = np.linalg.norm(pos(h) - pos(b), axis=0)
    return pd.DataFrame({"t_s": t, "tau_s": t - t_sep, "ecart_m": dist,
                         "v_haut": np.interp(t, h["Temps"], h["Vitesse totale"]),
                         "v_bas": np.interp(t, b["Temps"], b["Vitesse totale"]),
                         "a_haut": np.interp(t, h["Temps"], h["Accélération totale"]),
                         "a_bas": np.interp(t, b["Temps"], b["Accélération totale"])})


# --------------------------------------------------------------------------------------------
# Vidéo stabilisée centrée sur la fusée
# --------------------------------------------------------------------------------------------

def suivre_ensemble(video: Video, debut: int, fin: int, amorce: dict, seuil: float = 0.08,
                    accord_px: float = 15.0) -> pd.DataFrame:
    """Rectangle englobant les silhouettes sombres de la fusée (des deux étages après la séparation), image par image.

    `amorce` : {image: (x, y)} position imposée comme point de départ de la recherche (phase où la fusée passe
    devant la forêt). Ailleurs, un repérage `reperer_fusee` guide le rectangle tant qu'il en reste proche
    (< `accord_px`) ; s'il s'en écarte (le repérage bascule sur un seul étage), le rectangle part de sa position
    précédente. Les pixels de forêt (fond plus sombre que la moitié du ciel) sont exclus.
    Colonnes : xc, yc (centre du rectangle), etendue (diagonale, px), poids (contraste de la silhouette principale)."""
    h, w = video.hauteur, video.largeur
    yy, xx = np.mgrid[:h, :w]
    prec, lignes, depuis_amorce = None, [], 0
    for i, t, im in video.images(debut, fin):
        depuis_amorce = 0 if i in amorce else depuis_amorce + 1
        res = residu_ciel(im)
        fond = cv2.GaussianBlur(op.luminance_lineaire(im), (0, 0), 12)
        res = np.where(fond > 0.5 * np.median(fond[:200]), res, 0)
        guide = np.array(amorce[i]) if i in amorce else prec
        sil = reperer_fusee(res, None if guide is None else tuple(guide), rayon=35)
        ligne = {"image": i, "t_s": t}
        if sil is not None and sil.sombre >= 2.0:
            g = np.array([sil.x, sil.y])
            r_guide = 28.0 if depuis_amorce < 10 else 40.0      # fenêtre étroite tant que la forêt est proche
            centre, rayon = (g, r_guide) if prec is None or np.hypot(*(g - prec)) < accord_px else (prec, 50.0)
            m = (res < -seuil) & ((xx - centre[0]) ** 2 + (yy - centre[1]) ** 2 < rayon ** 2)
            m[:8], m[-8:], m[:, :8], m[:, -8:] = False, False, False, False
            n, lab, _, cent = cv2.connectedComponentsWithStats(m.astype(np.uint8), connectivity=8)
            if n > 1:
                poids = np.array([-res[lab == k].sum() for k in range(1, n)])
                k0 = int(np.argmax(poids))
                garde = [k + 1 for k in range(n - 1) if poids[k] >= max(0.15 * poids[k0], 0.8)
                         and np.hypot(*(cent[k + 1] - cent[k0 + 1])) < 70]
                ys, xs = np.nonzero(np.isin(lab, garde))
                if poids[k0] >= 1.5:
                    c = np.array([(xs.min() + xs.max()) / 2, (ys.min() + ys.max()) / 2])
                    ligne.update(xc=c[0], yc=c[1], etendue=float(np.hypot(np.ptp(xs) + 1, np.ptp(ys) + 1)),
                                 poids=float(poids[k0]))
                    prec = c
        if i in amorce and "xc" not in ligne:
            prec = np.array(amorce[i])
        lignes.append(ligne)
    return pd.DataFrame(lignes).set_index("image")


def cadrer_carre(im: np.ndarray, cx: float, cy: float, cote: float, taille: int = 720) -> np.ndarray:
    """Carré de `cote` px centré en (cx, cy) (sous-pixel), agrandi à `taille` × `taille` (Lanczos) ; bords noirs."""
    z = taille / cote
    A = np.array([[z, 0, taille / 2 - z * cx], [0, z, taille / 2 - z * cy]])
    return cv2.warpAffine(np.clip(im, 0, 1).astype(np.float32), A, (taille, taille), flags=cv2.INTER_LANCZOS4,
                          borderValue=(0, 0, 0))


def incruster_temps(im: np.ndarray, t_mission: float) -> np.ndarray:
    """Écrit le temps mission (T±x,xx s) en haut à gauche d'une image BGR uint8."""
    txt = f"T{'+' if t_mission >= 0 else '-'}{abs(t_mission):.2f} s"
    cv2.rectangle(im, (8, 8), (190, 52), (40, 40, 40), -1)
    cv2.putText(im, txt, (16, 40), cv2.FONT_HERSHEY_SIMPLEX, 0.9, (255, 255, 255), 2, cv2.LINE_AA)
    return im


# --------------------------------------------------------------------------------------------
# Roulis : largeur apparente des jeux d'ailerons
# --------------------------------------------------------------------------------------------

def bandes_silhouette(video: Video, suivi: pd.DataFrame, s: np.ndarray, w: np.ndarray, debut: int, fin: int):
    """Bande redressée de l'assombrissement (−résidu au ciel) dans le repère mobile lié à la silhouette, pour chaque
    image suivie de [debut, fin[ : s le long de l'axe (vers le nez), w en travers. Renvoie (images, t, bandes)."""
    SS, WW = np.meshgrid(s, w, indexing="ij")
    ids, ts, bandes = [], [], []
    for i, t, im in video.images(debut, fin):
        if i not in suivi.index or np.isnan(suivi.loc[i, "x"]):
            continue
        r = suivi.loc[i]
        a = np.radians(r["angle_deg"])
        X = r["x"] + SS * np.cos(a) - WW * np.sin(a)
        Y = r["y"] + SS * np.sin(a) + WW * np.cos(a)
        bandes.append(cv2.remap(-residu_ciel(im).astype(np.float32), X.astype(np.float32), Y.astype(np.float32),
                                cv2.INTER_LINEAR, borderValue=0))
        ids.append(i)
        ts.append(t)
    return np.array(ids), np.array(ts), np.array(bandes)


def coupes_ailerons(bandes: np.ndarray, s: np.ndarray, w: np.ndarray, demi: float = 1.5, ecart_min: float = 10.0):
    """Sur chaque bande, repère les deux jeux d'ailerons (les deux pics d'assombrissement le long de l'axe : le plus
    marqué du côté du culot, puis le plus marqué au moins `ecart_min` px plus près du nez) et renvoie le profil en
    travers moyenné sur ±demi px autour de chacun, ainsi qu'au corps, à mi-chemin.
    Renvoie {"bas", "haut", "corps"} -> tableaux (n_images, len(w)), et les positions s des deux jeux."""
    from scipy.ndimage import gaussian_filter1d
    pas = s[1] - s[0]
    d = int(round(demi / pas))
    profils = bandes[:, :, np.abs(w) <= 4].sum(axis=2)
    out = {"bas": [], "haut": [], "corps": []}
    pos = []
    for b, p in zip(bandes, profils):
        p = gaussian_filter1d(p, 2)
        i1 = int(np.argmax(np.where(s < -4, p, -np.inf)))
        i2 = int(np.argmax(np.where(s > s[i1] + ecart_min, p, -np.inf)))
        ic = (i1 + i2) // 2
        for nom, i in (("bas", i1), ("haut", i2), ("corps", ic)):
            out[nom].append(b[i - d:i + d + 1].mean(axis=0))
        pos.append((s[i1], s[i2]))
    return {k: np.array(v) for k, v in out.items()}, np.array(pos)


def largeur_apparente(coupes: np.ndarray, w: np.ndarray) -> np.ndarray:
    """Largeur apparente d'un profil en travers : deux fois son écart-type (assombrissement positif pris comme poids)."""
    k = np.clip(coupes, 0, None)
    m0 = k.sum(axis=1)
    wc = (k * w).sum(axis=1) / m0
    return 2 * np.sqrt((k * (w - wc[:, None]) ** 2).sum(axis=1) / m0)


def periodogramme(t: np.ndarray, y: np.ndarray, f: np.ndarray) -> np.ndarray:
    """Périodogramme de Lomb-Scargle normalisé (part de la variance expliquée par une sinusoïde de fréquence f),
    adapté aux instants irréguliers de la vidéo."""
    from scipy.signal import lombscargle
    return lombscargle(t, y - y.mean(), 2 * np.pi * f, normalize=True)


def seuil_periodogramme(t: np.ndarray, y: np.ndarray, f: np.ndarray, n: int = 300, q: float = 99.0,
                        graine: int = 0) -> float:
    """Niveau que le maximum du périodogramme d'un signal sans période ne dépasse que dans (100 − q) % des cas :
    quantile q du maximum obtenu après n permutations aléatoires des valeurs (mêmes instants, ordre détruit)."""
    rng = np.random.default_rng(graine)
    return float(np.percentile([periodogramme(t, rng.permutation(y), f).max() for _ in range(n)], q))
