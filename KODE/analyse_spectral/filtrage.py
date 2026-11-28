"""Filtrage du bruit de fond des enregistrements du vol SP-02.

Quatre méthodes, explorées et comparées dans ``etude_spectrale.ipynb`` :

1. carte de SNR et seuil statistique : le signal n'est pas modifié ;
2. passe-haut à phase nulle contre les rafales basse fréquence ;
3. filtre de Wiener, le bruit de référence étant corrigé du contrôle automatique de gain (CAG)
   de la caméra ;
4. comparaison des deux caméras (``decalage_cameras``).

``bouffees`` caractérise les bouffées basse fréquence (vent sur le micro). ``filtrage_complet``
enchaîne les méthodes retenues, avec ou sans passe-haut selon la voie (large bande ou sifflements).
"""

from __future__ import annotations

from dataclasses import dataclass
from functools import cached_property

import ipywidgets as W
import numpy as np
from IPython.display import Audio
from scipy.ndimage import (binary_opening, label, median_filter, uniform_filter,
                           uniform_filter1d)
from scipy.signal import ShortTimeFFT, butter, correlate, freqz_sos, sosfilt, sosfiltfilt
from scipy.signal.windows import hann

from outils_audio import Enregistrement, axe_frequence_log

N_FFT = 2048  # 42,7 ms à 48 kHz, résolution fréquentielle 23,4 Hz
HOP = 512     # 10,7 ms entre trames (recouvrement 75 %, reconstruction exacte avec Hann)
BANDES_OCTAVE = [(20, 63), (63, 125), (125, 250), (250, 500), (500, 1000), (1000, 2000),
                 (2000, 4000), (4000, 8000), (8000, 16000)]


def _sft(sr: int, hop: int = HOP) -> ShortTimeFFT:
    return ShortTimeFFT(hann(N_FFT, sym=False), hop=hop, fs=sr)


def _echelle(sr: int) -> float:
    """Facteur qui convertit |X|² en densité spectrale de puissance (par Hz)."""
    return 1.0 / (sr * float(np.sum(hann(N_FFT, sym=False) ** 2)))


# --------------------------------------------------------------------------- représentation temps-fréquence

@dataclass
class TF:
    """Transformée de Fourier à court terme d'un extrait, en temps de l'enregistrement."""

    X: np.ndarray   # (n_freq, n_trames), complexe
    f: np.ndarray   # Hz
    t: np.ndarray   # s, instant du centre de chaque trame dans l'enregistrement
    sr: int
    n: int          # nombre d'échantillons de l'extrait
    t_debut: float  # instant du premier échantillon
    valide: np.ndarray  # trames entièrement dans l'extrait (les autres sont complétées par des zéros)

    @cached_property
    def P(self) -> np.ndarray:
        """DSP de chaque trame, (n_freq, n_trames)."""
        return (np.abs(self.X) ** 2 * _echelle(self.sr)).astype(np.float32)

    @property
    def dt(self) -> float:
        return HOP / self.sr


def tf(y: np.ndarray, sr: int, t_debut: float = 0.0) -> TF:
    sft = _sft(sr)
    p_min, p_max = sft.p_min, sft.p_max(len(y))
    valide = np.zeros(p_max - p_min, bool)
    valide[sft.lower_border_end[1] - p_min: sft.upper_border_begin(len(y))[1] - p_min] = True
    return TF(sft.stft(y).astype(np.complex64), sft.f, sft.t(len(y)) + t_debut, sr, len(y), t_debut, valide)


def reconstruire(r: TF, gain) -> np.ndarray:
    """Signal temporel après application d'un gain réel (n_freq, n_trames) à la STFT."""
    return _sft(r.sr).istft(r.X * gain, k1=r.n).astype(np.float32)


def _puissance(sft: ShortTimeFFT, y: np.ndarray, p0: int, p1: int, bloc: int = 2000) -> np.ndarray:
    e = _echelle(int(sft.fs))
    P = np.empty((sft.f.size, p1 - p0), np.float32)
    for k in range(p0, p1, bloc):
        X = sft.stft(y, p0=k, p1=min(k + bloc, p1))
        P[:, k - p0: k - p0 + X.shape[1]] = np.abs(X) ** 2 * e
    return P


# --------------------------------------------------------------------------- référence de bruit

@dataclass
class Bruit:
    """Trames de bruit de fond mesurées avant et après l'intervalle d'étude."""

    f: np.ndarray
    P: np.ndarray       # (n_freq, n_trames), DSP
    t: np.ndarray       # s
    avant: np.ndarray   # vrai pour les trames prises avant l'intervalle
    sr: int

    def partie(self, partie=None) -> np.ndarray:
        if partie is None:
            return self.P
        return self.P[:, self.avant] if partie == "avant" else self.P[:, ~self.avant]

    @cached_property
    def valide_f(self) -> np.ndarray:
        """Fréquences où la référence contient du bruit ; au-delà d'environ 13 kHz, le codec a tout
        supprimé (DSP médiane sous −170 dB) et un rapport au bruit n'y aurait pas de sens."""
        return self.quantile(0.5) > 1e-17

    def sous(self, partie: str) -> "Bruit":
        """Référence réduite aux trames d'avant (« avant ») ou d'après (« apres ») l'intervalle."""
        sel = self.avant if partie == "avant" else ~self.avant
        return Bruit(self.f, self.P[:, sel], self.t[sel], self.avant[sel], self.sr)

    def quantile(self, q, partie=None) -> np.ndarray:
        return np.quantile(self.partie(partie), q, axis=1)

    def moyenne(self, partie=None) -> np.ndarray:
        """DSP moyenne, estimée de façon robuste par médiane / ln 2.

        Pour un bruit gaussien stationnaire, la DSP d'une trame suit une loi exponentielle
        dont la médiane vaut ln 2 fois la moyenne. La médiane ignore les bruits brefs
        (voix, rafales) qui gonfleraient une moyenne directe.
        """
        return self.quantile(0.5, partie) / np.log(2)


def reference_bruit(enr: Enregistrement, intervalle, avant: float = 150.0, apres: float = 80.0,
                    garde: float = 3.0, pretraitement=None) -> Bruit:
    """Trames de bruit sur [début - avant, début - garde] et [fin + garde, fin + apres].

    Seules les trames entièrement contenues dans chaque morceau sont gardées (pas de bord
    complété par des zéros). `pretraitement` (ex. un passe-haut) s'applique avant l'analyse,
    pour que la référence corresponde au signal effectivement filtré.
    """
    a, b = intervalle
    sft = _sft(enr.sr)
    Ps, ts, avants = [], [], []
    for t0, t1, est_avant in ((max(0.0, a - avant), a - garde, True), (b + garde, min(enr.duree, b + apres), False)):
        if t1 - t0 < 1.0:
            continue
        y, td = enr.extrait(t0, t1)
        if pretraitement is not None:
            y = pretraitement(y)
        p0, p1 = sft.lower_border_end[1], sft.upper_border_begin(len(y))[1]
        Ps.append(_puissance(sft, y, p0, p1))
        ts.append(sft.t(len(y), p0, p1) + td)
        avants.append(np.full(p1 - p0, est_avant))
    return Bruit(sft.f, np.concatenate(Ps, axis=1), np.concatenate(ts), np.concatenate(avants), enr.sr)


def niveaux_bandes(P: np.ndarray, f: np.ndarray, bandes) -> np.ndarray:
    """Niveau (dB) de chaque bande pour chaque trame, (n_bandes, n_trames)."""
    return np.array([10 * np.log10(P[(f >= lo) & (f < hi)].mean(axis=0) + 1e-30) for lo, hi in bandes])


def tiers_octave(fmin: float = 25.0, fmax: float = 16000.0, f: np.ndarray | None = None, n_min: int = 1):
    """Bandes de tiers d'octave (bornes, centres en base 2) entre fmin et fmax.

    Si `f` est donné, seules les bandes contenant au moins `n_min` raies de la STFT sont
    gardées : en basse fréquence, une bande de tiers d'octave est plus étroite que l'écart
    entre raies (23,4 Hz) et peut n'en contenir aucune.
    """
    centres = 1000.0 * 2.0 ** (np.arange(-16, 15) / 3)
    centres = centres[(centres >= fmin) & (centres <= fmax)]
    bandes = [(c * 2 ** (-1 / 6), c * 2 ** (1 / 6)) for c in centres]
    if f is not None:
        garder = [((f >= lo) & (f < hi)).sum() >= n_min for lo, hi in bandes]
        bandes = [b for b, g in zip(bandes, garder) if g]
        centres = centres[np.array(garder)]
    return bandes, centres


def lisser_db(niveaux: np.ndarray, k: int) -> np.ndarray:
    """Moyenne glissante sur `k` trames, faite en puissance, de niveaux exprimés en dB."""
    if k <= 1:
        return niveaux
    return 10 * np.log10(uniform_filter1d(10 ** (niveaux / 10), k, axis=-1, mode="nearest"))


def dispersion(niveaux: np.ndarray, lissage_trames: int = 1) -> np.ndarray:
    """Écart entre les centiles 90 et 10 (dB) du niveau de chaque bande au cours du temps."""
    p10, p90 = np.percentile(lisser_db(niveaux, lissage_trames), [10, 90], axis=1)
    return p90 - p10


# --------------------------------------------------------------------------- méthode 1 : carte de SNR

def snr_db(P: np.ndarray, N: np.ndarray) -> np.ndarray:
    """Rapport (dB) entre la DSP et le bruit estimé ; N de forme (n_freq, 1) ou (n_freq, n_trames)."""
    return 10 * np.log10(P / N)


def integrer(P: np.ndarray, lissage: int, lissage_f: int = 1) -> np.ndarray:
    """Moyenne glissante de la DSP sur `lissage` trames et `lissage_f` raies : réduit la
    variance du bruit, donc le seuil."""
    if lissage <= 1 and lissage_f <= 1:
        return P
    return uniform_filter(P, size=(max(lissage_f, 1), max(lissage, 1)), mode="nearest")


def masque_detection(P: np.ndarray, seuil: np.ndarray, duree_min: int = 3) -> np.ndarray:
    """Points temps-fréquence au-dessus du seuil pendant au moins `duree_min` trames consécutives."""
    m = P > seuil
    if duree_min > 1:
        m = binary_opening(m, structure=np.ones((1, duree_min), bool))
    return m


# --------------------------------------------------------------------------- méthode 2 : passe-haut

def passe_haut(y: np.ndarray, sr: int, fc: float, ordre: int = 4, phase_nulle: bool = True) -> np.ndarray:
    """Butterworth passe-haut. À phase nulle (aller-retour), l'atténuation est celle d'un
    ordre 2 × `ordre` et aucun événement n'est décalé dans le temps."""
    sos = butter(ordre, fc, btype="highpass", fs=sr, output="sos")
    return (sosfiltfilt(sos, y) if phase_nulle else sosfilt(sos, y)).astype(np.float32)


def passe_bas(y: np.ndarray, sr: int, fc: float, ordre: int = 4, phase_nulle: bool = True) -> np.ndarray:
    """Butterworth passe-bas, le pendant de `passe_haut` : isole la bande sous `fc`."""
    sos = butter(ordre, fc, btype="lowpass", fs=sr, output="sos")
    return (sosfiltfilt(sos, y) if phase_nulle else sosfilt(sos, y)).astype(np.float32)


def bouffees(P: np.ndarray, f: np.ndarray, t: np.ndarray, niveau_ref: float, bande=(20.0, 150.0),
             seuil: float = 10.0, lissage: int = 5, duree_min: float = 0.03) -> list[dict]:
    """Bouffées d'une bande : passages continus où son niveau dépasse de `seuil` dB le niveau
    médian du bruit `niveau_ref` (niveaux lissés sur `lissage` trames).

    Pour chaque bouffée : instant `t` et niveau `pic` (dB au-dessus du bruit) du maximum,
    `duree` au-dessus du seuil, `largeur` à −6 dB sous le pic, temps de `montee` jusqu'au pic,
    `centroide` spectral entre 20 Hz et 1 kHz et rapport `medium_bf` (dB) de l'énergie entre
    150 Hz et 1 kHz à celle de la bande, mesurés sur la largeur à −6 dB.
    """
    niv = lisser_db(niveaux_bandes(P, f, [bande])[0], lissage) - niveau_ref
    lab, n = label(niv > seuil)
    dt = t[1] - t[0]
    large = (f >= 20) & (f <= 1000)
    medium = (f >= 150) & (f < 1000)
    dans_bande = (f >= bande[0]) & (f < bande[1])
    res = []
    for i in range(1, n + 1):
        idx = np.flatnonzero(lab == i)
        if len(idx) * dt < duree_min:
            continue
        pk = idx[np.argmax(niv[idx])]
        haut = idx[niv[idx] >= niv[pk] - 6]
        sel = slice(haut[0], haut[-1] + 1)
        S = P[large, sel].sum(axis=1)
        res.append(dict(t=float(t[pk]), pic=float(niv[pk]), duree=len(idx) * dt, largeur=(haut[-1] - haut[0] + 1) * dt,
                        montee=(pk - idx[0]) * dt, centroide=float((f[large] * S).sum() / S.sum()),
                        medium_bf=float(10 * np.log10(P[medium, sel].sum() / P[dans_bande, sel].sum()))))
    return res


def retard_groupe(fc: float, sr: int, f: np.ndarray, ordre: int = 4) -> np.ndarray:
    """Retard de groupe (s) du passe-haut causal aux fréquences `f` ; il est nul à phase nulle."""
    sos = butter(ordre, fc, btype="highpass", fs=sr, output="sos")
    f_fin = np.geomspace(max(1.0, fc / 20), sr / 2 * 0.99, 4000)
    _, h = freqz_sos(sos, worN=f_fin, fs=sr)
    gd = -np.gradient(np.unwrap(np.angle(h)), 2 * np.pi * f_fin)
    return np.interp(f, f_fin, gd)


def detection(r: TF, bruit: Bruit, q: float = 0.99, duree_min: int = 3, lissage: int = 1, cag: bool = True,
              bande_cag=(300.0, 10000.0), lissage_f: int = 1):
    """Méthode 1 appliquée à un extrait : (masque, g, N).

    La DSP de l'extrait et celle de la référence sont moyennées sur `lissage` trames et
    `lissage_f` raies ; le seuil est le centile `q` de la référence ainsi moyennée, multiplié
    par le gain du CAG estimé si `cag`. Les fréquences vides de la référence (codec) sont exclues.
    """
    N0 = bruit.moyenne()
    g = gain_cag(r.P, N0, bruit, bande_cag, dt=r.dt, valide=r.valide) if cag else np.ones(r.P.shape[1])
    seuil = np.quantile(integrer(bruit.P, lissage, lissage_f), q, axis=1)[:, None] * g[None, :]
    masque = masque_detection(integrer(r.P, lissage, lissage_f), seuil, duree_min) & bruit.valide_f[:, None]
    return masque, g, N0[:, None] * g[None, :]


def decalage_cameras(snr_a: np.ndarray, t_a: np.ndarray, snr_b: np.ndarray, t_b: np.ndarray, f: np.ndarray,
                     fenetre, bande=(300.0, 8000.0), n_freq: int = 240, max_t: float = 2.0, max_oct: float = 0.5):
    """Décalage (Δt en s, Δf en octave) qui superpose le mieux deux cartes de SNR, et corrélation obtenue.

    Les cartes, bornées à [0, 30] dB et ramenées sur une grille de fréquences logarithmique,
    sont intercorrélées en 2D sur la `fenetre` (temps depuis le décollage). Δt > 0 : la caméra A
    entend le son après la caméra B ; Δf > 0 : A l'entend plus aigu.
    """
    f_log = np.geomspace(bande[0], bande[1], n_freq)
    doct = np.log2(f_log[1] / f_log[0])
    i = np.rint(np.interp(f_log, f, np.arange(len(f)))).astype(int)
    dt = t_a[1] - t_a[0]
    t = np.arange(fenetre[0], fenetre[1], dt)

    def preparer(S, ts):
        S = np.clip(np.nan_to_num(S[i], nan=0.0), 0, 30)
        S = np.array([np.interp(t, ts, ligne) for ligne in S])
        return S - S.mean()

    a, b = preparer(snr_a, t_a), preparer(snr_b, t_b)
    C = correlate(a, b, mode="full", method="fft") / np.sqrt((a ** 2).sum() * (b ** 2).sum())
    lf = np.arange(-a.shape[0] + 1, a.shape[0]) * doct
    lt = np.arange(-a.shape[1] + 1, a.shape[1]) * dt
    sf, st = np.abs(lf) <= max_oct, np.abs(lt) <= max_t
    Cw = C[np.ix_(sf, st)]
    k, j = np.unravel_index(np.argmax(Cw), Cw.shape)
    return float(lt[st][j]), float(lf[sf][k]), float(Cw[k, j])


# --------------------------------------------------------------------------- méthode 3 : Wiener

def gain_cag(P: np.ndarray, N: np.ndarray, bruit: Bruit, bande=(300.0, 10000.0), q: float = 0.5,
             lissage: float = 0.5, dt: float = HOP / 48000, valide: np.ndarray | None = None) -> np.ndarray:
    """Gain du contrôle automatique de gain de la caméra, estimé trame par trame (≤ 1).

    Le CAG multiplie tout le signal, bruit compris, par un gain g(t). Hors des passages
    très bruyants, le signal utile n'occupe que peu de fréquences : le centile `q` sur les
    fréquences du rapport P/N suit donc le plancher de bruit, c'est-à-dire g(t). On le
    normalise par sa valeur médiane sur la référence (où g = 1), on le lisse sur `lissage`
    secondes et on le borne à 1 : la référence est prise au repos du CAG, gain maximal.
    Les trames non `valide` (bords complétés par des zéros) reprennent la valeur voisine.
    """
    m = (bruit.f >= bande[0]) & (bruit.f <= bande[1])
    c = np.median(np.quantile(bruit.P[m] / N[m, None], q, axis=0))
    r = np.quantile(P[m] / N[m, None], q, axis=0) / c
    if valide is not None and valide.any():
        i = np.flatnonzero(valide)
        r[: i[0]], r[i[-1] + 1:] = r[i[0]], r[i[-1]]
    k = max(1, int(round(lissage / dt)))
    r = np.exp(median_filter(np.log(np.maximum(r, 1e-6)), size=k, mode="nearest"))
    return np.minimum(r, 1.0)


def gain_wiener(P: np.ndarray, N: np.ndarray, a: float = 0.98, g_min: float = 0.1) -> np.ndarray:
    """Gain de Wiener ξ/(1+ξ), SNR a priori ξ « dirigé par la décision » (Ephraim et Malah, 1984).

    ξ(t) = a·G(t-1)²·γ(t-1) + (1-a)·max(γ(t)-1, 0), avec γ = P/N le SNR a posteriori.
    Le lissage par `a` limite le « bruit musical » ; `g_min` (−20 dB par défaut) borne
    l'atténuation pour garder un fond naturel.
    """
    N = np.broadcast_to(N, P.shape)
    gamma = P / N
    G = np.empty_like(P)
    xi = np.maximum(gamma[:, 0] - 1, 0)
    G[:, 0] = np.maximum(xi / (1 + xi), g_min)
    for k in range(1, P.shape[1]):
        xi = a * G[:, k - 1] ** 2 * gamma[:, k - 1] + (1 - a) * np.maximum(gamma[:, k] - 1, 0)
        G[:, k] = np.maximum(xi / (1 + xi), g_min)
    return G


def variation_db(P: np.ndarray, G: np.ndarray, sel_f: np.ndarray, sel_t: np.ndarray) -> float:
    """Variation de niveau (dB) apportée par le gain G sur une zone temps-fréquence."""
    zone = np.ix_(sel_f, sel_t)
    return float(10 * np.log10(np.sum(G[zone] ** 2 * P[zone]) / np.sum(P[zone])))


# --------------------------------------------------------------------------- chaîne complète

@dataclass
class Resultat:
    """Sorties de `filtrage_complet` pour un enregistrement."""

    nom: str
    t0: float            # décollage : origine des temps
    intervalle: tuple
    bruit: Bruit
    tf: TF
    N: np.ndarray        # bruit estimé, (n_freq, n_trames)
    g: np.ndarray        # gain du CAG estimé, (n_trames,)
    G: np.ndarray        # gain de Wiener
    y_brut: np.ndarray   # extrait avant filtrage
    y: np.ndarray        # extrait filtré
    seuil: np.ndarray    # seuil de détection, (n_freq, n_trames)
    masque: np.ndarray   # points significatifs

    @property
    def t_rel(self) -> np.ndarray:
        return self.tf.t - self.t0

    @cached_property
    def snr(self) -> np.ndarray:
        """SNR (dB) rapporté au bruit estimé ; NaN aux fréquences vides de la référence."""
        S = snr_db(self.tf.P, self.N)
        S[~self.bruit.valide_f] = np.nan
        return S


def filtrage_complet(enr: Enregistrement, intervalle, t0: float, fc: float | None = 150.0,
                     avant: float = 150.0, apres: float = 80.0, garde: float = 3.0, marge: float = 2.0,
                     bande_cag=(300.0, 10000.0), q_seuil: float = 0.99, duree_min: int = 3, lissage: int = 1,
                     a: float = 0.98, g_min: float = 0.1, surestimation: float = 1.0) -> Resultat:
    """Passe-haut à phase nulle, bruit de référence corrigé du CAG, Wiener et détection.

    `surestimation` multiplie le bruit vu par le Wiener (plus de réduction, plus de perte) ;
    la détection garde le bruit estimé tel quel.
    """
    pre = (lambda y: passe_haut(y, enr.sr, fc)) if fc else None
    bruit = reference_bruit(enr, intervalle, avant, apres, garde, pretraitement=pre)
    a0, b0 = intervalle
    y_brut, td = enr.extrait(a0 - marge, b0 + marge)
    y = pre(y_brut) if pre else y_brut
    r = tf(y, enr.sr, td)
    N0 = bruit.moyenne()
    g = gain_cag(r.P, N0, bruit, bande_cag, dt=r.dt, valide=r.valide)
    N = N0[:, None] * g[None, :]
    G = gain_wiener(r.P, surestimation * N, a, g_min)
    seuil = np.quantile(integrer(bruit.P, lissage), q_seuil, axis=1)[:, None] * g[None, :]
    masque = masque_detection(integrer(r.P, lissage), seuil, duree_min) & bruit.valide_f[:, None]
    if fc:  # la bande coupée par le passe-haut est hors analyse
        masque &= (r.f >= fc)[:, None]
    return Resultat(enr.nom, t0, tuple(intervalle), bruit, r, N, g, G, y_brut, reconstruire(r, G), seuil, masque)


# --------------------------------------------------------------------------- affichage et écoute

def image_tf(ax, M: np.ndarray, f: np.ndarray, t: np.ndarray, vmin=None, vmax=None, cmap="magma",
             sr: int = 48000, fmin: float = 20.0, n_freq: int = 320, origine: float = 0.0,
             plus_proche: bool = False, **kw):
    """Affiche une grandeur temps-fréquence (n_freq, n_trames) sur un axe de fréquences logarithmique.

    `plus_proche` reprend la raie la plus proche au lieu d'interpoler : à utiliser pour des
    catégories ou des valeurs NaN (affichées transparentes).
    """
    f_log = np.geomspace(fmin, sr / 2, n_freq)
    idx = np.interp(f_log, f, np.arange(len(f)))
    M = np.asarray(M, dtype=np.float32)
    if plus_proche:
        Mi = M[np.rint(idx).astype(int)]
    else:
        i0 = np.floor(idx).astype(int)
        i1 = np.minimum(i0 + 1, len(f) - 1)
        w = (idx - i0)[:, None]
        Mi = M[i0] * (1 - w) + M[i1] * w
    dt = t[1] - t[0]
    im = ax.imshow(Mi, origin="lower", aspect="auto", cmap=cmap, vmin=vmin, vmax=vmax, interpolation="nearest",
                   extent=(t[0] - dt / 2 - origine, t[-1] + dt / 2 - origine, np.log2(fmin), np.log2(sr / 2)), **kw)
    axe_frequence_log(ax, sr, fmin)
    return im


TRANSPOSITIONS = [("normale", 1), ("+1 octave (lecture ×2)", 2), ("+2 octaves (lecture ×4)", 4)]


def ecoute_extraits(extraits: dict, sr: int = 48000) -> W.VBox:
    """Lecteur pour plusieurs extraits, chacun en plusieurs versions : {extrait: {version: signal}}.

    Par défaut, les versions d'un extrait sont mises à la même échelle, pour que leurs niveaux
    restent comparables. « Normaliser » amplifie chaque version jusqu'à la pleine échelle, utile
    pour un passage faible. « Hauteur » accélère la lecture pour monter les graves d'une ou deux
    octaves : un haut-parleur d'ordinateur ne restitue presque rien sous 100 Hz.
    """
    noms = list(extraits)
    w_extrait = W.Dropdown(options=noms, description="Extrait", layout=W.Layout(width="420px"))
    w_version = W.ToggleButtons(options=list(extraits[noms[0]]), description="Version")
    w_hauteur = W.Dropdown(options=TRANSPOSITIONS, value=1, description="Hauteur")
    w_norm = W.Checkbox(value=False, description="Normaliser chaque version")
    bouton = W.Button(description="Écouter", icon="play")
    sortie = W.Output()

    def maj_versions(change):
        w_version.options = list(extraits[change["new"]])

    def jouer(_):
        versions = extraits[w_extrait.value]
        y = versions[w_version.value]
        crete = max(float(np.max(np.abs(v))) for v in versions.values()) or 1.0
        sortie.clear_output()
        sortie.append_stdout(f"{w_extrait.value} — {w_version.value} ({len(y) / sr:.1f} s)\n")
        if w_norm.value:
            sortie.append_display_data(Audio(y, rate=sr * w_hauteur.value, autoplay=True, normalize=True))
        else:
            sortie.append_display_data(Audio(np.clip(y / crete, -1, 1), rate=sr * w_hauteur.value,
                                             autoplay=True, normalize=False))

    w_extrait.observe(maj_versions, names="value")
    bouton.on_click(jouer)
    lignes = [W.HBox([w_version]), W.HBox([w_hauteur, w_norm, bouton]), sortie]
    return W.VBox(([w_extrait] if len(noms) > 1 else []) + lignes)

