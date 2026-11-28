"""Dynamique des sifflements du vol SP-02 (section 7 de ``etude_spectrale.ipynb``).

Suivi des crêtes de fréquence par programmation dynamique, comparaison des crêtes entre caméras
et filtre passe-bande suiveur qui isole chaque sifflement. Le lien avec le mouvement de la fusée
est dans ``trajectoire.py``.
"""

from __future__ import annotations

from dataclasses import dataclass

import numpy as np
from scipy.ndimage import uniform_filter, uniform_filter1d


def carte_lissee(P: np.ndarray, N: np.ndarray, valide_f: np.ndarray | None = None,
                 lissage_f: int = 3, lissage_t: int = 5) -> np.ndarray:
    """SNR (dB) après moyenne de la DSP sur `lissage_f` raies × `lissage_t` trames."""
    S = 10 * np.log10(uniform_filter(P, size=(lissage_f, lissage_t), mode="nearest") / N)
    if valide_f is not None:
        S[~valide_f] = np.nan
    return S


# --------------------------------------------------------------------------- crêtes

@dataclass
class Crete:
    """Trajet de la crête la plus forte d'une zone temps-fréquence."""

    nom: str
    t: np.ndarray    # s, temps depuis le décollage
    f: np.ndarray    # Hz
    snr: np.ndarray  # dB, SNR lissé le long du trajet
    seuil: float     # dB, SNR minimal pour un point fiable

    @property
    def fiable(self) -> np.ndarray:
        return self.snr >= self.seuil

    def points(self):
        """Instants et fréquences des points fiables."""
        return self.t[self.fiable], self.f[self.fiable]


def bornes_zone(zone_t, zone_f, t: np.ndarray):
    """Bornes basse et haute (Hz) d'une zone de recherche aux instants `t`.

    `zone_f` vaut (f_bas, f_haut) pour une zone rectangulaire, ou ((f_bas, f_haut) au début,
    (f_bas, f_haut) à la fin) pour une bande inclinée qui suit un sifflement : ses bornes varient
    alors linéairement, en échelle logarithmique, entre les deux instants de `zone_t`.
    """
    if np.ndim(zone_f[0]) == 0:
        return np.full(len(t), float(zone_f[0])), np.full(len(t), float(zone_f[1]))
    (b1, h1), (b2, h2) = zone_f
    x = np.clip((np.asarray(t) - zone_t[0]) / (zone_t[1] - zone_t[0]), 0.0, 1.0)
    return b1 * (b2 / b1) ** x, h1 * (h2 / h1) ** x


def contour_zone(zone_t, zone_f, n: int = 50):
    """Contour fermé d'une zone de recherche, en (temps, log2 fréquence), pour la tracer."""
    tt = np.linspace(zone_t[0], zone_t[1], n)
    bas, haut = bornes_zone(zone_t, zone_f, tt)
    return np.r_[tt, tt[::-1], tt[:1]], np.log2(np.r_[bas, haut[::-1], bas[:1]])


def grille_zone(S: np.ndarray, f: np.ndarray, t: np.ndarray, zone_t, zone_f, par_octave: int = 48):
    """Carte de SNR `S` ramenée sur la grille de recherche d'une zone : (instants, fréquences, M).

    Les fréquences sont espacées de 1/`par_octave` d'octave ; M (dB) est borné à [−10, 30] dB et
    vaut −100 dB hors de la bande (cases exclues du trajet).
    """
    sel = (t >= zone_t[0]) & (t <= zone_t[1])
    bas, haut = bornes_zone(zone_t, zone_f, t[sel])
    K = int(np.log2(haut.max() / bas.min()) * par_octave) + 1
    f_log = bas.min() * 2 ** (np.arange(K) / par_octave)
    idx = np.interp(f_log, f, np.arange(len(f)))
    i0 = np.floor(idx).astype(int)
    w = (idx - i0)[:, None]
    M = S[i0][:, sel] * (1 - w) + S[np.minimum(i0 + 1, len(f) - 1)][:, sel] * w
    M = np.clip(np.nan_to_num(M, nan=-10.0), -10.0, 30.0)
    hors = (f_log[:, None] < bas[None, :] * 0.999) | (f_log[:, None] > haut[None, :] * 1.001)
    M[hors] = -100.0
    return t[sel], f_log, M


def suivre_crete(S: np.ndarray, f: np.ndarray, t: np.ndarray, zone_t, zone_f, nom: str = "",
                 par_octave: int = 48, saut: int = 2, penalite: float = 0.3, seuil: float = 8.0) -> Crete:
    """Crête la plus forte de la zone, par programmation dynamique (algorithme de Viterbi).

    La carte de SNR `S` est ramenée sur une grille de `par_octave` fréquences par octave
    (`grille_zone`). On cherche le trajet, une fréquence par trame, qui maximise la somme des SNR
    rencontrés moins une pénalité `penalite`·d² pour chaque saut de d cases d'une trame à la
    suivante (au plus `saut` cases, soit 3 % de fréquence par trame). Un sifflement, continu et
    lisse, donne un trajet de SNR élevé ; dans le bruit, aucun trajet ne se détache. La zone peut
    être une bande inclinée (voir `bornes_zone`) : hors de la bande, les cases sont exclues.
    """
    t_sel, f_log, M = grille_zone(S, f, t, zone_t, zone_f, par_octave)
    K = len(f_log)
    T = M.shape[1]
    score = M[:, 0].copy()
    arriere = np.zeros((K, T), np.int16)
    for j in range(1, T):
        meilleur = np.full(K, -np.inf)
        choix = np.zeros(K, np.int16)
        for d in range(-saut, saut + 1):
            precedent = np.full(K, -np.inf)
            if d > 0:
                precedent[d:] = score[:-d]
            elif d < 0:
                precedent[:d] = score[-d:]
            else:
                precedent = score
            c = precedent - penalite * d * d
            mieux = c > meilleur
            meilleur[mieux] = c[mieux]
            choix[mieux] = d
        arriere[:, j] = choix
        score = meilleur + M[:, j]
    chemin = np.zeros(T, int)
    chemin[-1] = int(np.argmax(score))
    for j in range(T - 1, 0, -1):
        chemin[j - 1] = chemin[j] - arriere[chemin[j], j]
    return Crete(nom, t_sel, f_log[chemin], M[chemin, np.arange(T)], seuil)


def presence_le_long(crete: Crete, S_autre: np.ndarray, f: np.ndarray, t_autre: np.ndarray,
                     tol_oct: float = 1 / 12, decal_oct: float = 0.0) -> np.ndarray:
    """SNR maximal de l'autre caméra à ±`tol_oct` octave de la crête, à chaque instant de celle-ci.

    Sert à savoir si un sifflement suivi sur une caméra se retrouve sur l'autre. `decal_oct`
    transpose la recherche (±0,5 octave) pour mesurer ce qu'on trouverait par hasard.
    """
    j = np.clip(np.searchsorted(t_autre, crete.t), 0, len(t_autre) - 1)
    lf = np.log2(np.maximum(f, 1.0))
    centre = np.log2(crete.f) + decal_oct
    out = np.full(len(crete.t), -np.inf)
    for k in range(len(crete.t)):
        sel = np.abs(lf - centre[k]) <= tol_oct
        if sel.any():
            v = S_autre[sel, j[k]]
            if np.isfinite(v).any():
                out[k] = np.nanmax(v)
    return out


def rapport(c1: Crete, c2: Crete):
    """Rapport f1/f2 aux instants où les deux crêtes sont fiables : (t, rapport)."""
    t1, f1 = c1.points()
    t2, f2 = c2.points()
    communs, i1, i2 = np.intersect1d(np.round(t1, 4), np.round(t2, 4), return_indices=True)
    return communs, f1[i1] / f2[i2]


# --------------------------------------------------------------------------- filtre suiveur

def masque_suiveur(cretes: list[Crete], f: np.ndarray, t: np.ndarray, largeur_oct: float = 1 / 12,
                   fondu: float = 0.05) -> np.ndarray:
    """Gain (n_freq, n_trames) d'un passe-bande qui suit chaque crête.

    Autour de la fréquence de la crête, le gain suit une cloche en échelle logarithmique, à
    −6 dB à ±`largeur_oct` octave. Il n'est actif qu'aux instants fiables de la crête, avec un
    fondu de `fondu` secondes à l'ouverture et à la fermeture pour éviter les claquements.
    Plusieurs crêtes se combinent par le maximum de leurs gains.
    """
    sigma = largeur_oct / np.sqrt(2 * np.log(2))
    dt = t[1] - t[0]
    k = max(1, int(round(fondu / dt)))
    G = np.zeros((len(f), len(t)), np.float32)
    lf = np.log2(np.maximum(f, 1.0))[:, None]
    for c in cretes:
        dans = (t >= c.t[0]) & (t <= c.t[-1])
        fc = np.interp(t, c.t, c.f)
        actif = np.interp(t, c.t, c.fiable.astype(float)) * dans
        actif = uniform_filter1d(actif, k, mode="nearest")
        cloche = np.exp(-0.5 * ((lf - np.log2(fc)[None, :]) / sigma) ** 2)
        G = np.maximum(G, (cloche * actif[None, :]).astype(np.float32))
    return G
