"""Bruit des moteurs de SP-02 (section 8 de ``etude_spectrale.ipynb``).

Le niveau sonore reçu à la rampe est ramené au niveau de la source en retirant l'atténuation par
la distance (divergence sphérique, −20 log r), la distance venant du modèle de trajectoire
(``trajectoire.py``). On en tire la fin de combustion du premier étage et le niveau qu'aurait eu le
moteur du second étage s'il s'était allumé.
"""

from __future__ import annotations

import numpy as np
from matplotlib.patches import Rectangle

import trajectoire as tj

# Chronologies prévues du séquenceur (rapport, chapitre 2, « Chronologies de vol »), en s depuis le décollage.
# Chaque ligne : (nature, début, fin, libellé) ; nature : « action » (barre pleine), « fenetre » (fenêtre de
# détection, hachurée), « evenement » (losange, instant nominal) ou « echec » (croix : la fenêtre se ferme sans
# que l'événement soit constaté).
SCENARIOS = {
    "propulsion, étage 1": [("action", 0.0, 3.5, "combustion"), ("fenetre", 3.5, 3.7, "extinction 3,5–3,7")],
    "séparation (commune)": [("evenement", 2.0, None, "sepa_unlock 2,0"), ("action", 2.0, 3.6, "déverrouillage"),
                             ("fenetre", 3.6, 7.0, "FT_sepa 3,6–7,0"), ("evenement", 4.3, None, "sepa_release 4,3")],
    "aérofreins (commun)": [("evenement", 3.6, None, "af 3,6"), ("action", 3.6, 4.1, "déploiement 3,6–4,1")],
    "SCE_2": [("echec", 7.0, None, "séparation non constatée")],
    "SCE_1.2": [("evenement", 4.1, None, "sepa_detected 4,1"), ("fenetre", 4.1, 10.3, "FT_attitude 4,1–10,3")],
    "SCE_1.1": [("evenement", 4.1, None, None), ("fenetre", 4.1, 5.0, None),
                ("evenement", 5.0, None, "ignition ≈ 5,0"), ("fenetre", 5.0, 10.3, "FT_ignition_detect 5,0–10,3")],
    "SCE_0": [("evenement", 4.1, None, None), ("fenetre", 4.1, 5.0, None), ("evenement", 5.0, None, None),
              ("fenetre", 5.0, 5.2, None), ("evenement", 5.2, None, "ignition_detected ≈ 5,2"),
              ("action", 5.0, 5.8, "combustion étage 2 5,0–5,8")],
}


def tracer_scenarios(ax, t_max: float = 8.0):
    """Chronogramme des scénarios prévus : fenêtres hachurées en haut de chaque ligne, actions en bas,
    instants nominaux en losanges au milieu (convention des chronogrammes du rapport)."""
    noms = list(SCENARIOS)
    for i, nom in enumerate(noms):
        y = len(noms) - 1 - i
        for nature, t1, t2, lib in SCENARIOS[nom]:
            if nature == "fenetre":
                ax.add_patch(Rectangle((t1, y + 0.10), min(t2, t_max) - t1, 0.30, facecolor="none", edgecolor="tab:blue",
                                       hatch="///", lw=0.8))
                if lib:
                    etroite = t2 - t1 < 0.6        # libellé à droite d'une fenêtre trop étroite pour le contenir
                    ax.text(t2 + 0.05 if etroite else t1 + 0.05, y + 0.25, lib, fontsize=7, va="center", color="tab:blue",
                            bbox=None if etroite else dict(facecolor="white", edgecolor="none", pad=0.5, alpha=0.8))
            elif nature == "action":
                ax.add_patch(Rectangle((t1, y - 0.40), t2 - t1, 0.26, color="0.6", lw=0))
                if lib:
                    large = t2 - t1 > 1.2
                    ax.text(t1 + 0.05 if large else t2 + 0.05, y - 0.27, lib, fontsize=7, va="center",
                            color="white" if large else "0.3")
            elif nature == "evenement":
                ax.plot(t1, y - 0.03, "D", color="tab:red", ms=5, zorder=3)
                if lib:
                    ax.text(t1 + 0.07, y - 0.03, lib, fontsize=7, va="center", color="tab:red")
            elif nature == "echec":
                ax.plot(t1, y, "x", color="k", ms=7, mew=1.5, zorder=3)
                ax.text(t1 - 0.08, y, lib, fontsize=7, va="center", ha="right")
    ax.set_yticks(range(len(noms)))
    ax.set_yticklabels(noms[::-1], fontsize=8)
    ax.set_ylim(-0.6, len(noms) - 0.4)
    ax.set_xlim(0, t_max)


def propagation(tr: tj.Trajectoire, c: float, t_recu: np.ndarray):
    """Instant d'émission et distance à la caméra du son reçu aux instants `t_recu`."""
    t_r, _, _, r, _ = tj.son_recu(tr, c)
    ok = np.concatenate([[True], np.diff(t_r) > 0])
    return np.interp(t_recu, t_r[ok], tr.t[ok]), np.interp(t_recu, t_r[ok], r[ok])


def niveau_source(niveau_recu: np.ndarray, r: np.ndarray) -> np.ndarray:
    """Niveau ramené à 1 m de la source : on ajoute l'atténuation par divergence sphérique."""
    return niveau_recu + 20 * np.log10(r)


def poussee(sim: dict, branche: str = "BETA", t_dep: float | None = None):
    """Courbe de poussée d'une simulation OpenRocket, temps comptés depuis le départ : (t, F)."""
    b = sim[branche]
    t_dep = tj.evenement(b, "liftoff") if t_dep is None else t_dep
    return b["donnees"]["Temps"] - t_dep, np.nan_to_num(b["donnees"]["Poussée"])


def trois_segments(t: np.ndarray, y: np.ndarray, debuts, durees):
    """Plateau, décroissance linéaire, plancher : (t1, t2, niveau du plateau, niveau du plancher).

    Pour chaque couple (début t1, durée t2 − t1) des grilles, les deux niveaux sont ajustés par
    moindres carrés ; on garde le couple d'écart quadratique minimal.
    """
    meilleur = (np.inf, None)
    for t1 in debuts:
        for d in durees:
            w = np.clip((t - t1) / d, 0.0, 1.0)
            A = np.column_stack([1 - w, w])
            coef = np.linalg.lstsq(A, y, rcond=None)[0]
            e = float(np.sum((A @ coef - y) ** 2))
            if e < meilleur[0]:
                meilleur = (e, (float(t1), float(t1 + d), float(coef[0]), float(coef[1])))
    return meilleur[1]


def niveau_attendu(tr: tj.Trajectoire, c: float, t_allumage: float, t_F: np.ndarray, F: np.ndarray,
                   calibration: float):
    """Niveau reçu qu'aurait un moteur de poussée F(t − t_allumage) porté par `tr` : (t_reçu, niveau).

    Le niveau de la source suit 10 log F (puissance acoustique proportionnelle à la poussée, à
    vitesse d'éjection égale), décalé de `calibration` (dB), puis atténué de 20 log r.
    """
    t_r, _, _, r, _ = tj.son_recu(tr, c)
    Fi = np.interp(tr.t - t_allumage, t_F, F, left=0.0, right=0.0)
    sel = Fi > 1.0                                   # pendant la combustion
    niveau = calibration + 10 * np.log10(Fi[sel]) - 20 * np.log10(r[sel])
    return t_r[sel], niveau
