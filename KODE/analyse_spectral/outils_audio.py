"""Outils d'analyse audio du vol SP-02.

Chargement des enregistrements, enveloppe RMS, recherche d'instants candidats,
spectrogramme à résolution adaptée, marques (instants et intervalles d'étude)
et sélecteur interactif pour Jupyter, avec le backend ``%matplotlib widget`` (ipympl).
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

import ipywidgets as W
import matplotlib.pyplot as plt
import numpy as np
import soundfile as sf
from IPython.display import Audio, display
from matplotlib.patches import Rectangle
from scipy.signal import find_peaks

PAS_ENVELOPPE = 0.01  # s, pas de l'enveloppe RMS de la vue d'ensemble
EVENEMENTS = ["decollage", "fin_combustion", "separation", "parachute", "impact"]
INTERVALLES = ["vol", "combustion", "descente", "bruit_de_fond"]
FENETRES = [  # (libellé, largeur en s) proposés par le curseur de zoom
    ("tout", None), ("5 min", 300.0), ("2 min", 120.0), ("1 min", 60.0),
    ("30 s", 30.0), ("10 s", 10.0), ("5 s", 5.0), ("2 s", 2.0), ("1 s", 1.0),
    ("0,5 s", 0.5), ("0,2 s", 0.2), ("0,1 s", 0.1), ("50 ms", 0.05),
]
FENETRE_MIN = 0.02       # s, largeur minimale accessible par la loupe
ECOUTE_MAX = 60.0        # s, durée maximale jouée par le bouton « Écouter »
MARGE_INTERVALLE = 0.03  # part de l'intervalle ajoutée de chaque côté en vue « Intervalle »
SEUIL_GLISSER = 5        # px : en deçà, appuyer-relâcher est un clic ; au-delà, un glisser
GRADUATIONS_HZ = [32, 63, 125, 250, 500, 1000, 2000, 4000, 8000, 16000]


# --------------------------------------------------------------------------- données

@dataclass
class Enregistrement:
    """Signal mono d'un enregistrement et son enveloppe RMS en dB."""

    nom: str
    sr: int
    y: np.ndarray
    t_env: np.ndarray = field(init=False, repr=False)
    env_db: np.ndarray = field(init=False, repr=False)

    def __post_init__(self):
        self.t_env, self.env_db = enveloppe_db(self.y, self.sr)

    @property
    def duree(self) -> float:
        return len(self.y) / self.sr

    def extrait(self, t0: float, t1: float) -> tuple[np.ndarray, float]:
        """Échantillons entre t0 et t1 (s) et instant réel du premier échantillon."""
        i0 = max(0, int(round(t0 * self.sr)))
        i1 = min(len(self.y), int(round(t1 * self.sr)))
        return self.y[i0:i1], i0 / self.sr


def charger(chemin) -> Enregistrement:
    """Charge un fichier audio à sa fréquence native et le ramène en mono."""
    chemin = Path(chemin)
    y, sr = sf.read(chemin, dtype="float32", always_2d=True)
    return Enregistrement(chemin.stem, sr, y.mean(axis=1))


class Marques:
    """Instants et intervalles d'étude marqués, par enregistrement, conservés en JSON.

    Format du fichier :
    ``{"GH020417": {"instants": {"decollage": 678.645}, "intervalles": {"vol": [678.5, 712.0]}}}``.
    L'ancien format, ``{"GH020417": {"decollage": 678.645}}``, est relu comme des instants
    et réécrit au nouveau format au premier enregistrement.
    """

    def __init__(self, chemin=None):
        self.chemin = Path(chemin) if chemin else None
        self.donnees: dict[str, dict[str, dict]] = {}
        if self.chemin and self.chemin.exists():
            for nom, v in json.loads(self.chemin.read_text(encoding="utf-8")).items():
                if "instants" in v or "intervalles" in v:
                    self.donnees[nom] = {
                        "instants": {k: float(t) for k, t in v.get("instants", {}).items()},
                        "intervalles": {k: [float(a), float(b)] for k, (a, b) in v.get("intervalles", {}).items()},
                    }
                else:  # ancien format : {evenement: instant}
                    self.donnees[nom] = {"instants": {k: float(t) for k, t in v.items()}, "intervalles": {}}

    def instants(self, nom: str) -> dict[str, float]:
        return self.donnees.get(nom, {}).get("instants", {})

    def intervalles(self, nom: str) -> dict[str, list[float]]:
        return self.donnees.get(nom, {}).get("intervalles", {})

    def instant(self, nom: str, evenement: str):
        """Instant marqué (s), ou None."""
        return self.instants(nom).get(evenement)

    def intervalle(self, nom: str, nom_intervalle: str):
        """Bornes (début, fin) en s, ou None."""
        b = self.intervalles(nom).get(nom_intervalle)
        return tuple(b) if b is not None else None

    def marquer_instant(self, nom: str, evenement: str, t: float):
        self._entree(nom)["instants"][evenement] = round(float(t), 4)
        self.enregistrer()

    def marquer_intervalle(self, nom: str, nom_intervalle: str, debut: float, fin: float):
        self._entree(nom)["intervalles"][nom_intervalle] = [round(float(debut), 4), round(float(fin), 4)]
        self.enregistrer()

    def enregistrer(self):
        if self.chemin:
            self.chemin.write_text(json.dumps(self.donnees, indent=2, ensure_ascii=False, sort_keys=True),
                                   encoding="utf-8")

    def _entree(self, nom):
        return self.donnees.setdefault(nom, {"instants": {}, "intervalles": {}})


# --------------------------------------------------------------------------- calculs

def enveloppe_db(y: np.ndarray, sr: int, pas: float = PAS_ENVELOPPE):
    """RMS sur des trames jointives de `pas` secondes, en dB pleine échelle."""
    hop = int(round(pas * sr))
    n = len(y) // hop
    trames = y[: n * hop].reshape(n, hop)
    rms = np.sqrt(np.einsum("ij,ij->i", trames, trames) / hop)
    t = (np.arange(n) + 0.5) * hop / sr
    return t, 20 * np.log10(rms + 1e-9)


def candidats(enr: Enregistrement, duree_moy: float = 3.0, ecart_min: float = 10.0, n: int = 6):
    """Instants où le niveau moyen saute le plus durablement.

    Le score d'un instant est le niveau moyen (dB) des `duree_moy` secondes suivantes
    moins celui des `duree_moy` précédentes : un départ moteur donne un saut de plusieurs
    dizaines de dB, un bruit bref (voix, claquement) beaucoup moins.
    Retourne une liste [(instant en s, saut en dB)] triée par saut décroissant.
    """
    db = enr.env_db.astype(np.float64)
    k = int(round(duree_moy / PAS_ENVELOPPE))
    cum = np.concatenate([[0.0], np.cumsum(db)])
    i = np.arange(k, len(db) - k)
    saut = (cum[i + k] - 2 * cum[i] + cum[i - k]) / k
    pics, _ = find_peaks(saut, distance=max(1, int(ecart_min / PAS_ENVELOPPE)))
    pics = pics[np.argsort(saut[pics])[::-1][:n]]
    return [(float(enr.t_env[i[p]] - PAS_ENVELOPPE / 2), float(saut[p])) for p in pics]


def spectrogramme_log(y: np.ndarray, sr: int, n_col: int = 1000, n_freq: int = 320, fmin: float = 20.0):
    """Spectrogramme (DSP en dB) sur une grille de fréquences logarithmique.

    Le pas d'analyse s'adapte à la longueur de l'extrait pour produire environ `n_col`
    colonnes : trames recouvrantes (512 à 4096 points) pour un extrait court, puissance
    moyennée sur des trames jointives de 2048 points pour un extrait long.

    Retourne (S [n_freq, colonnes], f [n_freq], (x0, x1)) où x0 et x1 bornent l'image
    en secondes par rapport au premier échantillon de l'extrait.
    """
    N = len(y)
    pas = N / n_col
    if pas <= 2048:
        hop = max(8, int(pas))
        n_fft = int(np.clip(2 ** np.ceil(np.log2(4 * hop)), 512, 4096))
        groupe = 1
    else:
        hop = n_fft = 2048
        groupe = int(round(pas / 2048))

    y_pad = np.pad(y, (n_fft // 2, n_fft // 2))  # trames centrées sur leur instant
    trames = np.lib.stride_tricks.sliding_window_view(y_pad, n_fft)[::hop]
    n_tr = (len(trames) // groupe) * groupe
    fen = np.hanning(n_fft).astype(np.float32)
    P = np.empty((n_tr // groupe, n_fft // 2 + 1), dtype=np.float32)
    bloc = max(groupe, (4096 // groupe) * groupe)  # trames traitées à la fois (mémoire)
    for a in range(0, n_tr, bloc):
        b = min(a + bloc, n_tr)
        X = np.fft.rfft(trames[a:b] * fen, axis=1)
        p = (X.real ** 2 + X.imag ** 2).astype(np.float32)
        P[a // groupe: b // groupe] = p.reshape(-1, groupe, p.shape[1]).mean(axis=1)
    P /= sr * np.sum(fen.astype(np.float64) ** 2)
    S = 10 * np.log10(P + 1e-20)

    f = np.fft.rfftfreq(n_fft, 1 / sr)
    f_log = np.geomspace(fmin, sr / 2, n_freq)
    idx = np.interp(f_log, f, np.arange(len(f)))
    i0 = np.floor(idx).astype(int)
    i1 = np.minimum(i0 + 1, len(f) - 1)
    w = (idx - i0).astype(np.float32)
    S_log = S[:, i0] * (1 - w) + S[:, i1] * w

    x0 = -0.5 * hop / sr
    x1 = (S_log.shape[0] * groupe - 0.5) * hop / sr
    return S_log.T, f_log, (x0, x1)


def forme_onde(y: np.ndarray, t_debut: float, sr: int, n_pts: int = 2000):
    """Tracé de la forme d'onde : brute si l'extrait est court, enveloppe min/max sinon."""
    if len(y) <= 2 * n_pts:
        return t_debut + np.arange(len(y)) / sr, y
    k = int(np.ceil(len(y) / n_pts))  # échantillons par bloc
    n = len(y) // k
    blocs = y[: k * n].reshape(n, k)
    t = t_debut + (np.arange(n) + 0.5) * k / sr
    # trait vertical min→max par bloc : une seule ligne qui paraît remplie
    return np.repeat(t, 2), np.column_stack([blocs.min(axis=1), blocs.max(axis=1)]).ravel()


# --------------------------------------------------------------------------- tracés

def axe_frequence_log(ax, sr: int, fmin: float = 20.0):
    """Axe vertical en log2(f) gradué en Hz, pour les images de `spectrogramme_log`."""
    ax.set_ylim(np.log2(fmin), np.log2(sr / 2))
    ax.set_yticks(np.log2(GRADUATIONS_HZ), [f"{f // 1000}k" if f >= 1000 else str(f) for f in GRADUATIONS_HZ])
    ax.set_ylabel("Fréquence (Hz)")


def tracer_spectrogramme(ax, enr: Enregistrement, t0: float, t1: float, origine: float = 0.0,
                         dynamique: float = 80.0, n_col: int = 1500):
    """Spectrogramme de [t0, t1] sur `ax`, temps comptés depuis `origine` (ex. le décollage)."""
    seg, t_debut = enr.extrait(t0, t1)
    S, _, (x0, x1) = spectrogramme_log(seg, enr.sr, n_col=n_col)
    haut = np.percentile(S, 99.8)
    im = ax.imshow(S, origin="lower", aspect="auto", cmap="magma", interpolation="nearest",
                   extent=(t_debut + x0 - origine, t_debut + x1 - origine, np.log2(20), np.log2(enr.sr / 2)),
                   vmin=haut - dynamique, vmax=haut)
    axe_frequence_log(ax, enr.sr)
    ax.set_xlim(t0 - origine, t1 - origine)
    return im


# --------------------------------------------------------------------------- outil

class Selecteur:
    """Choix interactif d'instants et d'intervalles d'étude dans un ou plusieurs enregistrements.

    Trois graphes : vue d'ensemble (niveau RMS sur tout le fichier, partie affichée en jaune),
    spectrogramme et forme d'onde de la partie affichée. Deux vues :

    * « Centrée » : fenêtre de largeur choisie, centrée sur le curseur (rouge, cyan sur le
      spectrogramme) ;
    * « Intervalle » : l'intervalle d'étude en cours (orange), avec une petite marge.

    « Marquer » enregistre l'instant du curseur (trait vert pointillé) ; « Enregistrer »
    enregistre l'intervalle en cours sous son nom.
    """

    def __init__(self, enregistrements: dict[str, Enregistrement], evenement: str = "decollage",
                 fichier_marques=None, fenetre: float = 30.0, intervalle: str = "vol"):
        if isinstance(enregistrements, Enregistrement):
            enregistrements = {enregistrements.nom: enregistrements}
        self.enregistrements = enregistrements
        self.marques = Marques(fichier_marques)
        self._sync = False          # vrai pendant une mise à jour programmée des widgets
        self._maj_en_cours = False
        self._appui = None          # (x en px, x en s, axe) au moment de l'appui souris
        self._dernier_px = None     # dernière position (px) de la souris pendant un glisser
        self._vue_calculee = None   # bornes du dernier spectrogramme calculé
        self._artistes_marques = []

        nom = next(iter(enregistrements))
        self.enr = enregistrements[nom]
        self.largeur = min(fenetre, self.enr.duree)
        self.t = 0.0
        self.vue = "centree"
        self.brouillon = None       # intervalle en cours (début, fin), enregistré ou non

        self._construire_widgets(nom, evenement, intervalle)
        self._construire_figure()
        self._choisir_fichier(nom)

    # ------------------------------------------------------------- construction

    def _construire_widgets(self, nom, evenement, intervalle):
        ligne = W.Layout(flex_flow="row wrap", align_items="center")
        self.w_fichier = W.Dropdown(options=list(self.enregistrements), value=nom, description="Fichier")
        self.w_candidat = W.Dropdown(description="Aller à", layout=W.Layout(width="420px"))
        self.w_t = W.FloatSlider(min=0.0, max=self.enr.duree, step=0.001, readout_format=".3f",
                                 continuous_update=False, description="Instant (s)",
                                 layout=W.Layout(width="98%"))
        self.w_vue = W.ToggleButtons(options=[("Centrée", "centree"), ("Intervalle", "intervalle")],
                                     value="centree", description="Vue",
                                     style={"button_width": "80px"},
                                     tooltips=["Fenêtre centrée sur le curseur", "Intervalle d'étude en cours"])
        options_fenetre = [(lib, v if v is not None else self.enr.duree) for lib, v in FENETRES]
        self.w_fenetre = W.SelectionSlider(options=options_fenetre, value=self._fenetre_proche(self.largeur),
                                           description="Fenêtre", continuous_update=False,
                                           layout=W.Layout(width="380px"))
        self.w_decalages = []
        for texte, fraction in [("◀◀", -1 / 5), ("◀", -1 / 100), ("▶", 1 / 100), ("▶▶", 1 / 5)]:
            b = W.Button(description=texte, layout=W.Layout(width="48px"),
                         tooltip=f"Décale le curseur de {abs(fraction):.0%} de la partie affichée")
            b.on_click(lambda _, f=fraction: self._aller(self.t + f * self._largeur_affichee()))
            self.w_decalages.append(b)

        self.w_evenement = W.Combobox(value=evenement, options=EVENEMENTS, description="Événement",
                                      ensure_option=False, layout=W.Layout(width="260px"))
        self.w_marquer = W.Button(description="Marquer", button_style="success", icon="map-marker",
                                  tooltip="Enregistre l'instant du curseur sous ce nom d'événement")
        self.w_ecouter = W.Button(description="Écouter", icon="play", tooltip="Joue la partie affichée")

        self.w_intervalle = W.Combobox(value=intervalle, options=INTERVALLES, description="Intervalle",
                                       ensure_option=False, layout=W.Layout(width="260px"))
        self.w_debut = W.BoundedFloatText(min=0.0, max=self.enr.duree, step=0.001, description="Début",
                                          layout=W.Layout(width="190px"))
        self.w_fin = W.BoundedFloatText(min=0.0, max=self.enr.duree, step=0.001, description="Fin",
                                        layout=W.Layout(width="190px"))
        self.w_debut_curseur = W.Button(description="⇤ curseur", layout=W.Layout(width="90px"),
                                        tooltip="Début de l'intervalle = instant du curseur")
        self.w_fin_curseur = W.Button(description="curseur ⇥", layout=W.Layout(width="90px"),
                                      tooltip="Fin de l'intervalle = instant du curseur")
        self.w_enregistrer = W.Button(description="Enregistrer", button_style="warning", icon="save",
                                      tooltip="Enregistre l'intervalle en cours sous ce nom")
        self.w_info = W.HTML()
        self.sortie_audio = W.Output()
        self._lignes = [
            W.HBox([self.w_fichier, self.w_candidat], layout=ligne),
            self.w_t,
            W.HBox([self.w_vue, self.w_fenetre, *self.w_decalages], layout=ligne),
            W.HBox([self.w_evenement, self.w_marquer, self.w_ecouter], layout=ligne),
            W.HBox([self.w_intervalle, self.w_debut, self.w_debut_curseur, self.w_fin, self.w_fin_curseur,
                    self.w_enregistrer], layout=ligne),
            self.w_info,
        ]

        self.w_fichier.observe(lambda c: self._choisir_fichier(c["new"]), names="value")
        self.w_candidat.observe(self._sur_candidat, names="value")
        self.w_t.observe(lambda c: None if self._sync else self._aller(c["new"]), names="value")
        self.w_vue.observe(self._sur_vue, names="value")
        self.w_fenetre.observe(self._sur_fenetre, names="value")
        self.w_marquer.on_click(lambda _: self.marquer())
        self.w_ecouter.on_click(lambda _: self.ecouter())
        self.w_intervalle.observe(self._sur_nom_intervalle, names="value")
        self.w_debut.observe(self._sur_champ_borne, names="value")
        self.w_fin.observe(self._sur_champ_borne, names="value")
        self.w_debut_curseur.on_click(lambda _: self.borne_au_curseur("debut"))
        self.w_fin_curseur.on_click(lambda _: self.borne_au_curseur("fin"))
        self.w_enregistrer.on_click(lambda _: self.enregistrer_intervalle())

    def _construire_figure(self):
        with plt.ioff():
            self.fig = plt.figure(figsize=(11, 7.2), dpi=90)
        grille = self.fig.add_gridspec(3, 1, height_ratios=[1, 3, 1.3], hspace=0.35)
        self.ax_vue = self.fig.add_subplot(grille[0])
        self.ax_spec = self.fig.add_subplot(grille[1])
        self.ax_onde = self.fig.add_subplot(grille[2], sharex=self.ax_spec)
        self._axes = (self.ax_vue, self.ax_spec, self.ax_onde)

        (self.l_vue,) = self.ax_vue.plot([], [], lw=0.5, color="tab:blue")
        self.ax_vue.set_ylabel("RMS (dB)")
        self.ax_vue.set_title("Vue d'ensemble : clic pour s'y rendre, clic-glisser pour tracer un intervalle",
                              fontsize=9, loc="left")
        self.zone = Rectangle((0, 0), 1, 1, transform=self.ax_vue.get_xaxis_transform(),
                              color="gold", alpha=0.35, lw=0)
        self.ax_vue.add_patch(self.zone)
        (self.l_candidats,) = self.ax_vue.plot([], [], "v", color="tab:red", ms=6, clip_on=False,
                                               transform=self.ax_vue.get_xaxis_transform())

        self.im = self.ax_spec.imshow(np.zeros((2, 2)), origin="lower", aspect="auto", cmap="magma",
                                      interpolation="nearest", extent=(0, 1, np.log2(20), np.log2(24000)))
        axe_frequence_log(self.ax_spec, self.enr.sr)
        self.ax_spec.tick_params(labelbottom=False)

        (self.l_onde,) = self.ax_onde.plot([], [], lw=0.6, color="tab:blue")
        self.ax_onde.set_xlabel("Temps dans l'enregistrement = temps vidéo (s)")
        self.ax_onde.set_ylabel("Signal")
        self.ax_onde.ticklabel_format(axis="x", useOffset=False)

        # intervalle en cours : bandes orange sur la vue d'ensemble et la forme d'onde, bornes sur le spectrogramme
        self.bandes = [Rectangle((0, 0), 1, 1, transform=ax.get_xaxis_transform(), color="tab:orange",
                                 alpha=alpha, lw=0, visible=False)
                       for ax, alpha in ((self.ax_vue, 0.3), (self.ax_onde, 0.18))]
        self.ax_vue.add_patch(self.bandes[0])
        self.ax_onde.add_patch(self.bandes[1])
        self.bornes_spec = [self.ax_spec.axvline(0, color="orange", lw=1.6, visible=False) for _ in range(2)]

        self.curseurs = [ax.axvline(0, color=couleur, lw=1.3) for ax, couleur in
                         ((self.ax_vue, "red"), (self.ax_spec, "cyan"), (self.ax_onde, "red"))]

        self.ax_spec.callbacks.connect("xlim_changed", self._sur_loupe)
        self.interactif = isinstance(self.fig.canvas, W.DOMWidget)
        if self.interactif:  # backend ipympl : la figure est elle-même un widget
            self.fig.canvas.header_visible = False
            self.fig.canvas.footer_visible = False
            self.fig.canvas.toolbar_position = "left"
            self.fig.canvas.mpl_connect("button_press_event", self._sur_appui)
            self.fig.canvas.mpl_connect("motion_notify_event", self._sur_mouvement)
            self.fig.canvas.mpl_connect("button_release_event", self._sur_relache)
            self.fig.canvas.mpl_connect("figure_leave_event", self._sur_sortie)
            self.sortie_figure = self.fig.canvas
        else:  # autre backend : image redessinée à chaque mise à jour, sans souris
            self.sortie_figure = W.Output()

    @property
    def ui(self) -> W.VBox:
        return W.VBox([*self._lignes, self.sortie_figure, self.sortie_audio])

    def _ipython_display_(self):
        if not self.interactif:
            print("Backend non interactif : exécuter `%matplotlib widget` avant de créer l'outil "
                  "pour pouvoir utiliser la souris dans les graphes.")
        display(self.ui)

    # ------------------------------------------------------------- réactions aux widgets

    def _choisir_fichier(self, nom):
        self.enr = self.enregistrements[nom]
        e = self.enr
        self.l_vue.set_data(e.t_env, e.env_db)
        self.ax_vue.set_xlim(0, e.duree)
        self.ax_vue.set_ylim(np.percentile(e.env_db, 0.5) - 3, e.env_db.max() + 3)

        self.cands = candidats(e)
        self.l_candidats.set_data([t for t, _ in self.cands], [1.0] * len(self.cands))
        self._sync = True
        self.w_t.max = e.duree
        self.w_candidat.options = [("—", None)] + [
            (f"n°{k + 1} : {t:.2f} s (saut {s:+.0f} dB)", t) for k, (t, s) in enumerate(self.cands)]
        self.w_candidat.value = None
        self._sync = False

        self.brouillon = self.marques.intervalle(nom, self._nom_intervalle())
        self._maj_champs_intervalle()
        deja = self.marques.instant(nom, self.w_evenement.value)
        self._aller(deja if deja is not None else (self.cands[0][0] if self.cands else 0.0))

    def _sur_candidat(self, change):
        if self._sync or change["new"] is None:
            return
        self._regler_largeur(10.0)
        self._passer_vue("centree")
        self._aller(change["new"])

    def _sur_vue(self, change):
        if self._sync:
            return
        self.vue = change["new"]
        if self.vue == "intervalle" and self.brouillon is None:
            self.brouillon = self.marques.intervalle(self.enr.nom, self._nom_intervalle())
            self._maj_champs_intervalle()
        self._maj()

    def _sur_fenetre(self, change):
        if self._sync:
            return
        self.largeur = min(change["new"], self.enr.duree)
        self._passer_vue("centree")
        self._maj()

    def _sur_nom_intervalle(self, change):
        enregistre = self.marques.intervalle(self.enr.nom, self._nom_intervalle())
        if enregistre is not None:  # nom connu : on reprend ses bornes ; sinon l'intervalle en cours est gardé
            self.brouillon = enregistre
            self._maj_champs_intervalle()
        self._maj()

    def _sur_champ_borne(self, change):
        if not self._sync:
            self.definir_intervalle(self.w_debut.value, self.w_fin.value, vue=None)

    # ------------------------------------------------------------- souris

    def _outil_actif(self):
        barre = getattr(self.fig.canvas, "toolbar", None)
        return barre is not None and str(getattr(barre, "mode", "")) != ""

    @staticmethod
    def _x_donnees(ax, x_px, y_px):
        """Abscisse (s) dans l'axe de l'appui, même si la souris en est sortie."""
        return float(ax.transData.inverted().transform((x_px, y_px))[0])

    def _sur_appui(self, ev):
        if self._outil_actif() or ev.button != 1 or ev.inaxes not in self._axes or ev.xdata is None:
            return  # loupe ou déplacement actif : la souris leur appartient
        self._appui = (ev.x, float(ev.xdata), ev.inaxes)
        self._dernier_px = None

    def _sur_mouvement(self, ev):
        if self._appui is None or ev.x is None:
            return
        x_px, x0, ax = self._appui
        self._dernier_px = (ev.x, ev.y)
        if abs(ev.x - x_px) >= SEUIL_GLISSER:  # aperçu de l'intervalle, sans recalcul
            self._dessiner_intervalle(sorted((x0, self._x_donnees(ax, ev.x, ev.y))))
            self.fig.canvas.draw_idle()

    def _sur_relache(self, ev):
        self._terminer_appui(ev.x, ev.y)

    def _sur_sortie(self, ev):
        """La souris quitte la figure bouton enfoncé : le relâchement ne sera pas reçu, on termine ici."""
        if self._appui is not None:
            if self._dernier_px is None:
                self._appui = None
            else:
                self._terminer_appui(*self._dernier_px)

    def _terminer_appui(self, x, y):
        if self._appui is None:
            return
        x_px, x0, ax = self._appui
        self._appui = None
        if x is None or abs(x - x_px) < SEUIL_GLISSER:
            self._aller(x0)
        else:
            self.definir_intervalle(x0, self._x_donnees(ax, x, y), vue="intervalle")

    def _sur_loupe(self, ax):
        """Zoom ou déplacement de la barre d'outils dans le spectrogramme : vue centrée sur la zone."""
        if self._maj_en_cours:
            return
        x0, x1 = ax.get_xlim()
        self._regler_largeur(max(x1 - x0, FENETRE_MIN))
        self._passer_vue("centree")
        self._aller((x0 + x1) / 2)

    # ------------------------------------------------------------- actions

    def _aller(self, t):
        self.t = float(np.clip(t, 0.0, self.enr.duree))
        self._sync = True
        self.w_t.value = round(self.t, 3)
        self._sync = False
        self._maj()

    def marquer(self, evenement=None):
        """Enregistre l'instant du curseur sous le nom d'événement choisi."""
        evenement = (evenement or self.w_evenement.value or "evenement").strip()
        self.marques.marquer_instant(self.enr.nom, evenement, self.t)
        self._maj()

    def definir_intervalle(self, debut, fin, vue="intervalle"):
        """Fixe l'intervalle en cours (bornes remises dans l'ordre) ; `vue` choisit la vue à afficher."""
        a, b = sorted(float(np.clip(x, 0.0, self.enr.duree)) for x in (debut, fin))
        if b - a < 1e-3:
            self._maj_champs_intervalle()
            return
        self.brouillon = (a, b)
        self._maj_champs_intervalle()
        if vue:
            self._passer_vue(vue)
        self._maj()

    def borne_au_curseur(self, quelle):
        """Place le début ou la fin de l'intervalle sur le curseur, sans changer de vue."""
        a, b = self.brouillon if self.brouillon else (0.0, self.enr.duree)
        if quelle == "debut":
            a = self.t
        else:
            b = self.t
        self.definir_intervalle(a, b, vue=None)

    def enregistrer_intervalle(self, nom_intervalle=None):
        """Enregistre l'intervalle en cours sous le nom choisi."""
        if self.brouillon is None:
            self._maj_info(*self.bornes(), alerte="Aucun intervalle à enregistrer : clic-glisser dans un "
                                                  "graphe ou boutons ⇤ / ⇥.")
            return
        self.marques.marquer_intervalle(self.enr.nom, nom_intervalle or self._nom_intervalle(), *self.brouillon)
        self._maj()

    def ecouter(self):
        """Joue la partie affichée (au plus ECOUTE_MAX secondes)."""
        t0, t1 = self.bornes()
        if t1 - t0 > ECOUTE_MAX:
            if self._vue_effective() == "intervalle":
                t1 = t0 + ECOUTE_MAX
            else:
                t0 = max(0.0, self.t - ECOUTE_MAX / 2)
                t1 = min(self.enr.duree, t0 + ECOUTE_MAX)
        seg, _ = self.enr.extrait(t0, t1)
        # écriture directe dans le widget : fiable depuis un bouton, dans JupyterLab comme dans VS Code
        self.sortie_audio.clear_output()
        self.sortie_audio.append_stdout(f"Lecture de {t0:.2f} s à {t1:.2f} s\n")
        self.sortie_audio.append_display_data(Audio(seg, rate=self.enr.sr, autoplay=True, normalize=True))

    # ------------------------------------------------------------- état

    def _nom_intervalle(self):
        return (self.w_intervalle.value or "intervalle").strip()

    def _vue_effective(self):
        return "intervalle" if self.vue == "intervalle" and self.brouillon else "centree"

    def bornes(self):
        """Partie affichée : l'intervalle avec sa marge, ou la fenêtre centrée sur le curseur."""
        if self._vue_effective() == "intervalle":
            a, b = self.brouillon
            m = MARGE_INTERVALLE * (b - a)
            return max(0.0, a - m), min(self.enr.duree, b + m)
        L = min(self.largeur, self.enr.duree)
        t0 = float(np.clip(self.t - L / 2, 0.0, self.enr.duree - L))
        return t0, float(t0 + L)

    def _largeur_affichee(self):
        t0, t1 = self.bornes()
        return t1 - t0

    def _passer_vue(self, vue):
        self.vue = vue
        self._sync = True
        self.w_vue.value = vue
        self._sync = False

    def _regler_largeur(self, largeur):
        self.largeur = min(largeur, self.enr.duree)
        self._sync = True
        self.w_fenetre.value = self._fenetre_proche(self.largeur)
        self._sync = False

    def _fenetre_proche(self, largeur):
        valeurs = [v for _, v in self.w_fenetre.options] if hasattr(self, "w_fenetre") else \
            [v if v is not None else self.enr.duree for _, v in FENETRES]
        return min(valeurs, key=lambda v: abs(np.log(v / largeur)))

    def _maj_champs_intervalle(self):
        self._sync = True
        for w in (self.w_debut, self.w_fin):
            w.max = self.enr.duree
        a, b = self.brouillon if self.brouillon else (0.0, self.enr.duree)
        self.w_debut.value, self.w_fin.value = round(a, 3), round(b, 3)
        self._sync = False

    # ------------------------------------------------------------- dessin

    def _maj(self):
        self._maj_en_cours = True
        try:
            e = self.enr
            t0, t1 = self.bornes()
            cle = (e.nom, round(t0, 6), round(t1, 6))
            if cle != self._vue_calculee:  # le curseur seul a bougé : pas de recalcul
                seg, t_debut = e.extrait(t0, t1)
                S, _, (x0, x1) = spectrogramme_log(seg, e.sr)
                haut = np.percentile(S, 99.8)
                self.im.set_data(S)
                self.im.set_extent((t_debut + x0, t_debut + x1, np.log2(20), np.log2(e.sr / 2)))
                self.im.set_clim(haut - 80, haut)
                x, y = forme_onde(seg, t_debut, e.sr)
                self.l_onde.set_data(x, y)
                amp = float(np.max(np.abs(seg))) if len(seg) else 1.0
                self.ax_onde.set_ylim(-1.05 * amp - 1e-6, 1.05 * amp + 1e-6)
                self._vue_calculee = cle
            self.ax_spec.set_xlim(t0, t1)

            self.zone.set_x(t0)
            self.zone.set_width(max(t1 - t0, e.duree / 400))  # reste visible même très zoomé
            for c in self.curseurs:
                c.set_xdata([self.t, self.t])
            self._dessiner_intervalle(self.brouillon)
            self._dessiner_marques()
            self._maj_info(t0, t1)
        finally:
            self._maj_en_cours = False

        if self.interactif:
            self.fig.canvas.draw_idle()
        else:
            self.sortie_figure.clear_output()
            self.sortie_figure.append_display_data(self.fig)

    def _dessiner_intervalle(self, intervalle):
        visible = intervalle is not None
        for r in self.bandes:
            r.set_visible(visible)
        for l in self.bornes_spec:
            l.set_visible(visible)
        if visible:
            a, b = intervalle
            for r in self.bandes:
                r.set_x(a)
                r.set_width(b - a)
            for l, x in zip(self.bornes_spec, (a, b)):
                l.set_xdata([x, x])

    def _dessiner_marques(self):
        for a in self._artistes_marques:
            a.remove()
        self._artistes_marques = []
        ax_t = self.ax_vue.get_xaxis_transform()
        precedent, niveau = -np.inf, 0
        for nom, t in sorted(self.marques.instants(self.enr.nom).items(), key=lambda kv: kv[1]):
            for ax, couleur in ((self.ax_vue, "green"), (self.ax_spec, "lime"), (self.ax_onde, "green")):
                self._artistes_marques.append(ax.axvline(t, color=couleur, lw=1.3, ls="--"))
            # noms étagés quand deux instants sont trop proches à l'échelle du fichier
            niveau = niveau + 1 if t - precedent < 0.05 * self.enr.duree else 0
            precedent = t
            self._artistes_marques.append(self.ax_vue.text(t, 1.02 + 0.16 * niveau, nom, color="green",
                                                           fontsize=8, ha="center", va="bottom", transform=ax_t))
        for nom, (a, b) in self.marques.intervalles(self.enr.nom).items():  # barres en pied de vue d'ensemble
            self._artistes_marques.append(self.ax_vue.add_patch(
                Rectangle((a, 0), b - a, 0.08, transform=ax_t, color="tab:orange", alpha=0.9, lw=0)))
            self._artistes_marques.append(self.ax_vue.text(a, 0.1, nom, color="tab:orange", fontsize=8,
                                                           ha="left", va="bottom", transform=ax_t))

    def _maj_info(self, t0, t1, alerte=None):
        nom = self.enr.nom
        lignes = [f"<b>Curseur : {self.t:.3f} s</b> &nbsp;|&nbsp; affiché {t0:.3f} → {t1:.3f} s "
                  f"({_duree_lisible(t1 - t0)})"]
        n_int = self._nom_intervalle()
        if self.brouillon:
            a, b = self.brouillon
            etat = "enregistré" if self.marques.intervalle(nom, n_int) == (round(a, 4), round(b, 4)) \
                else "<b>non enregistré</b>"
            lignes.append(f"Intervalle « {n_int} » : {a:.3f} → {b:.3f} s ({_duree_lisible(b - a)}), {etat}")
        else:
            lignes.append(f"Intervalle « {n_int} » : aucun (clic-glisser dans un graphe, ou boutons ⇤ / ⇥)")
        instants = self.marques.instants(nom)
        if instants:
            lignes.append("Instants : " + " · ".join(f"{k} = {v:.3f} s"
                                                     for k, v in sorted(instants.items(), key=lambda kv: kv[1])))
        intervalles = self.marques.intervalles(nom)
        if intervalles:
            lignes.append("Intervalles : " + " · ".join(f"{k} = {a:.3f} → {b:.3f} s"
                                                        for k, (a, b) in sorted(intervalles.items(),
                                                                                key=lambda kv: kv[1][0])))
        if alerte:
            lignes.append(f"<span style='color:#c0392b'>{alerte}</span>")
        self.w_info.value = "<br>".join(lignes)


SelecteurInstant = Selecteur  # ancien nom, conservé pour les notebooks existants


def _duree_lisible(d):
    if d >= 60:
        return f"{d / 60:.1f} min"
    if d >= 1:
        return f"{d:.1f} s"
    return f"{d * 1000:.0f} ms"
