"""Trajectoire de SP-02 par la dynamique du point matériel (section 7 de ``etude_spectrale.ipynb``).

Les données d'entrée (masse, poussée, coefficient de traînée, surface de référence) viennent de la
simulation OpenRocket du vol réalisé (``OPENROCKET/SP02_v3.ork``, scénario « Séparation, passif
avec moteur, 80 »). L'intégrateur reprend ces données dans un modèle plan : rampe inclinée, puis vol
libre sous l'effet de la poussée (dans l'axe de la vitesse), de la traînée et de la gravité. Il
permet ce qu'OpenRocket ne fait pas ici : une chute sans parachute du premier étage, une traînée
corrigée, et le calcul du son reçu à la rampe (temps de trajet et effet Doppler).
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

import numpy as np

G = 9.80665
R_AIR, GAMMA = 287.05, 1.4


# --------------------------------------------------------------------------- données OpenRocket

def lire_simulation(chemin_ork, nom: str) -> dict:
    """Branches d'une simulation OpenRocket : {branche: {"donnees": {grandeur: série}, "evenements": [...]}}."""
    with zipfile.ZipFile(chemin_ork) as z:
        racine = ET.fromstring(z.read("rocket.ork"))
    sim = next(s for s in racine.find("simulations").findall("simulation") if s.findtext("name") == nom)
    res = {"conditions": {c.tag: c.text for c in sim.find("conditions") if c.text and c.text.strip()}}
    for db in sim.find("flightdata").findall("databranch"):
        types = db.get("types").split(",")
        pts = np.array([[float(x) if x not in ("NaN", "") else np.nan for x in p.text.split(",")]
                        for p in db.findall("datapoint")])
        res[db.get("name")] = dict(donnees={t: pts[:, i] for i, t in enumerate(types)},
                                   evenements=[(e.get("type"), float(e.get("time"))) for e in db.findall("event")])
    return res


def evenement(branche: dict, type_: str) -> float:
    return next(t for ty, t in branche["evenements"] if ty == type_)


def atmosphere(z_mer):
    """Atmosphère standard (ISA, troposphère) : masse volumique (kg/m³) et vitesse du son (m/s) à l'altitude z_mer."""
    T = 288.15 - 0.0065 * z_mer
    p = 101325.0 * (T / 288.15) ** 5.2559
    return p / (R_AIR * T), np.sqrt(GAMMA * R_AIR * T)


@dataclass
class Corps:
    """Ce qu'il faut pour intégrer un corps : masse(t), poussée(t), Cd(Mach) et surface de référence."""

    nom: str
    t: np.ndarray
    masse: np.ndarray
    poussee: np.ndarray
    mach_cd: np.ndarray   # Mach triés
    cd: np.ndarray        # Cd correspondants
    surface: float

    def m(self, t):
        return np.interp(t, self.t, self.masse)

    def F(self, t):
        return np.interp(t, self.t, self.poussee, left=0.0, right=0.0)

    def Cd(self, mach):
        return np.interp(mach, self.mach_cd, self.cd)


def corps_depuis_branche(branche: dict, nom: str, t_debut: float, t_fin: float) -> Corps:
    """Corps défini par une branche OpenRocket entre t_debut et t_fin (Cd en fonction du Mach sur cet intervalle)."""
    d = branche["donnees"]
    t = d["Temps"]
    sel = (t >= t_debut) & (t <= t_fin) & np.isfinite(d["Coefficient de traînée"]) & np.isfinite(d["Mach number"])
    M, cd = d["Mach number"][sel], d["Coefficient de traînée"][sel]
    ordre = np.argsort(M)
    M, idx = np.unique(M[ordre], return_index=True)
    return Corps(nom, t, d["Masse"], np.nan_to_num(d["Poussée"]), M, cd[ordre][idx],
                 float(np.nanmedian(d["Surface de référence"][sel])))


# --------------------------------------------------------------------------- intégration

@dataclass
class Trajectoire:
    """Trajectoire plane d'un corps : x horizontal (sens du tir), z vertical, depuis la rampe."""

    nom: str
    t: np.ndarray
    x: np.ndarray
    z: np.ndarray
    vx: np.ndarray
    vz: np.ndarray
    infos: dict = field(default_factory=dict)

    @property
    def V(self):
        return np.hypot(self.vx, self.vz)

    @property
    def apogee(self):
        k = int(np.argmax(self.z))
        return float(self.t[k]), float(self.z[k]), float(self.x[k])


def integrer(corps: Corps, etat0, t0: float, t_fin: float, altitude_rampe: float = 0.0, facteur_cd: float = 1.0,
             rampe=None, dt: float = 0.005, sol: bool = True) -> Trajectoire:
    """Intègre (Runge-Kutta 4, pas `dt`) un corps de l'état (x, z, vx, vz) à t0 jusqu'à t_fin ou au sol.

    Sur la rampe (`rampe` = (longueur guidée, élévation en degrés[, frottement en N])), le mouvement
    est guidé selon son axe, freiné par une force de frottement constante ; ensuite, la poussée agit
    dans l'axe de la vitesse. Traînée ½ρV²·Cd(Mach)·S·`facteur_cd`, atmosphère standard au-dessus de
    `altitude_rampe` (m au-dessus de la mer).
    """
    if rampe is not None:
        L, elev, *reste = rampe
        frottement = reste[0] if reste else 0.0
        u = np.array([np.cos(np.radians(elev)), np.sin(np.radians(elev))])

    def derivee(t, s):
        x, z, vx, vz = s
        V = np.hypot(vx, vz)
        rho, c = atmosphere(altitude_rampe + max(z, 0.0))
        m = corps.m(t)
        D = 0.5 * rho * V * V * corps.Cd(V / c) * corps.surface * facteur_cd
        F = corps.F(t)
        if rampe is not None and np.hypot(x, z) < L:
            a = max((F - D - frottement) / m - G * u[1], 0.0)
            return np.array([vx, vz, a * u[0], a * u[1]])
        ux, uz = (vx / V, vz / V) if V > 1e-6 else (0.0, 1.0)
        return np.array([vx, vz, (F - D) / m * ux, (F - D) / m * uz - G])

    n = int(np.ceil((t_fin - t0) / dt)) + 1
    T = np.empty(n)
    S = np.empty((n, 4))
    T[0], S[0] = t0, np.asarray(etat0, float)
    k = 0
    while k < n - 1:
        t, s = T[k], S[k]
        k1 = derivee(t, s)
        k2 = derivee(t + dt / 2, s + dt / 2 * k1)
        k3 = derivee(t + dt / 2, s + dt / 2 * k2)
        k4 = derivee(t + dt, s + dt * k3)
        T[k + 1], S[k + 1] = t + dt, s + dt / 6 * (k1 + 2 * k2 + 2 * k3 + k4)
        k += 1
        if sol and S[k, 1] < 0 and T[k] > t0 + 1.0:
            break
    return Trajectoire(corps.nom, T[:k + 1], *S[:k + 1].T)


def vol_sp02(sim: dict, altitude_rampe: float = 0.0, elevation: float = 80.0, longueur_rampe: float = 4.0,
             facteur_cd_1: float = 1.0, facteur_cd_2: float = 1.0, t_fin: float = 60.0,
             frottement: float = 0.0, depuis_depart: bool = False) -> dict:
    """Vol SCE_1 : fusée entière sur la rampe puis jusqu'à la séparation, puis deux étages sans moteur.

    Premier étage : chute balistique (pas de parachute). Second étage : jusqu'à son apogée (son
    parachute s'ouvre ensuite). Les facteurs multiplient la traînée de chaque étage après la séparation.
    `frottement` (N) freine la fusée tant qu'elle est guidée par la rampe. Les temps sont ceux
    d'OpenRocket (origine : mise à feu), ou comptés depuis le départ de la fusée si `depuis_depart`.
    """
    beta, alpha = sim["BETA"], sim["ALPHA"]
    t_sep = evenement(beta, "stageseparation")
    ensemble = corps_depuis_branche(beta, "fusée entière", 0.0, t_sep)
    etage1 = corps_depuis_branche(alpha, "étage 1", t_sep + 0.1, evenement(alpha, "apogee"))
    etage2 = corps_depuis_branche(beta, "étage 2", t_sep + 0.1, evenement(beta, "apogee"))
    t_dep = evenement(beta, "liftoff")
    tr0 = integrer(ensemble, (0, 0, 0, 0), t_dep, t_sep, altitude_rampe, 1.0,
                   rampe=(longueur_rampe, elevation, frottement), sol=False)
    tr0.infos["t_dep"] = t_dep
    s_sep = (tr0.x[-1], tr0.z[-1], tr0.vx[-1], tr0.vz[-1])
    tr1 = integrer(etage1, s_sep, t_sep, t_fin, altitude_rampe, facteur_cd_1)
    tr2 = integrer(etage2, s_sep, t_sep, t_fin, altitude_rampe, facteur_cd_2)
    # le second étage s'arrête à son apogée : son parachute s'ouvre ensuite
    k = int(np.argmax(tr2.z))
    tr2 = Trajectoire(tr2.nom, tr2.t[:k + 1], tr2.x[:k + 1], tr2.z[:k + 1], tr2.vx[:k + 1], tr2.vz[:k + 1])
    joindre = lambda a, b: Trajectoire(b.nom, *(np.concatenate([getattr(a, v)[:-1], getattr(b, v)])  # noqa: E731
                                                  for v in ("t", "x", "z", "vx", "vz")))
    vol = {"ensemble": tr0, "etage1": joindre(tr0, tr1), "etage2": joindre(tr0, tr2), "t_sep": t_sep}
    if depuis_depart:
        for cle in ("ensemble", "etage1", "etage2"):
            tr = vol[cle]
            vol[cle] = Trajectoire(tr.nom, tr.t - t_dep, tr.x, tr.z, tr.vx, tr.vz, {"t_dep": 0.0})
        vol["t_sep"] = t_sep - t_dep
    return vol


def sortie_rampe(tr: Trajectoire, longueur: float):
    """Instant (depuis le départ) et vitesse de la fusée quand elle a parcouru la longueur guidée."""
    k = int(np.flatnonzero(np.hypot(tr.x, tr.z) >= longueur)[0])
    return float(tr.t[k] - tr.infos.get("t_dep", tr.t[0])), float(tr.V[k])


def frottement_rampe(sim: dict, v_sortie: float, longueur: float, altitude_rampe: float = 0.0,
                     elevation: float = 80.0) -> float:
    """Force de frottement constante (N) qui fait sortir la fusée de la rampe à la vitesse `v_sortie`."""
    beta = sim["BETA"]
    t_sep = evenement(beta, "stageseparation")
    ensemble = corps_depuis_branche(beta, "fusée entière", 0.0, t_sep)
    t_dep = evenement(beta, "liftoff")

    def vitesse(fr):
        tr = integrer(ensemble, (0, 0, 0, 0), t_dep, t_dep + 1.5, altitude_rampe, 1.0,
                      rampe=(longueur, elevation, fr), dt=0.001, sol=False)
        tr.infos["t_dep"] = t_dep
        return sortie_rampe(tr, longueur)[1]

    bas, haut = 0.0, 1000.0
    for _ in range(40):
        milieu = 0.5 * (bas + haut)
        bas, haut = (milieu, haut) if vitesse(milieu) > v_sortie else (bas, milieu)
    return 0.5 * (bas + haut)


# --------------------------------------------------------------------------- son reçu à la rampe

def son_recu(tr: Trajectoire, c: float, camera=(0.0, 0.0)):
    """Pour chaque instant d'émission : instant de réception, facteur Doppler et vitesse du corps.

    Caméra immobile en `camera` (x, z) ; t_r = t_e + r/c ; f_reçue = f_émise · c / (c + v_r), où v_r
    est la vitesse d'éloignement (positive quand le corps s'éloigne de la caméra).
    """
    dx, dz = tr.x - camera[0], tr.z - camera[1]
    r = np.maximum(np.hypot(dx, dz), 1e-3)
    v_r = (dx * tr.vx + dz * tr.vz) / r
    return tr.t + r / c, c / (c + v_r), tr.V, r, v_r


def predire(tr: Trajectoire, c: float, t_recu: np.ndarray, camera=(0.0, 0.0)):
    """Vitesse V et facteur Doppler du corps vus à des instants de réception donnés (+ instant d'émission)."""
    t_r, dop, V, r, _ = son_recu(tr, c, camera)
    ok = np.concatenate([[True], np.diff(t_r) > 0])  # t_r croît tant que |v_r| < c
    t_r, dop, V, t_e = t_r[ok], dop[ok], V[ok], tr.t[ok]
    dedans = (t_recu >= t_r[0]) & (t_recu <= t_r[-1])
    return np.interp(t_recu, t_r, V), np.interp(t_recu, t_r, dop), np.interp(t_recu, t_r, t_e), dedans


def confronter(vol: dict, points: dict, affectation: dict, c: float):
    """Écart entre les sifflements mesurés et le modèle f_reçue = k · V(t_e) · Doppler(t_e).

    `points` : {mode: (instants de réception, fréquences)} ; `affectation` : {mode: clé de trajectoire}.
    Pour chaque mode, k est la médiane du rapport mesure / (V·Doppler), en log : c'est le coefficient
    qui rend l'écart nul en moyenne. Retourne l'écart quadratique moyen global (en log, soit une
    fraction de la fréquence), les k, et pour chaque mode (t_r, f, V, Doppler, t_e, résidu).
    """
    residus, ks, details = [], {}, {}
    for mode, cle in affectation.items():
        t_r, f = points[mode]
        V, D, t_e, ok = predire(vol[cle], c, t_r)
        ok &= V > 1
        r = np.log(f[ok]) - np.log(V[ok] * D[ok])
        ks[mode] = float(np.exp(np.median(r)))
        details[mode] = (t_r[ok], f[ok], V[ok], D[ok], t_e[ok], r - np.log(ks[mode]))
        residus.append(r - np.log(ks[mode]))
    residus = np.concatenate(residus)
    return float(np.sqrt(np.mean(residus ** 2))), ks, details


def instants_cles(vol: dict, c: float) -> dict:
    """Apogées des deux étages et impact du premier : instant d'émission et instant de réception à la rampe."""
    res = {}
    for cle, lib in (("etage1", "apogée de l'étage 1"), ("etage2", "apogée de l'étage 2")):
        ta, za, xa = vol[cle].apogee
        res[lib] = (ta, ta + np.hypot(za, xa) / c, za, xa)
    tr1 = vol["etage1"]
    res["impact de l'étage 1"] = (float(tr1.t[-1]), float(tr1.t[-1] + abs(tr1.x[-1]) / c), 0.0, float(tr1.x[-1]))
    return res


# Fenêtres de détection d'apogée du séquenceur, qui commandent l'ouverture des parachutes (rapport, chapitre 2,
# tableau des apogées) : (ouverture, fermeture, instant nominal), en s depuis le décollage. SCE_1.1 et SCE_1.2 ont la
# même chronologie de récupération.
FENETRES_APOGEE = {
    "SCE_0": {"étage 1": (14.3, 17.2, 15.7), "étage 2": (14.7, 17.7, 16.2)},
    "SCE_1.1": {"étage 1": (14.3, 17.2, 15.7), "étage 2": (13.8, 16.8, 15.3)},
    "SCE_1.2": {"étage 1": (14.3, 17.2, 15.7), "étage 2": (13.8, 16.8, 15.3)},
    "SCE_2": {"ensemble": (15.9, 18.9, 17.4)},
}


def instant_recu(tr: Trajectoire, c: float, t_e, camera=(0.0, 0.0)):
    """Instant où la caméra entend un son émis à `t_e` par le corps `tr`.

    Au-delà de la trajectoire calculée (second étage arrêté à son apogée), le corps est supposé immobile à sa
    dernière position : sous parachute, il ne se déplace plus que de quelques mètres par seconde.
    """
    t_e = np.asarray(t_e, float)
    x, z = np.interp(t_e, tr.t, tr.x), np.interp(t_e, tr.t, tr.z)
    return t_e + np.hypot(x - camera[0], z - camera[1]) / c


def instant_emission(tr: Trajectoire, c: float, t_recu: float, t_max: float = 60.0, camera=(0.0, 0.0)) -> float:
    """Instant d'émission du son que la caméra entend à `t_recu`, venu du corps `tr` (inverse de `instant_recu`)."""
    grille = np.arange(tr.t[0], t_max, 0.001)
    return float(np.interp(t_recu, instant_recu(tr, c, grille, camera), grille))


def vol_freine(sim: dict, t_freinage: float, dv: float, altitude_rampe: float = 0.0, facteur_cd_1: float = 1.0,
               **kw) -> dict:
    """Vol de `vol_sp02` (temps comptés depuis le départ) dans lequel le premier étage perd brusquement `dv` m/s à
    l'instant `t_freinage` : parachute ouvert puis rompu presque aussitôt. La chute reprend ensuite en balistique, dans
    la même direction, avec la même traînée."""
    vol = vol_sp02(sim, altitude_rampe, facteur_cd_1=facteur_cd_1, depuis_depart=True, **kw)
    if dv <= 0:
        return vol
    alpha, beta = sim["ALPHA"], sim["BETA"]
    t_dep = evenement(beta, "liftoff")
    etage1 = corps_depuis_branche(alpha, "étage 1", evenement(beta, "stageseparation") + 0.1, evenement(alpha, "apogee"))
    tr = vol["etage1"]
    k = int(np.searchsorted(tr.t, t_freinage))
    V = np.hypot(tr.vx[k], tr.vz[k])
    reste = max(V - dv, 0.5) / V
    suite = integrer(etage1, (tr.x[k], tr.z[k], tr.vx[k] * reste, tr.vz[k] * reste), tr.t[k] + t_dep,
                     kw.get("t_fin", 60.0), altitude_rampe, facteur_cd_1)
    vol["etage1"] = Trajectoire(tr.nom, np.concatenate([tr.t[:k], suite.t - t_dep]),
                                *(np.concatenate([getattr(tr, v)[:k], getattr(suite, v)]) for v in ("x", "z", "vx", "vz")),
                                {"t_dep": 0.0})
    return vol
