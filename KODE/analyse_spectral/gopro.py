"""Télémétrie des GoPro (flux GPMF des MP4) : heure UTC du GPS, position, accéléromètre.

Le flux GPMF est extrait une fois par ffmpeg, puis mis en cache à côté du MP4
(``GH0204xx.gpmf`` et ``GH0204xx.pts.csv``). Format GPMF : suite d'entrées KLV
(clé de 4 caractères, type, taille, répétition, données alignées sur 4 octets).
D'après le décodage fait dans une session parallèle (11/11/2026).
"""

from __future__ import annotations

import shutil
import struct
import subprocess
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path

import numpy as np
from scipy.ndimage import uniform_filter1d

OCTAVE_BIN = Path(r"C:\Program Files\GNU Octave\Octave-6.3.0\mingw64\bin")
TYPES = {"b": "b", "B": "B", "c": "c", "d": "d", "f": "f", "j": "q", "J": "Q", "l": "i", "L": "I", "s": "h", "S": "H"}


def _outil(nom: str) -> str:
    chemin = shutil.which(nom) or (OCTAVE_BIN / f"{nom}.exe")
    if not Path(chemin).exists():
        raise FileNotFoundError(f"{nom} introuvable : l'installer ou corriger OCTAVE_BIN dans gopro.py")
    return str(chemin)


def extraire(mp4: Path, flux: int = 3) -> tuple[bytes, np.ndarray]:
    """Flux GPMF brut et instants (s) de ses paquets, avec cache à côté du MP4."""
    mp4 = Path(mp4)
    cache, cache_pts = mp4.with_suffix(".gpmf"), mp4.with_suffix(".pts.csv")
    if not (cache.exists() and cache_pts.exists()):
        donnees = subprocess.run([_outil("ffmpeg"), "-v", "error", "-i", str(mp4), "-map", f"0:{flux}", "-c", "copy",
                                  "-f", "data", "-"], capture_output=True, check=True).stdout
        pts = subprocess.run([_outil("ffprobe"), "-v", "error", "-select_streams", str(flux), "-show_entries",
                              "packet=pts_time,duration_time", "-of", "csv=p=0", str(mp4)],
                             capture_output=True, check=True, text=True).stdout
        cache.write_bytes(donnees)
        cache_pts.write_text(pts)
    return cache.read_bytes(), np.loadtxt(cache_pts, delimiter=",", ndmin=2)[:, 0]


def klv(buf: bytes, pos: int = 0, fin: int | None = None):
    """Entrées GPMF successives : (clé, type, taille, répétition, données)."""
    fin = len(buf) if fin is None else fin
    while pos + 8 <= fin:
        cle = buf[pos:pos + 4].decode("latin-1")
        typ = chr(buf[pos + 4]) if buf[pos + 4] else "\0"
        taille, rep = buf[pos + 5], struct.unpack(">H", buf[pos + 6:pos + 8])[0]
        n = taille * rep
        yield cle, typ, taille, rep, buf[pos + 8:pos + 8 + n]
        pos += 8 + ((n + 3) & ~3)


def valeurs(typ: str, taille: int, rep: int, d: bytes):
    """Décode les données d'une entrée selon son type GPMF."""
    if typ in ("c", "U"):
        return d.decode("latin-1", "replace").rstrip("\0")
    if typ in TYPES:
        fmt = TYPES[typ]
        k = struct.calcsize(fmt)
        n = len(d) // k
        v = np.array(struct.unpack(">" + fmt * n, d[:n * k]))
        par = taille // k
        return v.reshape(rep, par) if par > 1 else v
    return d


@dataclass
class Telemetrie:
    """Mesures de la caméra, en temps de l'enregistrement (= temps de la vidéo et de l'audio)."""

    nom: str
    t_acc: np.ndarray            # s
    acc: np.ndarray              # m/s², (n, 3)
    debut_utc: datetime | None   # heure UTC du début de l'enregistrement (GPS), si disponible
    ecart_utc: float | None      # s, écart-type de l'estimation de debut_utc
    position: tuple | None       # (latitude, longitude, altitude) médianes, si GPS

    @property
    def fs(self) -> float:
        return float(1 / np.median(np.diff(self.t_acc)))

    def utc(self, t: float) -> datetime | None:
        """Heure UTC d'un instant de l'enregistrement."""
        return None if self.debut_utc is None else self.debut_utc + timedelta(seconds=float(t))

    def vibration(self, moyenne: float = 0.5, rms: float = 0.05) -> np.ndarray:
        """Intensité des vibrations (m/s²) : écart à la moyenne glissante sur `moyenne` s, RMS sur `rms` s."""
        fs = self.fs
        hp = self.acc - uniform_filter1d(self.acc, max(1, int(moyenne * fs)), axis=0, mode="nearest")
        return np.sqrt(uniform_filter1d((hp ** 2).sum(axis=1), max(1, int(rms * fs)), mode="nearest"))


def telemetrie(mp4) -> Telemetrie:
    """Accéléromètre et GPS d'un MP4 GoPro."""
    mp4 = Path(mp4)
    buf, pts = extraire(mp4)
    t_acc, acc, ecarts, gps5 = [], [], [], []
    k = -1
    for cle, *_, d in klv(buf):
        if cle != "DEVC":
            continue
        k += 1
        for c2, _, _, _, d2 in klv(d):
            if c2 != "STRM":
                continue
            champs = {c3: valeurs(t3, s3, r3, d3) for c3, t3, s3, r3, d3 in klv(d2)}
            if "ACCL" in champs:
                a = np.atleast_2d(champs["ACCL"]).astype(float) / float(np.atleast_1d(champs["SCAL"])[0])
                n = a.shape[0]
                t_acc.append(pts[k] + np.arange(n) / n)  # paquets d'une seconde
                acc.append(a)
            if "GPS5" in champs and int(np.atleast_1d(champs.get("GPSF", [0]))[0]) >= 2:
                u = champs.get("GPSU")
                if u:
                    t = datetime.strptime(u[:16], "%y%m%d%H%M%S.%f").replace(tzinfo=timezone.utc)
                    ecarts.append((t - timedelta(seconds=float(pts[k]))).timestamp())
                gps5.append(np.atleast_2d(champs["GPS5"]) / np.atleast_1d(champs["SCAL"]).astype(float))
    debut = datetime.fromtimestamp(float(np.median(ecarts)), tz=timezone.utc) if ecarts else None
    pos = tuple(np.median(np.vstack(gps5)[:, :3], axis=0)) if gps5 else None
    return Telemetrie(mp4.stem, np.concatenate(t_acc), np.vstack(acc), debut,
                      float(np.std(ecarts)) if ecarts else None, pos)
