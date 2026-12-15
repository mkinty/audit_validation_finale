"""Export des PPT d'analyse des ID saisis : un PPT concaténé par département.

Pour chaque ID erreur saisi (``🎯 ID erreur…``), le PPT ``cas_analyse_<ID erreur>.pptx``
est cherché dans le dossier de sa commune, ``<racine>/Dep<XX>/<INSEE>/Analyse`` (et, à
défaut, dans les autres sous-dossiers de la commune). Tous les PPT d'un même département
sont mis bout à bout, dans l'ordre des communes puis des numéros d'ID, dans **un seul**
fichier ::

    <dossier choisi>/Dep04/cas_analyse_04.pptx     ← PPT de tous les ID erreur du 04
    <dossier choisi>/Dep13/cas_analyse_13.pptx

Chaque ID erreur forme une section du PPT (son nom), pour s'y retrouver dans PowerPoint.
Les PPT sont seulement **lus** : rien n'est modifié dans le dossier audit (ni sur
SharePoint). Pour des ID imm, l'ID erreur est lu dans le fichier audit (même ligne).
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
import os
import tempfile
import threading
import time
import zipfile

from ..models.audit import PAR_ID_IMM
from ..models.colonnes import ColonnesAudit
from ..models.source import SourceAudit
from .fusion_pptx import FusionPptx, PptIllisible
from .lignes_excel import cle_id, lire_communes
from .ppt import _PptsApi, _PptsLocaux, _acces_ppts, id_erreur_du_nom

PREFIXE_PPT = "cas_analyse_"
DOSSIER_ANALYSE = "analyse"
# Lectures simultanées par département : surtout des entrées / sorties (disque, OneDrive,
# réseau), qui libèrent le GIL. Moins par l'API, pour ménager SharePoint (limitation 429).
LECTURES_PARALLELES = 8
LECTURES_PARALLELES_API = 4
DEPARTEMENTS_PARALLELES = 4
ARRET = "PPT non exporté — arrêt demandé"


def departement_de(commune: str) -> str:
    """``04112`` → ``04`` ; ``2A004`` → ``2A`` (comme les dossiers ``Dep<XX>``)."""
    return str(commune).strip().upper()[:2]


def nom_dossier(departement: str) -> str:
    return f"Dep{departement}"


def nom_fichier(departement: str) -> str:
    return f"{PREFIXE_PPT}{departement}.pptx"


def chemin_sortie(dossier: str, departement: str) -> str:
    return os.path.join(dossier, nom_dossier(departement), nom_fichier(departement))


def fichiers_existants(dossier: str, communes: Sequence[str]) -> list[str]:
    """PPT d'export déjà présents qui seraient remplacés."""
    departements = dict.fromkeys(departement_de(c) for c in communes)
    return [c for c in (chemin_sortie(dossier, d) for d in departements) if os.path.exists(c)]


def _rang_id(id_erreur: str) -> tuple:
    commune, _, numero = id_erreur.partition("_")
    return (commune, int(numero) if numero.isdigit() else 0, numero)


# ── Bilan ─────────────────────────────────────────────────────────
@dataclass
class DepartementExporte:
    departement: str
    fichier: str = ""
    ids: list[str] = field(default_factory=list)      # ID erreur dont le PPT est dans le fichier
    nb_diapos: int = 0
    erreur: str = ""


@dataclass
class BilanExportPpt:
    dossier: str
    departements: list[DepartementExporte] = field(default_factory=list)
    echecs: dict[str, str] = field(default_factory=dict)      # ID saisi → raison
    duree: float = 0.0

    @property
    def nb_ppt(self) -> int:
        return sum(len(d.ids) for d in self.departements if not d.erreur)

    @property
    def fichiers(self) -> list[str]:
        return [d.fichier for d in self.departements if d.fichier and not d.erreur]

    def par_raison(self) -> dict[str, list[str]]:
        raisons: dict[str, list[str]] = {}
        for identifiant, raison in self.echecs.items():
            raisons.setdefault(raison, []).append(identifiant)
        return raisons


# ── Accès aux PPT ─────────────────────────────────────────────────
def lire_ppt(acces, chemin: str) -> bytes:
    """Contenu d'un PPT (lecture seule), en local ou par l'API SharePoint."""
    if hasattr(acces, "lire"):
        return acces.lire(chemin)
    if isinstance(acces, _PptsLocaux):
        with open(chemin, "rb") as f:
            return f.read()
    if isinstance(acces, _PptsApi):
        with tempfile.TemporaryDirectory(prefix="avf_export_ppt_") as dossier:
            local = os.path.join(dossier, "p.pptx")
            acces.client.telecharger_version(chemin, local)
            with open(local, "rb") as f:
                return f.read()
    raise TypeError(f"accès aux PPT non pris en charge : {type(acces).__name__}")


def choisir_ppt(id_erreur: str, candidats: Sequence[str]) -> tuple[str | None, str]:
    """PPT d'un ID erreur parmi ceux qui portent son ID : ``(chemin, "")`` ou ``(None, raison)``.

    Préférés : celui du sous-dossier « Analyse », puis celui nommé exactement
    ``cas_analyse_<ID erreur>.pptx``. S'il en reste plusieurs à égalité : ambigu.
    """
    if not candidats:
        return None, f"aucun PPT « {PREFIXE_PPT}{id_erreur}.pptx » dans le dossier de la commune"

    def score(chemin: str) -> tuple[int, int]:
        dossier = os.path.basename(os.path.dirname(chemin.replace("\\", "/")).rstrip("/"))
        nom = os.path.basename(chemin.replace("\\", "/")).lower()
        return (dossier.lower() == DOSSIER_ANALYSE, nom == f"{PREFIXE_PPT}{id_erreur}.pptx".lower())

    meilleur = max(score(c) for c in candidats)
    retenus = [c for c in candidats if score(c) == meilleur]
    if len(retenus) == 1:
        return retenus[0], ""
    noms = ", ".join(os.path.basename(c.replace("\\", "/")) for c in retenus[:4])
    return None, f"plusieurs PPT portent l'ID erreur {id_erreur} ({noms}) : aucun exporté — gardez-en un seul"


def _ids_erreur(groupes, source, colonnes, type_ids, ligne_entete, paralleles, doit_arreter, echecs):
    """``{commune: {ID erreur: [ID saisis]}}`` ; pour des ID imm, l'ID erreur vient du fichier audit."""
    resultat: dict[str, dict[str, list[str]]] = {}
    if type_ids != PAR_ID_IMM:
        for commune, ids in groupes.items():
            for i in ids:
                resultat.setdefault(commune, {}).setdefault(cle_id(i), []).append(i)
        return resultat
    for lignes in lire_communes(groupes, source, colonnes, type_ids, ligne_entete,
                                paralleles=paralleles, doit_arreter=doit_arreter):
        for identifiant in groupes[lignes.commune]:
            if lignes.erreur:
                echecs[identifiant] = f"PPT non exporté — {lignes.erreur}"
                continue
            siennes = lignes.lignes_de(identifiant)
            erreurs = list(dict.fromkeys(cle_id(l.id_erreur) for l in siennes if l.id_erreur))
            if not siennes:
                echecs[identifiant] = "PPT non exporté — ID imm absent du fichier audit"
            elif not erreurs:
                echecs[identifiant] = "PPT non exporté — ligne sans ID erreur (le PPT est nommé par l'ID erreur)"
            for e in erreurs:
                resultat.setdefault(lignes.commune, {}).setdefault(e, []).append(identifiant)
    return resultat


# ── Export ────────────────────────────────────────────────────────
def exporter_ppts(
    groupes: Mapping[str, Sequence[str]],
    source: SourceAudit,
    dossier: str,
    type_ids: str = "id_erreur",
    colonnes: ColonnesAudit | None = None,
    ligne_entete: int = 1,
    paralleles: int = 4,
    on_progression: Callable[[int, int, str], None] | None = None,
    on_etape: Callable[[str], None] | None = None,
    doit_arreter: Callable[[], bool] | None = None,
    acces_ppts=None,
) -> BilanExportPpt:
    """Concatène les PPT des ID de ``groupes`` (``{commune: [ID]}``), un fichier par département.

    Rapide : les dossiers des communes sont listés en parallèle, les départements sont
    traités en parallèle (``DEPARTEMENTS_PARALLELES``) et, dans chacun, les PPT sont lus
    ``LECTURES_PARALLELES`` à la fois (4 par l'API) puis ajoutés dans l'ordre. Seuls
    quelques PPT sources sont en mémoire à la fois (des milliers de PPT de 2 Mo passent).
    Un département sans aucun PPT trouvé ne crée ni dossier ni fichier.
    """
    depart = time.perf_counter()
    bilan = BilanExportPpt(dossier)
    acces = acces_ppts if acces_ppts is not None else _acces_ppts(source)
    total = sum(len(v) for v in groupes.values())
    fait = [0]
    verrou = threading.Lock()
    lectures = LECTURES_PARALLELES_API if isinstance(acces, _PptsApi) else LECTURES_PARALLELES

    def avancer(n: int, libelle: str) -> None:
        with verrou:
            fait[0] += n
            courant = fait[0]
        if on_progression is not None and n:
            on_progression(min(courant, total), total, libelle)

    if acces is None:
        for ids in groupes.values():
            bilan.echecs.update({i: "PPT non exporté — dossier SharePoint non parcourable (accès par adresse) : "
                                    "connectez-vous par le navigateur (« 🔗 Se connecter »)" for i in ids})
        return bilan
    par_commune = _ids_erreur(groupes, source, colonnes or ColonnesAudit(), type_ids, ligne_entete,
                              paralleles, doit_arreter, bilan.echecs)
    avancer(len(bilan.echecs), "")

    # PPT de chaque ID erreur : dossiers des communes listés en parallèle (réseau, SharePoint)
    def lister(commune: str):
        try:
            return commune, acces.lister(commune), None
        except Exception as exc:  # noqa: BLE001
            return commune, [], exc

    communes = sorted(par_commune, key=lambda c: (departement_de(c), c))
    with ThreadPoolExecutor(max_workers=max(1, min(lectures, len(communes) or 1)),
                            thread_name_prefix="ppt_liste") as pool:
        listes = list(pool.map(lister, communes))
    a_exporter: dict[str, list[tuple[str, list[str], str]]] = {}
    for commune, tous, exc in listes:
        ids = par_commune[commune]
        if exc is not None:
            for saisis in ids.values():
                bilan.echecs.update({i: f"PPT non exporté — dossier de la commune illisible : {exc}" for i in saisis})
            avancer(sum(len(s) for s in ids.values()), commune)
            continue
        index: dict[str, list[str]] = {}
        for chemin in tous:
            e = id_erreur_du_nom(chemin)
            if e:
                index.setdefault(e, []).append(chemin)
        for id_erreur in sorted(ids, key=_rang_id):
            chemin, raison = choisir_ppt(id_erreur, index.get(id_erreur, []))
            if chemin is None:
                bilan.echecs.update({i: raison for i in ids[id_erreur]})
                avancer(len(ids[id_erreur]), commune)
            else:
                a_exporter.setdefault(departement_de(commune), []).append((id_erreur, ids[id_erreur], chemin))

    def un_departement(departement: str) -> DepartementExporte | None:
        """Lit les PPT du département (``lectures`` à la fois) et les ajoute dans l'ordre."""
        taches = a_exporter[departement]
        resultat = DepartementExporte(departement)
        fusion = FusionPptx()
        echecs: dict[str, str] = {}

        def lire(tache):
            _id_erreur, _saisis, chemin = tache
            if doit_arreter is not None and doit_arreter():
                return tache, None, ARRET
            try:
                return tache, lire_ppt(acces, chemin), ""
            except Exception as exc:  # noqa: BLE001
                return tache, None, f"PPT illisible ({os.path.basename(chemin)}) : {exc}"

        with ThreadPoolExecutor(max_workers=lectures, thread_name_prefix=f"ppt_dep{departement}") as pool:
            for debut in range(0, len(taches), lectures * 2):          # par lots : mémoire bornée
                for (id_erreur, saisis, chemin), contenu, erreur in pool.map(lire, taches[debut:debut + lectures * 2]):
                    if contenu is not None:
                        try:
                            fusion.ajouter(contenu, id_erreur)
                            resultat.ids.append(id_erreur)
                        except (PptIllisible, zipfile.BadZipFile) as exc:
                            erreur = f"{os.path.basename(chemin)} n'est pas un PPT lisible ({exc})"
                        except Exception as exc:  # noqa: BLE001
                            erreur = f"{os.path.basename(chemin)} non ajouté : {exc}"
                    if erreur:
                        echecs.update({i: erreur for i in saisis})
                    avancer(len(saisis), f"Dep{departement}")
        if resultat.ids:
            resultat.nb_diapos = fusion.nb_diapos
            resultat.fichier = chemin_sortie(dossier, departement)
            try:
                os.makedirs(os.path.dirname(resultat.fichier), exist_ok=True)
                fusion.enregistrer(resultat.fichier)
            except PermissionError as exc:
                resultat.erreur = (f"{nom_fichier(departement)} non écrit : fichier ouvert dans PowerPoint ? "
                                   f"({exc.strerror or exc})")
            except OSError as exc:
                resultat.erreur = f"{nom_fichier(departement)} non écrit : {exc.strerror or exc}"
            if resultat.erreur:
                echecs.update({i: resultat.erreur for e, saisis, _c in taches if e in resultat.ids for i in saisis})
            elif on_etape is not None:
                on_etape(f"📦 {nom_dossier(departement)}/{nom_fichier(departement)} — {len(resultat.ids)} PPT, "
                         f"{resultat.nb_diapos} diapositive(s)")
        with verrou:
            bilan.echecs.update(echecs)
        return resultat if resultat.ids else None

    # Départements en parallèle, chacun avec ses lectures en parallèle.
    departements = sorted(a_exporter)
    with ThreadPoolExecutor(max_workers=max(1, min(DEPARTEMENTS_PARALLELES, len(departements) or 1)),
                            thread_name_prefix="ppt_departements") as pool:
        bilan.departements = [d for d in pool.map(un_departement, departements) if d is not None]
    bilan.duree = time.perf_counter() - depart
    return bilan

