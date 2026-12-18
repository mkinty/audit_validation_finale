"""Lignes **complètes** (toutes les colonnes) des ID saisis, lues dans les fichiers audit.

Sert à deux choses :

- l'export CSV « 🧾 Lignes Excel des ID » : toutes les colonnes et valeurs des
  lignes concernées, pour vérifier une mise à jour ;
- la mise à jour des PPT : l'ID erreur de chaque ID imm (le PPT porte l'ID
  erreur dans son nom) et les valeurs des colonnes (variables ``{Audit}``…).

L'onglet lu est toujours « Audit » (casse et espaces ignorés), comme pour l'audit
et la mise à jour. Les fichiers sont lus par le même accès que l'audit (dossier
local, ou version serveur téléchargée pour SharePoint).
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from concurrent.futures import ThreadPoolExecutor
import csv
from dataclasses import dataclass, field
from html import unescape
import io
import posixpath
import re
import warnings
import zipfile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

from sna.services.colonnes_excel import choisir_feuille, resoudre_colonne, table_depuis_entetes

from ..models.audit import PAR_ID_IMM
from ..models.colonnes import ColonnesAudit
from ..models.source import SourceAudit
from .lecture_audit import formater_valeur
from ..views.presentation import cellule_csv, code_commune

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


def cle_id(identifiant) -> str:
    return str(identifiant or "").strip().upper()


@dataclass
class LigneComplete:
    ligne: int                 # n° de ligne Excel
    valeurs: dict[str, str]    # en-tête → valeur affichée
    id_erreur: str = ""
    id_imm: str = ""


@dataclass
class LignesCommune:
    """Lignes d'une commune portant les ID demandés."""

    commune: str
    chemin: str = ""
    entetes: list[str] = field(default_factory=list)
    lignes: list[LigneComplete] = field(default_factory=list)
    erreur: str = ""           # fichier introuvable / illisible
    demandes: list[str] = field(default_factory=list)
    par_imm: bool = True

    def _index(self, par_imm: bool) -> dict[str, list[LigneComplete]]:
        """Lignes par ID (imm ou erreur), construit une fois : 1 000 ID ne font plus 1 000
        parcours de toutes les lignes. Reconstruit si ``lignes`` a changé."""
        cle_cache = (par_imm, id(self.lignes), len(self.lignes))
        cache = self.__dict__.setdefault("_index_cache", {})
        if cle_cache not in cache:
            index: dict[str, list[LigneComplete]] = {}
            for l in self.lignes:
                index.setdefault(cle_id(l.id_imm if par_imm else l.id_erreur), []).append(l)
            cache.clear()
            cache[cle_cache] = index
        return cache[cle_cache]

    def lignes_de(self, identifiant: str) -> list[LigneComplete]:
        return list(self._index(self.par_imm).get(cle_id(identifiant), ()))

    def lignes_de_l_id_erreur(self, id_erreur: str) -> list[LigneComplete]:
        return list(self._index(False).get(cle_id(id_erreur), ()))

    @property
    def introuvables(self) -> list[str]:
        if self.erreur:
            return list(self.demandes)
        presents = self._index(self.par_imm)
        return [i for i in self.demandes if cle_id(i) not in presents]


def lire_lignes(chemin: str, ids: Sequence[str], colonnes: ColonnesAudit, par_imm: bool = True,
                ligne_entete: int = 1) -> tuple[list[str], list[LigneComplete]]:
    """En-têtes de l'onglet « Audit » et lignes dont l'ID (imm ou erreur) est dans ``ids``.

    Raises:
        LookupError: colonne ID imm / ID erreur absente.
        sna.services.colonnes_excel.OngletIntrouvable: aucun onglet « Audit ».
    """
    voulus = {cle_id(i) for i in ids}
    classeur = load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuille = choisir_feuille(classeur)
        lignes_brutes = feuille.iter_rows(min_row=ligne_entete, values_only=True)
        entete = next(lignes_brutes, None) or ()
        entetes: list[str] = []
        vus: dict[str, int] = {}
        for rang, valeur in enumerate(entete, 1):
            nom = str(valeur).strip() if valeur is not None and str(valeur).strip() else get_column_letter(rang)
            vus[nom] = vus.get(nom, 0) + 1
            entetes.append(nom if vus[nom] == 1 else f"{nom} ({vus[nom]})")
        while entetes and entetes[-1] == get_column_letter(len(entetes)):   # colonnes vides en fin
            entetes.pop()
        table = table_depuis_entetes({i: n for i, n in enumerate(entetes, 1)})
        index_imm = resoudre_colonne(colonnes.id_imm, table)
        index_err = resoudre_colonne(colonnes.id_erreur, table)
        index = index_imm if par_imm else index_err
        if index is None:
            raise LookupError(f"colonne « {colonnes.id_imm if par_imm else colonnes.id_erreur} » introuvable")
        resultat = []
        for numero, rangee in enumerate(lignes_brutes, ligne_entete + 1):
            if index > len(rangee) or cle_id(formater_valeur(rangee[index - 1])) not in voulus:
                continue
            valeurs = {nom: formater_valeur(rangee[i]) if i < len(rangee) else ""
                       for i, nom in enumerate(entetes)}
            resultat.append(LigneComplete(
                ligne=numero, valeurs=valeurs,
                id_imm=valeurs.get(entetes[index_imm - 1], "") if index_imm else "",
                id_erreur=valeurs.get(entetes[index_err - 1], "") if index_err else "",
            ))
        nom_feuille = feuille.title
    finally:
        classeur.close()
    # Comme bp_app : une cellule portant un lien hypertexte vaut l'adresse du lien
    # (« Lien Street View » affiché « Voir » mais pointant vers Google Maps…).
    if resultat:
        par_ligne: dict[int, list[tuple[int, str]]] = {}
        for (numero, colonne), url in hyperliens(chemin, nom_feuille).items():
            par_ligne.setdefault(numero, []).append((colonne, url))
        for ligne in resultat:
            for colonne, url in par_ligne.get(ligne.ligne, []):
                if 0 < colonne <= len(entetes):
                    ligne.valeurs[entetes[colonne - 1]] = url
    return entetes, resultat


def hyperliens(chemin: str, nom_feuille: str) -> dict[tuple[int, int], str]:
    """``{(ligne, colonne): adresse}`` des liens hypertextes externes d'une feuille (lus dans le
    XML du classeur, ce que la lecture rapide d'openpyxl ignore). Vide en cas de doute."""
    try:
        with zipfile.ZipFile(chemin) as z:
            classeur = z.read("xl/workbook.xml").decode("utf-8")
            rid = None
            for balise in re.findall(r"<(?:\w+:)?sheet\b[^>]*>", classeur):
                nom, ident = re.search(r'\bname="([^"]*)"', balise), re.search(r'\br:id="([^"]+)"', balise)
                if nom and ident and unescape(nom.group(1)) == nom_feuille:
                    rid = ident.group(1)
            relations = _relations(z.read("xl/_rels/workbook.xml.rels").decode("utf-8"))
            if rid not in relations:
                return {}
            cible = relations[rid].lstrip("/")
            cible = cible if cible.startswith("xl/") else "xl/" + cible
            xml = z.read(cible).decode("utf-8")
            debut = xml.find("<hyperlinks")
            if debut < 0:
                return {}
            bloc = xml[debut:xml.find("</hyperlinks>", debut)]
            nom_rels = posixpath.join(posixpath.dirname(cible), "_rels", posixpath.basename(cible) + ".rels")
            liens = _relations(z.read(nom_rels).decode("utf-8")) if nom_rels in z.namelist() else {}
            resultat: dict[tuple[int, int], str] = {}
            for balise in re.findall(r"<(?:\w+:)?hyperlink\b[^>]*>", bloc):
                ref, ident = re.search(r'\bref="([^"]+)"', balise), re.search(r'\br:id="([^"]+)"', balise)
                if not ref or not ident or ident.group(1) not in liens:
                    continue
                col_min, ligne_min, col_max, ligne_max = range_boundaries(ref.group(1))
                for numero in range(ligne_min, ligne_max + 1):
                    for colonne in range(col_min, col_max + 1):
                        resultat[(numero, colonne)] = liens[ident.group(1)]
            return resultat
    except Exception:  # noqa: BLE001 — les liens sont un plus : jamais bloquant
        return {}


def _relations(xml: str) -> dict[str, str]:
    relations = {}
    for balise in re.findall(r"<Relationship\b[^>]*>", xml):
        ident, cible = re.search(r'\bId="([^"]+)"', balise), re.search(r'\bTarget="([^"]*)"', balise)
        if ident and cible:
            relations[ident.group(1)] = unescape(cible.group(1))
    return relations


def lire_communes(
    groupes: Mapping[str, Sequence[str]],
    source: SourceAudit,
    colonnes: ColonnesAudit,
    type_ids: str = PAR_ID_IMM,
    ligne_entete: int = 1,
    paralleles: int = 4,
    on_progression: Callable[[int, int, str], None] | None = None,
    doit_arreter: Callable[[], bool] | None = None,
    acces=None,
) -> list[LignesCommune]:
    """Lignes complètes des ID de chaque commune (dans l'ordre des communes)."""
    from .sharepoint import acces_pour

    par_imm = type_ids == PAR_ID_IMM
    communes = list(groupes)
    fait = [0]

    def une(acces_, commune: str) -> LignesCommune:
        res = LignesCommune(commune, demandes=list(groupes[commune]), par_imm=par_imm)
        if doit_arreter and doit_arreter():
            res.erreur = "arrêt demandé"
            return res
        try:
            chemin = acces_.trouver(source.racine, commune)
            if not chemin:
                res.erreur = "fichier audit introuvable"
            else:
                res.chemin = acces_.adresse(chemin)
                res.entetes, res.lignes = lire_lignes(acces_.lisible(chemin), res.demandes, colonnes,
                                                      par_imm, ligne_entete)
        except Exception as exc:  # noqa: BLE001 — une commune en erreur n'arrête pas les autres
            res.erreur = f"fichier audit illisible : {exc}"
        fait[0] += 1
        if on_progression is not None:
            on_progression(fait[0], len(communes), commune)
        return res

    def toutes(acces_) -> list[LignesCommune]:
        with ThreadPoolExecutor(max_workers=max(1, min(paralleles, len(communes) or 1))) as pool:
            return list(pool.map(lambda c: une(acces_, c), communes))

    if acces is not None:
        return toutes(acces)
    with acces_pour(source) as acces_:
        return toutes(acces_)


ENTETES_FIXES = ["Commune", "Fichier audit", "Ligne Excel", "ID saisi", "Statut"]


def generer_csv_lignes(resultats: Sequence[LignesCommune]) -> str:
    """CSV « ; » : une ligne par ligne Excel trouvée (toutes ses colonnes), plus une ligne
    par ID introuvable (statut expliqué). Les colonnes sont l'union de celles des fichiers."""
    colonnes: dict[str, None] = {}
    for r in resultats:
        for nom in r.entetes:
            colonnes.setdefault(nom, None)
    noms = list(colonnes)
    tampon = io.StringIO()
    ecrivain = csv.writer(tampon, delimiter=";", lineterminator="\r\n")
    ecrivain.writerow(ENTETES_FIXES + noms)
    for r in resultats:
        for ligne in r.lignes:
            saisi = ligne.id_imm if r.par_imm else ligne.id_erreur
            ecrivain.writerow([cellule_csv(v) for v in [code_commune(r.commune), r.chemin, ligne.ligne, saisi, "trouvé"]
                               + [ligne.valeurs.get(n, "") for n in noms]])
        for identifiant in r.introuvables:
            statut = r.erreur or "absent du fichier audit"
            ecrivain.writerow([cellule_csv(code_commune(r.commune)), r.chemin, "", identifiant, statut] + [""] * len(noms))
    return tampon.getvalue()


def bilan_lignes(resultats: Sequence[LignesCommune]) -> tuple[int, int, int]:
    """``(lignes trouvées, ID introuvables, communes en erreur)``."""
    return (sum(len(r.lignes) for r in resultats), sum(len(r.introuvables) for r in resultats),
            sum(1 for r in resultats if r.erreur))
