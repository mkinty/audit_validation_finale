"""Lecture des colonnes auditées dans l'onglet « Audit » d'un fichier.

Seules cinq colonnes sont utiles (ID erreur, Validation finale, Audit, Date
audit, Auditeur) : plutôt que de charger tout le classeur avec openpyxl, on
réutilise la lecture en flux du XML du moteur ``sna``
(``sna.services.lecture_rapide``), qui ne décode que la colonne demandée. Une
structure de classeur inattendue fait basculer sur openpyxl en lecture seule —
même résultat, plus lent.

Comme pour la mise à jour, c'est toujours l'onglet nommé « Audit » qui est lu
(casse et espaces ignorés), jamais l'onglet actif.

D'autres colonnes peuvent être lues en plus (``supplementaires``) : celles qu'écrivent
les règles de la mise à jour, affichées par le ré-audit qui la suit. Elles sont
facultatives : une colonne absente donne un avertissement, jamais un échec.

Les cinq colonnes sont **obligatoires** : les quatre colonnes contrôlées
(Audit, Date audit, Auditeur, Validation finale) font chacune partie des
critères de validité d'une ligne. Une colonne absente fait échouer la lecture
(:class:`ColonneAbsente`, qui les cite toutes) plutôt que de déclarer à tort
toutes les lignes non valides.
"""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
import re
import warnings

from openpyxl import load_workbook

from sna.services.colonnes_excel import (
    choisir_feuille, entete_est_date, entetes_depuis_feuille, resoudre_colonne,
    table_depuis_entetes, to_num,
)
from sna.services.lecture_rapide import LectureImpossible, lire_colonne, lire_entetes

from ..models.audit import LigneAudit
from ..models.colonnes import ColonnesAudit

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

_EPOQUE_EXCEL = datetime(1899, 12, 30)
_LETTRE = re.compile(r"[A-Z]{1,3}")

# Bornes raisonnables d'un numéro de série Excel interprété comme une date
# (1954 → 2119) : en deçà ou au-delà, la valeur reste affichée telle quelle.
_SERIE_MIN, _SERIE_MAX = 20_000, 80_000


class ColonneAbsente(LookupError):
    """Une colonne obligatoire (ID erreur ou colonne contrôlée) est absente."""


@dataclass
class LectureAudit:
    """Contenu utile d'un fichier audit."""

    lignes: list[LigneAudit] = field(default_factory=list)
    avertissements: list[str] = field(default_factory=list)
    nb_lignes_lues: int = 0
    mode: str = "rapide"   # « rapide » (XML en flux) ou « openpyxl » (repli)


def lire_audit(
    chemin: str, colonne_id: str, colonnes: ColonnesAudit, ligne_entete: int = 1,
    supplementaires: Sequence[str] = (),
) -> LectureAudit:
    """Lit les lignes portant un ID erreur ou un ID imm, et leurs colonnes d'audit.

    ``supplementaires`` : autres colonnes à lire (nom d'en-tête ou lettre), rangées dans
    ``LigneAudit.valeurs`` sous le libellé demandé ; absentes : avertissement.

    Raises:
        ColonneAbsente: colonne des ID erreur, des ID imm ou colonne contrôlée absente.
        sna.services.colonnes_excel.OngletIntrouvable: aucun onglet « Audit ».
    """
    try:
        return _lire_rapide(chemin, colonne_id, colonnes, ligne_entete, supplementaires)
    except LectureImpossible:
        lecture = _lire_openpyxl(chemin, colonne_id, colonnes, ligne_entete, supplementaires)
        lecture.mode = "openpyxl"
        return lecture


# ── Chemin rapide : XML en flux ───────────────────────────────────
def _lire_rapide(chemin, colonne_id, colonnes, ligne_entete, supplementaires=()) -> LectureAudit:
    entetes = lire_entetes(chemin, ligne_entete)
    if not entetes:
        raise LectureImpossible("ligne d'en-tête vide")
    index_id, index_imm, index_info, avertissements = _resoudre(entetes, colonne_id, colonnes)
    index_sup, absentes = _resoudre_supplementaires(entetes, supplementaires)

    derniere = ligne_entete
    identifiants: dict[str, dict[int, str]] = {"id_erreur": {}, "id_imm": {}}
    for cle, index in (("id_erreur", index_id), ("id_imm", index_imm)):
        for ligne, valeur in lire_colonne(chemin, index, ligne_entete + 1):
            texte = formater_valeur(valeur, brut=True)
            if texte:
                derniere = max(derniere, ligne)
                identifiants[cle][ligne] = texte
    lignes = set(identifiants["id_erreur"]) | set(identifiants["id_imm"])

    lues: dict[tuple[int, bool], dict[int, str]] = {}   # une colonne n'est lue qu'une fois

    def colonne(index: int, en_date: bool) -> dict[int, str]:
        if (index, en_date) not in lues:
            lues[(index, en_date)] = _colonne(chemin, index, ligne_entete, lignes, en_date=en_date)
        return lues[(index, en_date)]

    valeurs = {cle: colonne(index, en_date) for cle, (index, en_date) in index_info.items()}
    sup = {nom: colonne(index, en_date) for nom, (index, en_date) in index_sup.items()}

    return LectureAudit(
        lignes=_assembler(identifiants, valeurs, sup),
        avertissements=avertissements + absentes,
        nb_lignes_lues=max(derniere - ligne_entete, 0),
    )


def _colonne(chemin, index, ligne_entete, ids, en_date=False) -> dict[int, str]:
    """Valeurs d'une colonne, restreintes aux lignes portant un ID erreur."""
    return {
        ligne: formater_valeur(valeur, en_date=en_date, brut=True)
        for ligne, valeur in lire_colonne(chemin, index, ligne_entete + 1)
        if ligne in ids
    }


# ── Repli : openpyxl en lecture seule ─────────────────────────────
def _lire_openpyxl(chemin, colonne_id, colonnes, ligne_entete, supplementaires=()) -> LectureAudit:
    classeur = load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuille = choisir_feuille(classeur)
        entetes = entetes_depuis_feuille(feuille, ligne_entete)
        index_id, index_imm, index_info, avertissements = _resoudre(entetes, colonne_id, colonnes)
        index_sup, absentes = _resoudre_supplementaires(entetes, supplementaires)
        utiles = [index_id, index_imm, *(i for i, _ in index_info.values()),
                  *(i for i, _ in index_sup.values())]
        col_min, col_max = min(utiles), max(utiles)

        identifiants: dict[str, dict[int, str]] = {"id_erreur": {}, "id_imm": {}}
        valeurs: dict[str, dict[int, str]] = {k: {} for k in index_info}
        sup: dict[str, dict[int, str]] = {k: {} for k in index_sup}
        ligne = ligne_entete
        for ligne, rangee in enumerate(
            feuille.iter_rows(
                min_row=ligne_entete + 1, min_col=col_min, max_col=col_max, values_only=True,
            ),
            start=ligne_entete + 1,
        ):
            def lire(index):
                rang = index - col_min
                return rangee[rang] if rang < len(rangee) else None

            id_erreur, id_imm = formater_valeur(lire(index_id)), formater_valeur(lire(index_imm))
            if not id_erreur and not id_imm:
                continue
            if id_erreur:
                identifiants["id_erreur"][ligne] = id_erreur
            if id_imm:
                identifiants["id_imm"][ligne] = id_imm
            for cle, (index, en_date) in index_info.items():
                valeurs[cle][ligne] = formater_valeur(lire(index), en_date=en_date)
            for nom, (index, en_date) in index_sup.items():
                sup[nom][ligne] = formater_valeur(lire(index), en_date=en_date)

        return LectureAudit(
            lignes=_assembler(identifiants, valeurs, sup),
            avertissements=avertissements + absentes,
            nb_lignes_lues=max(ligne - ligne_entete, 0),
        )
    finally:
        classeur.close()


# ── Résolution des colonnes ───────────────────────────────────────
def _resoudre(entetes: dict[int, str], colonne_id: str, colonnes: ColonnesAudit):
    """Index des colonnes ; lève pour une colonne obligatoire absente."""
    table = table_depuis_entetes(entetes)
    noms = {i: n for i, n in entetes.items()}

    def trouver(reference: str) -> int | None:
        index = resoudre_colonne(reference, table)
        if index is None or index in noms:
            return index
        # Colonne sans en-tête : retenue seulement si l'utilisateur a saisi
        # explicitement une lettre (« Z »), jamais pour un libellé absent.
        return index if _LETTRE.fullmatch(reference.strip()) else None

    index_id = trouver(colonne_id)
    if index_id is None:
        raise ColonneAbsente(f"colonne « {colonne_id} » (ID erreur) introuvable")
    index_imm = trouver(colonnes.id_imm)
    if index_imm is None:
        raise ColonneAbsente(
            f"colonne « {colonnes.id_imm} » introuvable — c'est l'identifiant unique de chaque ligne, "
            "utilisé par les mises à jour"
        )

    index_info: dict[str, tuple[int, bool]] = {}
    absentes = []
    for cle, libelle in colonnes.controlees().items():
        index = trouver(libelle)
        if index is None:
            absentes.append(f"« {libelle} »")
            continue
        en_date = cle == "date_audit" or entete_est_date(noms.get(index, libelle))
        index_info[cle] = (index, en_date)
    if absentes:
        pluriel = "s" if len(absentes) > 1 else ""
        raise ColonneAbsente(
            f"colonne{pluriel} {', '.join(absentes)} introuvable{pluriel} — "
            "les quatre colonnes contrôlées sont obligatoires"
        )
    return index_id, index_imm, index_info, []


def _resoudre_supplementaires(entetes: dict[int, str], supplementaires: Sequence[str]):
    """``({libellé demandé: (index, en_date)}, [avertissements des colonnes absentes])``."""
    table = table_depuis_entetes(entetes)
    index_sup: dict[str, tuple[int, bool]] = {}
    absentes = []
    for nom in dict.fromkeys(n for n in supplementaires if str(n).strip()):
        index = resoudre_colonne(nom, table)
        if index is None or (index not in entetes and not _LETTRE.fullmatch(nom.strip())):
            absentes.append(f"colonne « {nom} » (règle de mise à jour) introuvable : non affichée")
            continue
        index_sup[nom] = (index, entete_est_date(entetes.get(index, nom)))
    return index_sup, absentes


def _assembler(identifiants: dict[str, dict[int, str]], valeurs: dict[str, dict[int, str]],
               sup: dict[str, dict[int, str]] | None = None) -> list[LigneAudit]:
    """Une ligne par ligne portant un ID erreur **ou** un ID imm."""
    lignes = sorted(set(identifiants["id_erreur"]) | set(identifiants["id_imm"]))
    sup = sup or {}
    return [
        LigneAudit(
            ligne=ligne,
            id_erreur=identifiants["id_erreur"].get(ligne, ""),
            id_imm=identifiants["id_imm"].get(ligne, ""),
            validation=valeurs.get("validation", {}).get(ligne, ""),
            audit=valeurs.get("audit", {}).get(ligne, ""),
            date_audit=valeurs.get("date_audit", {}).get(ligne, ""),
            auditeur=valeurs.get("auditeur", {}).get(ligne, ""),
            valeurs={nom: col.get(ligne, "") for nom, col in sup.items()},
        )
        for ligne in lignes
    ]


# ── Mise en forme des valeurs lues ────────────────────────────────
def formater_valeur(valeur, en_date: bool = False, brut: bool = False) -> str:
    """Valeur de cellule → texte affichable.

    ``brut`` : la valeur vient du XML (une date y est un numéro de série) ;
    dans une colonne de dates, ce numéro est reconverti en ``JJ/MM/AAAA``.
    """
    if valeur is None:
        return ""
    if isinstance(valeur, datetime):
        return valeur.strftime("%d/%m/%Y" if valeur.time() == time() else "%d/%m/%Y %H:%M")
    if isinstance(valeur, date):
        return valeur.strftime("%d/%m/%Y")
    if isinstance(valeur, bool):
        return "VRAI" if valeur else "FAUX"
    if en_date:
        serie = to_num(valeur)
        if serie is not None and _SERIE_MIN <= serie <= _SERIE_MAX:
            moment = _EPOQUE_EXCEL + timedelta(days=serie)
            return formater_valeur(moment.replace(microsecond=0))
    if isinstance(valeur, float) and valeur.is_integer():
        return str(int(valeur))
    texte = str(valeur).strip()
    if brut and texte.endswith(".0") and to_num(texte) is not None:
        return texte[:-2]
    return texte
