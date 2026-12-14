"""Import d'une liste de communes (codes INSEE) ou d'ID erreur depuis un fichier.

Formats : ``.txt`` (un code par ligne, ou séparés par espaces / virgules /
points-virgules), ``.csv`` (séparateur détecté), ``.xlsx`` / ``.xlsm``.

Dans un CSV ou un classeur, la colonne est cherchée par son en-tête (casse,
espaces, accents et ``_`` ignorés) parmi des libellés usuels — « INSEE »,
« Code INSEE », « Commune »… ou « ID erreur », « ID_erreur », « Identifiant »… —
dans les 20 premières lignes de chaque feuille. Sans colonne reconnue, tout le
contenu est lu : les codes sont ensuite extraits par le même motif que la saisie
(``sna.services.identifiants``), donc un en-tête ou une colonne de texte ne gêne pas.
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
import io
import os
import re
import unicodedata

from openpyxl import load_workbook

EXTENSIONS = (".txt", ".csv", ".xlsx", ".xlsm")

COLONNES_INSEE = ("insee", "codeinsee", "codecommune", "commune", "codeinseecommune", "inseecommune", "code")
COLONNES_ID = ("iderreur", "iderreurs", "identifiant", "identifianterreur", "id")
COLONNES_ID_IMM = ("idimm", "idimmeuble", "identifiantimmeuble", "idimmeubles", "immeuble", "imm")

_LIGNES_ENTETE = 20


class ImportImpossible(ValueError):
    """Fichier illisible ou de format non pris en charge."""


@dataclass
class ListeImportee:
    valeurs: list[str] = field(default_factory=list)
    origine: str = ""             # « colonne « INSEE » (feuille Communes) » ou « tout le fichier »

    @property
    def texte(self) -> str:
        return "\n".join(self.valeurs)


def normaliser_entete(valeur) -> str:
    texte = unicodedata.normalize("NFD", str(valeur or ""))
    texte = "".join(c for c in texte if unicodedata.category(c) != "Mn")
    return "".join(c for c in texte.casefold() if c.isalnum())


def lire_liste(chemin: str, colonnes: tuple[str, ...]) -> ListeImportee:
    """Valeurs de la colonne reconnue (``colonnes``), sinon tout le contenu du fichier."""
    extension = os.path.splitext(chemin)[1].lower()
    try:
        if extension in (".xlsx", ".xlsm"):
            return _lire_classeur(chemin, colonnes)
        if extension == ".csv":
            return _lire_tableau(_lignes_csv(_texte(chemin)), colonnes, "")
        if extension == ".txt":
            return ListeImportee(_texte(chemin).split(), "tout le fichier")
    except ImportImpossible:
        raise
    except Exception as exc:  # noqa: BLE001 — fichier corrompu, verrouillé…
        raise ImportImpossible(f"fichier illisible : {exc}") from exc
    raise ImportImpossible(f"format non pris en charge ({extension or 'sans extension'}) — "
                           f"utilisez {', '.join(EXTENSIONS)}")


def _texte(chemin: str) -> str:
    brut = open(chemin, "rb").read()
    for encodage in ("utf-8-sig", "cp1252"):
        try:
            return brut.decode(encodage)
        except UnicodeDecodeError:
            continue
    return brut.decode("latin-1")


def _lignes_csv(texte: str) -> list[list[str]]:
    echantillon = texte[:20000]
    try:
        dialecte = csv.Sniffer().sniff(echantillon, delimiters=";,\t|")
    except csv.Error:
        dialecte = csv.excel
        dialecte.delimiter = ";" if echantillon.count(";") >= echantillon.count(",") else ","
    return [ligne for ligne in csv.reader(io.StringIO(texte), dialecte)]


def _lire_classeur(chemin: str, colonnes: tuple[str, ...]) -> ListeImportee:
    classeur = load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuilles = [(f.title, [list(r) for r in f.iter_rows(values_only=True)]) for f in classeur.worksheets]
    finally:
        classeur.close()
    for titre, lignes in feuilles:                  # 1re feuille ayant la colonne cherchée
        resultat = _colonne(lignes, colonnes, titre)
        if resultat is not None:
            return resultat
    valeurs = [_cellule(v) for _, lignes in feuilles for ligne in lignes for v in ligne if _cellule(v)]
    return ListeImportee(valeurs, "tout le fichier (aucune colonne reconnue)")


def _lire_tableau(lignes: list[list], colonnes: tuple[str, ...], titre: str) -> ListeImportee:
    resultat = _colonne(lignes, colonnes, titre)
    if resultat is not None:
        return resultat
    valeurs = [_cellule(v) for ligne in lignes for v in ligne if _cellule(v)]
    return ListeImportee(valeurs, "tout le fichier (aucune colonne reconnue)")


def _colonne(lignes: list[list], colonnes: tuple[str, ...], titre: str) -> ListeImportee | None:
    voulues = {normaliser_entete(c) for c in colonnes}
    for rang, ligne in enumerate(lignes[:_LIGNES_ENTETE]):
        entetes = [normaliser_entete(v) for v in ligne]
        for priorite in colonnes:                   # l'ordre de ``colonnes`` départage
            cle = normaliser_entete(priorite)
            if cle in entetes and cle in voulues:
                index = entetes.index(cle)
                valeurs = [_cellule(l[index]) for l in lignes[rang + 1:] if index < len(l) and _cellule(l[index])]
                libelle = ligne[index]
                ou = f" (feuille {titre})" if titre else ""
                return ListeImportee(valeurs, f"colonne « {libelle} »{ou}")
    return None


# ── ID imm et leur code INSEE, lus dans le fichier ───────────────────
# Le code INSEE d'un ID imm se déduit de son texte (« ID-58006… », « IMB/04112/… ») ; mais
# un ID d'un autre format, ou rangé dans le fichier d'une autre commune que celle de son
# préfixe, resterait introuvable. Quand le fichier importé a une colonne INSEE, c'est elle
# qui donne la commune de chaque ID imm, ligne par ligne.
_INSEE_VALIDE = re.compile(r"(2[AB]\d{3}|\d{5})")
# En-têtes INSEE usuels (comparés sans casse, accents, espaces ni « _ ») ; tout en-tête
# contenant « insee » est aussi candidat.
COLONNES_INSEE_IDS = ("insee", "codeinsee", "inseecommune", "codeinseecommune", "inseecom", "cominsee",
                      "codecommune", "codgeo", "depcom", "numinsee", "commune", "code")


def normaliser_insee(valeur) -> str:
    """Code INSEE d'une cellule (« 13001 », 4112 → « 04112 », « 2a004 » → « 2A004 », « 13001.0 »),
    ou « » si la valeur n'en est pas un."""
    if valeur is None or isinstance(valeur, bool):
        return ""
    if isinstance(valeur, float) and valeur.is_integer():
        valeur = int(valeur)
    texte = "".join(str(valeur).split()).upper()
    if texte.endswith(".0") and texte[:-2].isdigit():
        texte = texte[:-2]
    if texte.isdigit() and len(texte) == 4:            # zéro de tête perdu dans Excel
        texte = "0" + texte
    return texte if _INSEE_VALIDE.fullmatch(texte) else ""


def _est_entete_insee(cle: str) -> bool:
    return "insee" in cle or cle in {normaliser_entete(c) for c in COLONNES_INSEE_IDS}


@dataclass
class IdsImmImportes(ListeImportee):
    """ID imm d'un fichier et, quand il a une colonne INSEE, le code INSEE de chacun."""

    insee: dict[str, str] = field(default_factory=dict)      # ID imm → code INSEE (colonne du fichier)
    colonne_insee: str = ""

    @property
    def texte(self) -> str:
        """Une ligne par ID ; « ID<tab>INSEE » quand l'INSEE vient du fichier (relu par la saisie)."""
        return "\n".join(f"{v}\t{self.insee[v]}" if v in self.insee else v for v in self.valeurs)


def lire_ids_imm(chemin: str) -> IdsImmImportes:
    """ID imm d'un fichier, avec le code INSEE de leur ligne si une colonne INSEE existe.

    Les colonnes sont cherchées (casse, accents, espaces et « _ » ignorés) sur une même ligne
    d'en-tête : « ID imm », « ID_IMM », « Id immeuble »… et « INSEE », « Code INSEE »,
    « code_insee », « CODGEO »… Parmi plusieurs colonnes INSEE possibles, celle qui donne le
    plus de codes valides est retenue. Sans colonne INSEE : comme :func:`lire_liste`.
    """
    extension = os.path.splitext(chemin)[1].lower()
    try:
        if extension in (".xlsx", ".xlsm"):
            classeur = load_workbook(chemin, read_only=True, data_only=True)
            try:
                feuilles = [(f.title, [list(r) for r in f.iter_rows(values_only=True)]) for f in classeur.worksheets]
            finally:
                classeur.close()
        elif extension == ".csv":
            feuilles = [("", _lignes_csv(_texte(chemin)))]
        else:
            feuilles = []
    except Exception as exc:  # noqa: BLE001
        raise ImportImpossible(f"fichier illisible : {exc}") from exc
    for titre, lignes in feuilles:
        resultat = _ids_et_insee(lignes, titre)
        if resultat is not None:
            return resultat
    liste = lire_liste(chemin, COLONNES_ID_IMM)
    return IdsImmImportes(liste.valeurs, liste.origine)


def _ids_et_insee(lignes: list[list], titre: str) -> IdsImmImportes | None:
    for rang, ligne in enumerate(lignes[:_LIGNES_ENTETE]):
        cles = [normaliser_entete(v) for v in ligne]
        exactes = [normaliser_entete(c) for c in COLONNES_ID_IMM]
        col_id = next((cles.index(c) for c in exactes if c in cles), None)       # « ID imm », « ID_IMM »…
        for motif in ("idimm", "immeuble"):                                       # « ID imm (IPE) », « Id d'immeuble »
            if col_id is None:
                col_id = next((i for i, c in enumerate(cles) if motif in c and not c.startswith("nb")
                               and not c.startswith("nombre")), None)
        if col_id is None:
            continue
        donnees = [l for l in lignes[rang + 1:] if col_id < len(l) and _cellule(l[col_id])]
        candidates = [i for i, c in enumerate(cles) if c and i != col_id and _est_entete_insee(c)]

        def valides(i: int) -> int:
            return sum(1 for l in donnees if i < len(l) and normaliser_insee(l[i]))

        col_insee = max(candidates, key=lambda i: (valides(i), "insee" in cles[i]), default=None)
        if col_insee is not None and not valides(col_insee):
            col_insee = None
        valeurs, insee = [], {}
        for l in donnees:
            identifiant = "".join(_cellule(l[col_id]).split()).upper()
            if identifiant not in insee and identifiant not in valeurs:
                valeurs.append(identifiant)
            code = normaliser_insee(l[col_insee]) if col_insee is not None and col_insee < len(l) else ""
            if code and identifiant not in insee:
                insee[identifiant] = code
        ou = f" (feuille {titre})" if titre else ""
        libelle_insee = str(ligne[col_insee]).strip() if col_insee is not None else ""
        origine = f"colonne « {ligne[col_id]} »{ou}" + (
            f", INSEE lu dans « {libelle_insee} » pour {len(insee)} ID" if insee else ", sans colonne INSEE")
        return IdsImmImportes(valeurs, origine, insee=insee, colonne_insee=libelle_insee)
    return None


def _cellule(valeur) -> str:
    if valeur is None:
        return ""
    if isinstance(valeur, float) and valeur.is_integer():
        valeur = int(valeur)
    if isinstance(valeur, int):
        # Code INSEE saisi comme nombre dans Excel : le zéro de tête a été perdu (4006 → 04006).
        return f"{valeur:05d}" if 0 < valeur < 100000 else str(valeur)
    return str(valeur).strip()
