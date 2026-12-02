"""Règles de mise à jour des PPT d'analyse (``cas_analyse_<ID erreur>.pptx``).

Deux **champs** du PPT, remplis comme le fait bp_app (cf. ``services.ppt``) :

    Analyse            la zone « Analyse » (sous le libellé « Analyses: ») reçoit
                       la nouvelle valeur — texte vierge « Analyse » du template
                       ou analyse déjà écrite ;
    Lien Street View   la ligne « Lien Street View : … » devient
                       « Lien Street View : <nouvelle valeur> ».

Chaque champ s'active séparément ; sa valeur accepte les variables ci-dessous
(ex. ``{Lien Street View}`` : la colonne du même nom du fichier audit, l'adresse
du lien hypertexte si la cellule en porte un). Une valeur qui reste **vide** pour un
ID (colonne vide) ne modifie pas le champ.

En option, des **remplacements libres** (« Autres remplacements ») : quel texte
chercher dans les diapositives et par quoi le remplacer, dans l'ordre.

Trois façons de chercher :

    contient     le texte trouvé est remplacé, le reste de la ligne est gardé
                 (« IPE OK » → « IPE KO » dans « (1 - IPE OK): adresse au … ») ;
    ligne        toute ligne (paragraphe) qui **commence** par le texte est
                 remplacée entièrement (« type de problème » → « type de problème: X ») ;
    regex        expression régulière ; ``\\1``, ``\\2``… reprennent les groupes.

Le texte de remplacement accepte des **variables** entre accolades :

    {date}        date du jour (JJ/MM/AAAA)
    {commune}     code INSEE de la commune
    {id_erreur}   ID erreur du PPT
    {id_imm}      ID imm concerné(s), séparés par des virgules
    {<colonne>}   valeur de cette colonne du fichier audit, **après** la mise à
                  jour de l'Excel (ex. {Audit}, {Date audit}, {Auditeur}) —
                  première ligne de l'ID erreur ; casse et espaces ignorés.

Une variable inconnue est laissée telle quelle (et signalée).
"""

from __future__ import annotations

from dataclasses import dataclass, field
import re

CONTIENT, LIGNE, REGEX = "contient", "ligne", "regex"
MODES = {
    CONTIENT: "contient",
    LIGNE: "ligne commençant par",
    REGEX: "expression régulière",
}
VARIABLES = ("date", "commune", "id_erreur", "id_imm")

_VARIABLE = re.compile(r"\{([^{}\r\n]+)\}")


def cle_variable(nom: str) -> str:
    """Clé de comparaison d'un nom de variable / de colonne (casse et espaces ignorés)."""
    return " ".join(str(nom).split()).casefold()


@dataclass
class RegleTexte:
    """Un remplacement de texte dans les diapositives."""

    rechercher: str
    remplacer: str = ""
    libelle: str = ""
    actif: bool = True
    mode: str = CONTIENT
    casse: bool = False          # vrai : « IPE » ne trouve pas « ipe »

    # ── Contrôle ──────────────────────────────────────────────────
    def erreur(self) -> str | None:
        """Pourquoi la règle est inapplicable (``None`` : elle est correcte)."""
        if not self.rechercher.strip():
            return "texte à rechercher vide"
        if self.mode not in MODES:
            return f"mode inconnu « {self.mode} »"
        if self.mode == REGEX:
            try:
                re.compile(self.rechercher)
            except re.error as exc:
                return f"expression régulière invalide : {exc}"
        return None

    def resume(self) -> str:
        nom = f"{self.libelle} : " if self.libelle.strip() else ""
        sens = {CONTIENT: "", LIGNE: "ligne « … » commençant par ", REGEX: "regex "}[self.mode] \
            if self.mode in MODES else ""
        return f"{nom}{sens}« {self.rechercher} » → « {self.remplacer} »"

    # ── Application ───────────────────────────────────────────────
    def appliquer(self, texte: str, valeurs: dict[str, str] | None = None,
                  manquantes: set[str] | None = None) -> tuple[str, int]:
        """``(texte modifié, nombre de remplacements)`` sur le texte d'une ligne."""
        if self.erreur():
            return texte, 0
        remplacement = remplir(self.remplacer, valeurs or {}, manquantes)
        drapeaux = 0 if self.casse else re.IGNORECASE
        if self.mode == LIGNE:
            debut = len(texte) - len(texte.lstrip())
            corps = texte[debut:]
            cherche = self.rechercher.strip()
            if (corps if self.casse else corps.casefold()).startswith(cherche if self.casse else cherche.casefold()):
                nouveau = texte[:debut] + remplacement
                return nouveau, (1 if nouveau != texte else 0)
            return texte, 0
        if self.mode == REGEX:
            modele = re.compile(self.rechercher, drapeaux)
            # \1, \2… du gabarit sont interprétés ; pas les « \ » des valeurs insérées.
            gabarit = remplir(self.remplacer, {k: v.replace("\\", "\\\\") for k, v in (valeurs or {}).items()})
            try:
                nouveau, n = modele.subn(lambda m: m.expand(gabarit), texte)
            except (re.error, IndexError):          # groupe inexistant : texte pris tel quel
                nouveau, n = modele.subn(lambda m: remplacement, texte)
            return nouveau, (n if nouveau != texte else 0)
        modele = re.compile(re.escape(self.rechercher), drapeaux)
        nouveau, n = modele.subn(lambda m: remplacement, texte)
        return nouveau, (n if nouveau != texte else 0)

    # ── Sérialisation ─────────────────────────────────────────────
    def to_dict(self) -> dict:
        return {"libelle": self.libelle, "actif": self.actif, "mode": self.mode,
                "rechercher": self.rechercher, "remplacer": self.remplacer, "casse": self.casse}

    @staticmethod
    def from_dict(data: dict) -> "RegleTexte":
        mode = str(data.get("mode") or CONTIENT)
        return RegleTexte(
            rechercher=str(data.get("rechercher") or ""),
            remplacer=str(data.get("remplacer") or ""),
            libelle=str(data.get("libelle") or ""),
            actif=bool(data.get("actif", True)),
            mode=mode if mode in MODES else CONTIENT,
            casse=bool(data.get("casse", False)),
        )


@dataclass
class ChampPpt:
    """Un champ du PPT (Analyse, Lien Street View) : activé ou non, et sa nouvelle valeur."""

    actif: bool = False
    valeur: str = ""

    def to_dict(self) -> dict:
        return {"actif": self.actif, "valeur": self.valeur}

    @staticmethod
    def from_dict(data, defaut: "ChampPpt") -> "ChampPpt":
        if not isinstance(data, dict):
            return ChampPpt(defaut.actif, defaut.valeur)
        return ChampPpt(bool(data.get("actif", False)), str(data.get("valeur") or ""))


LIEN_DEFAUT = "{Lien Street View}"


@dataclass
class ReglesPpt:
    """Champs Analyse / Lien Street View, puis remplacements libres dans l'ordre."""

    regles: list[RegleTexte] = field(default_factory=list)
    analyse: ChampPpt = field(default_factory=ChampPpt)
    lien: ChampPpt = field(default_factory=lambda: ChampPpt(False, LIEN_DEFAUT))

    @property
    def actives(self) -> list[RegleTexte]:
        """Remplacements libres actifs et corrects."""
        return [r for r in self.regles if r.actif and r.erreur() is None]

    @property
    def a_appliquer(self) -> bool:
        """Au moins un champ ou un remplacement actif."""
        return self.analyse.actif or self.lien.actif or bool(self.actives)

    @property
    def nb_actives(self) -> int:
        return int(self.analyse.actif) + int(self.lien.actif) + len(self.actives)

    def resumes(self) -> list[str]:
        """Ce qui sera fait, une ligne par champ / remplacement actif."""
        lignes = []
        if self.analyse.actif:
            lignes.append(f"Analyse → « {_court(self.analyse.valeur)} »")
        if self.lien.actif:
            lignes.append(f"Lien Street View : « {_court(self.lien.valeur)} »")
        return lignes + [r.resume() for r in self.actives]

    def erreurs(self) -> list[str]:
        """Champs / remplacements actifs inapplicables."""
        erreurs = [f"{nom} : nouvelle valeur vide" for nom, champ in
                   (("Analyse", self.analyse), ("Lien Street View", self.lien))
                   if champ.actif and not champ.valeur.strip()]
        return erreurs + [f"R{i} : {r.erreur()}" for i, r in enumerate(self.regles, 1) if r.actif and r.erreur()]

    def to_dict(self) -> dict:
        return {"analyse": self.analyse.to_dict(), "lien": self.lien.to_dict(),
                "regles": [r.to_dict() for r in self.regles]}

    @staticmethod
    def from_dict(data) -> "ReglesPpt":
        if not isinstance(data, dict):
            return ReglesPpt.defaut()
        defaut = ReglesPpt.defaut()
        regles = data.get("regles")
        return ReglesPpt(
            regles=[RegleTexte.from_dict(r) for r in regles if isinstance(r, dict)] if isinstance(regles, list)
            else defaut.regles,
            analyse=ChampPpt.from_dict(data.get("analyse"), defaut.analyse),
            lien=ChampPpt.from_dict(data.get("lien"), defaut.lien),
        )

    @staticmethod
    def defaut() -> "ReglesPpt":
        """Champs désactivés ; le lien proposé est la colonne « Lien Street View » du fichier audit."""
        return ReglesPpt()

    def copie(self) -> "ReglesPpt":
        return ReglesPpt.from_dict(self.to_dict())


def _court(texte: str, n: int = 60) -> str:
    texte = " ⏎ ".join(l.strip() for l in texte.strip().splitlines())
    return texte if len(texte) <= n else texte[:n - 1] + "…"


def remplir(gabarit: str, valeurs: dict[str, str], manquantes: set[str] | None = None) -> str:
    """Remplace les ``{variables}`` connues de ``valeurs`` (clés : :func:`cle_variable`)."""
    def remplacer(m: re.Match) -> str:
        cle = cle_variable(m.group(1))
        if cle in valeurs:
            return valeurs[cle]
        if manquantes is not None:
            manquantes.add(m.group(1).strip())
        return m.group(0)

    return _VARIABLE.sub(remplacer, gabarit)


def variables_utilisees(regles: ReglesPpt) -> list[str]:
    """Variables citées par les règles actives (pour les annoncer à l'utilisateur)."""
    vues: dict[str, str] = {}
    gabarits = [r.remplacer for r in regles.actives]
    gabarits += [c.valeur for c in (regles.analyse, regles.lien) if c.actif]
    for gabarit in gabarits:
        for m in _VARIABLE.finditer(gabarit):
            vues.setdefault(cle_variable(m.group(1)), m.group(1).strip())
    return list(vues.values())
