"""Mise à jour des PPT d'analyse des ID mis à jour.

**Quel PPT ?** Celui de l'ID erreur : son nom se termine par ``_<ID erreur>.pptx``
(``cas_analyse_73150_88.pptx``), casse ignorée, cherché dans le dossier de la commune
``<racine>/Dep<XX>/<commune>`` et ses sous-dossiers (``Analyse``…). Même règle que
dispatch_data_by_id, sans approximation : ``cas_analyse_73150_088.pptx`` ou
``… (1).pptx`` ne sont pas l'ID erreur 73150_88, et si plusieurs PPT portent le même ID
erreur, aucun n'est modifié (ambigu, signalé). Pour un **ID imm**, l'ID erreur est lu
dans le fichier audit (même ligne).

**Quelles modifications ?** Les règles PPT (``models.regles_ppt``), appliquées ligne
par ligne (paragraphe) au texte des diapositives, tableaux compris. Le fichier est
édité directement dans son XML (comme dispatch_data_by_id, sans PowerPoint) : seuls
les textes touchés changent ; la mise en forme d'un texte remplacé à l'intérieur d'un
même fragment est gardée, sinon la ligne prend celle de son premier fragment.

**Écriture.** Dossier local / synchronisé : fichier temporaire remplacé d'un coup ; un
PPT ouvert dans PowerPoint (fichier ``~$`` présent, ou accès refusé) est laissé
intact et signalé. SharePoint (API, session du navigateur) : téléchargement avec sa
version, envoi **seulement** si personne ne l'a enregistré entre-temps (sinon
nouvelle lecture), refus si le PPT est extrait ou ouvert. En simulation rien n'est
écrit : seuls les remplacements sont comptés.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import date
from html import unescape
import io
import os
import re
import struct
import threading
import time
import zipfile
import zlib

from sna.services.fichiers import dossier_commune

from ..models.audit import PAR_ID_IMM
from ..models.colonnes import ColonnesAudit
from ..models.regles_ppt import ReglesPpt, RegleTexte, cle_variable, remplir
from ..models.source import API, URL, SourceAudit
from .lignes_excel import LignesCommune, cle_id, lire_communes

# ── Nom d'un PPT ──────────────────────────────────────────────────
_ID_DANS_NOM = re.compile(r"(?:^|_)((?:2[AB]|\d{2})\d{3}_\d+)\.pptx$", re.I)


def id_erreur_du_nom(nom: str) -> str | None:
    """``cas_analyse_73150_88.pptx`` → ``73150_88`` (``None`` : pas un PPT d'ID erreur)."""
    base = os.path.basename(nom)
    if base.startswith("~$"):
        return None
    m = _ID_DANS_NOM.search(base)
    return m.group(1).upper() if m else None


# ── Édition du XML des diapositives ───────────────────────────────
_DIAPO = re.compile(r"^ppt/slides/slide\d+\.xml$")
_PARA = re.compile(r"<a:p(?:\s[^>]*[^/>])?>.*?</a:p>", re.S)
_T = re.compile(r"(<a:t(?:\s[^>]*[^/>])?>)(.*?)(</a:t>)", re.S)
_FORME = re.compile(r"<p:sp>.*?</p:sp>", re.S)
_TXBODY = re.compile(r"(<p:txBody>)(.*?)(</p:txBody>)", re.S)
_RUN = re.compile(r"<a:r>.*?</a:r>", re.S)
_FIN_PARA = re.compile(r"<a:endParaRPr\b[^>]*?(?:/>|>.*?</a:endParaRPr>)", re.S)
_HLINK = re.compile(r'<a:hlinkClick\b[^>]*\br:id="([^"]+)"')
_HLINK_BLOC = re.compile(r"<a:hlinkClick\b[^>]*?(?:/>|>.*?</a:hlinkClick>)", re.S)
# Libellés fixes des templates (bp_app, IA) : jamais la zone « Analyse ».
_LIBELLES = re.compile(r"^(analyses\s*:|lien street view|sna nombre|ipe nombre|type de probl|\{\{photo|photo$)",
                       re.I)
LIBELLE_LIEN = "Lien Street View : "
ANALYSE, LIEN = "Analyse", "Lien Street View"
MODIFIE, A_JOUR, INTROUVABLE = "modifié", "déjà à jour", "introuvable"


def _echapper(texte: str) -> str:
    return texte.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _texte(xml: str) -> str:
    return unescape("".join(m.group(2) for m in _T.finditer(xml)))


def _est_libelle(texte: str) -> bool:
    t = texte.strip()
    return bool(_LIBELLES.match(t)) or "adresse au" in t.lower()


def _est_lien(texte: str) -> bool:
    return texte.strip().lower().startswith("lien street view")


def _appliquer(regles: Sequence[RegleTexte], texte: str, valeurs, manquantes, comptes=None) -> str:
    for rang, regle in enumerate(regles):
        texte, n = regle.appliquer(texte, valeurs, manquantes)
        if comptes is not None and n:
            comptes[rang] = comptes.get(rang, 0) + n
    return texte


def _paragraphe(para: str, regles, valeurs, manquantes, comptes, changements) -> str:
    fragments = list(_T.finditer(para))
    if not fragments:
        return para
    textes = [unescape(m.group(2)) for m in fragments]
    avant = "".join(textes)
    locaux: dict[int, int] = {}
    apres = _appliquer(regles, avant, valeurs, manquantes, locaux)
    if apres == avant:
        return para
    # Remplacement à l'intérieur de chaque fragment : la mise en forme est gardée.
    par_fragment = [_appliquer(regles, t, valeurs, set()) for t in textes]
    if "".join(par_fragment) != apres:
        par_fragment = [apres] + [""] * (len(textes) - 1)      # texte coupé entre fragments
    for rang, n in locaux.items():
        comptes[rang] = comptes.get(rang, 0) + n
    changements.append((avant, apres))
    morceaux, position = [], 0
    for m, nouveau in zip(fragments, par_fragment):
        morceaux.append(para[position:m.start()])
        morceaux.append(f"{m.group(1)}{_echapper(nouveau)}{m.group(3)}")
        position = m.end()
    morceaux.append(para[position:])
    return "".join(morceaux)


def _ecrire_para(para: str, texte: str) -> str:
    """``texte`` dans le 1er fragment du paragraphe, les autres vidés (comme bp_app). Paragraphe
    vide : un fragment est créé avec la mise en forme de fin de paragraphe."""
    if _T.search(para):
        rang = [0]

        def remplacer(m):
            rang[0] += 1
            return f"{m.group(1)}{_echapper(texte) if rang[0] == 1 else ''}{m.group(3)}"
        return _T.sub(remplacer, para)
    m = _FIN_PARA.search(para)
    rpr = m.group(0).replace("a:endParaRPr", "a:rPr") if m else ""
    position = m.start() if m else para.rindex("</a:p>")
    return para[:position] + f"<a:r>{rpr}<a:t>{_echapper(texte)}</a:t></a:r>" + para[position:]


def _texte_zone(forme: str) -> str:
    """Texte d'une zone, une ligne par paragraphe écrit (hors ligne « Lien Street View »)."""
    corps = _TXBODY.search(forme)
    paras = [_texte(p.group(0)) for p in _PARA.finditer(corps.group(2))] if corps else []
    return "\n".join(t for t in paras if t.strip() and not _est_lien(t))


def _remplir_zone(forme: str, texte: str) -> str:
    """Remplace le texte d'une zone : 1re ligne dans le 1er paragraphe écrit (sa mise en forme),
    lignes suivantes en paragraphes clonés ; anciens paragraphes écrits retirés, paragraphes vides
    (espacement) et ligne « Lien Street View » éventuelle conservés."""
    corps = _TXBODY.search(forme)
    if not corps:
        return forme
    contenu = corps.group(2)
    paras = list(_PARA.finditer(contenu))
    if not paras:
        return forme
    ecrits = [p for p in paras if _texte(p.group(0)).strip() and not _est_lien(_texte(p.group(0)))]
    modele = (ecrits or [p for p in paras if not _est_lien(_texte(p.group(0)))] or paras)[0]
    lignes = texte.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    nouveau = "".join(_ecrire_para(modele.group(0), ligne) for ligne in lignes)
    morceaux, position = [], 0
    for p in paras:
        morceaux.append(contenu[position:p.start()])
        if p is modele:
            morceaux.append(nouveau)
        elif p not in ecrits:
            morceaux.append(p.group(0))
        position = p.end()
    morceaux.append(contenu[position:])
    return forme[:corps.start(2)] + "".join(morceaux) + forme[corps.end(2):]


def _maj_relation(rels: str, rid: str, cible: str) -> str:
    if not cible:
        return rels
    return re.sub(rf'(<Relationship\b[^>]*\bId="{re.escape(rid)}"[^>]*\bTarget=")[^"]*(")',
                  lambda m: f"{m.group(1)}{_echapper(cible).replace(chr(34), '&quot;')}{m.group(2)}",
                  rels, count=1)


def _remplir_lien(para: str, lien: str, rels: str) -> tuple[str, str]:
    """« Lien Street View : <lien> » (comme bp_app). Si un fragment porte un lien hypertexte, l'URL
    y est écrite et la cible du lien mise à jour ; le libellé va dans le 1er fragment."""
    fragments = list(_RUN.finditer(para))
    porteur = next((r for r in fragments[1:] if _HLINK.search(r.group(0))), None)
    if porteur is None:
        m = _HLINK.search(fragments[0].group(0)) if fragments else None
        if m:
            rels = _maj_relation(rels, m.group(1), lien)
        return _ecrire_para(para, f"{LIBELLE_LIEN}{lien}".rstrip()), rels
    rels = _maj_relation(rels, _HLINK.search(porteur.group(0)).group(1), lien)
    morceaux, position = [], 0
    for r in fragments:
        texte = LIBELLE_LIEN if r is fragments[0] else (lien if r is porteur else "")
        morceaux.append(para[position:r.start()])
        morceaux.append(_T.sub(lambda m: f"{m.group(1)}{_echapper(texte)}{m.group(3)}", r.group(0), count=1))
        position = r.end()
    morceaux.append(para[position:])
    return "".join(morceaux), rels


def _zone_analyse(formes: list[str], textes: list[str]) -> int | None:
    """Rang de la zone « Analyse » d'une diapositive portant le libellé « Analyses: »."""
    if not any(t.strip().lower().startswith("analyses") for t in textes):
        return None
    # 1. template bp_app vierge : la zone contient exactement « Analyse »
    for i, t in enumerate(textes):
        if t.strip().casefold() == "analyse" and _TXBODY.search(formes[i]):
            return i
    # 2. analyse déjà écrite : première zone de texte qui n'est pas un libellé du template
    for i, t in enumerate(textes):
        if t.strip() and not _est_libelle(t) and _TXBODY.search(formes[i]):
            return i
    # 3. zone vide : celle juste avant la ligne « Lien Street View » (template IA), puis « Rectangle 8 »
    i_lien = next((i for i, t in enumerate(textes) if _est_lien(t)), None)
    if i_lien and not textes[i_lien - 1].strip() and _TXBODY.search(formes[i_lien - 1]) \
            and 'name="Rectangle 8"' not in formes[i_lien - 1]:
        return i_lien - 1
    return next((i for i, f in enumerate(formes) if 'name="Rectangle 8"' in f and _TXBODY.search(f)), None)


def _champs_diapo(xml: str, rels: str, analyse: str | None, lien: str | None, statut: dict, changements, diapo):
    """Remplit Analyse et / ou Lien Street View dans une diapositive ; met à jour ``statut``."""
    formes = [m.group(0) for m in _FORME.finditer(xml)]
    if not formes:
        return xml, rels
    textes = [_texte(f) for f in formes]
    nouvelles = list(formes)
    if lien is not None:
        for i, forme in enumerate(formes):
            for p in reversed(list(_PARA.finditer(forme))):
                ancien = _texte(p.group(0))
                if not _est_lien(ancien):
                    continue
                statut.setdefault(LIEN, A_JOUR)
                attendu = f"{LIBELLE_LIEN}{lien}".rstrip()
                if ancien.strip() == attendu.strip():
                    continue
                para, rels = _remplir_lien(p.group(0), lien, rels)
                forme = forme[:p.start()] + para + forme[p.end():]
                statut[LIEN] = MODIFIE
                changements.append((diapo, ancien.strip(), attendu))
            nouvelles[i] = forme
    if analyse is not None and ANALYSE not in statut:
        i = _zone_analyse(formes, textes)
        if i is not None:
            ancien = _texte_zone(nouvelles[i])
            statut[ANALYSE] = A_JOUR
            if ancien.strip() != analyse.replace("\r\n", "\n").strip():
                nouvelles[i] = _remplir_zone(nouvelles[i], analyse)
                statut[ANALYSE] = MODIFIE
                changements.append((diapo, ancien.replace("\n", " ⏎ ") or "(zone vide)",
                                    analyse.replace("\r\n", "\n").replace("\n", " ⏎ ")))
    if nouvelles == formes:
        return xml, rels
    morceaux, position = [], 0
    for m, nouvelle in zip(_FORME.finditer(xml), nouvelles):
        morceaux.append(xml[position:m.start()])
        morceaux.append(nouvelle)
        position = m.end()
    morceaux.append(xml[position:])
    return "".join(morceaux), rels


def _diapos(z: zipfile.ZipFile) -> list[str]:
    """Diapositives **de la présentation**, dans l'ordre (les anciens PPT IA contiennent des
    diapositives de template orphelines, non affichées, qu'il ne faut pas remplir)."""
    noms = set(z.namelist())
    try:
        rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
        cibles = {}
        for rel in re.findall(r"<Relationship\b[^>]*>", rels):
            ident, cible = re.search(r'\bId="([^"]+)"', rel), re.search(r'\bTarget="([^"]+)"', rel)
            if ident and cible:
                cibles[ident.group(1)] = "ppt/" + cible.group(1).lstrip("/").removeprefix("ppt/")
        ordre = [cibles.get(rid) for rid in re.findall(r'<p:sldId\b[^>]*\br:id="([^"]+)"',
                                                       z.read("ppt/presentation.xml").decode("utf-8"))]
        ordre = [n for n in ordre if n in noms]
        if ordre:
            return ordre
    except (KeyError, UnicodeDecodeError):
        pass
    return sorted((n for n in noms if _DIAPO.match(n)), key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)))


@dataclass
class EditionPpt:
    """Résultat de l'application des règles à un PPT."""

    contenu: bytes | None = None                 # nouveau fichier (``None`` : rien à changer)
    comptes: dict[int, int] = field(default_factory=dict)   # rang de remplacement libre → nombre
    champs: dict[str, str] = field(default_factory=dict)    # Analyse / Lien Street View → statut
    changements: list[tuple[str, str, str]] = field(default_factory=list)  # (diapo, avant, après)
    manquantes: set[str] = field(default_factory=set)       # variables inconnues

    @property
    def nb_remplacements(self) -> int:
        return sum(self.comptes.values()) + sum(1 for s in self.champs.values() if s == MODIFIE)


def editer_ppt(contenu: bytes, regles: Sequence[RegleTexte] = (), valeurs: Mapping[str, str] | None = None,
               analyse: str | None = None, lien: str | None = None) -> EditionPpt:
    """Remplit ``analyse`` / ``lien`` (``None`` : champ non touché) puis applique les
    remplacements libres ``regles`` au texte des diapositives de la présentation.

    Le statut de chaque champ demandé est dans ``EditionPpt.champs`` (« modifié »,
    « déjà à jour » ou « introuvable »).

    Raises:
        zipfile.BadZipFile: ce n'est pas un fichier .pptx.
    """
    valeurs = dict(valeurs or {})
    edition = EditionPpt()
    nouveaux: dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(contenu)) as z:
        noms = set(z.namelist())
        for nom in _diapos(z):
            nom_rels = nom.replace("slides/", "slides/_rels/") + ".rels"
            xml = z.read(nom).decode("utf-8")
            rels = z.read(nom_rels).decode("utf-8") if nom_rels in noms else ""
            diapo = "diapo " + re.search(r"(\d+)\.xml$", nom).group(1)
            changements: list[tuple[str, str]] = []
            xml2, rels2 = _champs_diapo(xml, rels, analyse, lien, edition.champs, edition.changements, diapo)
            if regles:
                xml2 = _PARA.sub(lambda m: _paragraphe(m.group(0), regles, valeurs, edition.manquantes,
                                                       edition.comptes, changements), xml2)
            edition.changements.extend((diapo, a, b) for a, b in changements)
            if xml2 != xml:
                nouveaux[nom] = xml2.encode("utf-8")
            if rels2 != rels:
                nouveaux[nom_rels] = rels2.encode("utf-8")
        for champ, demande in ((ANALYSE, analyse), (LIEN, lien)):
            if demande is not None:
                edition.champs.setdefault(champ, INTROUVABLE)
        if not nouveaux:
            return edition
        try:
            edition.contenu = _zip_modifie(contenu, z.infolist(), nouveaux)
        except _CopieBruteImpossible:
            sortie = io.BytesIO()
            with zipfile.ZipFile(sortie, "w", zipfile.ZIP_DEFLATED) as zo:
                for item in z.infolist():
                    zo.writestr(item, nouveaux.get(item.filename) or z.read(item.filename))
            edition.contenu = sortie.getvalue()
    return edition


class _CopieBruteImpossible(Exception):
    """Archive hors du cas simple (ZIP64, chiffrée…) : réécriture classique par zipfile."""


_LOCAL = struct.Struct("<IHHHHHIIIHH")
_CENTRAL = struct.Struct("<IHHHHHHIIIHHHHHII")
_FIN = struct.Struct("<IHHHHIIH")


def _zip_modifie(contenu: bytes, infos: list[zipfile.ZipInfo], nouveaux: Mapping[str, bytes]) -> bytes:
    """Nouvelle archive où seuls les membres ``nouveaux`` sont recompressés.

    Les autres (images, vidéos, thèmes… soit l'essentiel d'un PPT de 2 Mo) sont recopiés
    **octet pour octet, sans être décompressés** : c'était 80 % du temps de la mise à jour
    d'un PPT. Ordre des membres, dates, attributs et compression d'origine conservés.
    """
    if (len(infos) >= 0xFFFF or len(contenu) >= 0xFFFFFFFF
            or any(i.flag_bits & 0x1 or i.file_size >= 0xFFFFFFFF or i.compress_size >= 0xFFFFFFFF
                   for i in infos)):
        raise _CopieBruteImpossible
    vue = memoryview(contenu)
    morceaux: list = []
    centrale = bytearray()
    taille_sortie = 0
    for info in infos:
        debut = info.header_offset
        entete = _LOCAL.unpack_from(contenu, debut)
        if entete[0] != 0x04034B50:
            raise _CopieBruteImpossible
        long_nom, long_extra = entete[9], entete[10]
        nom = bytes(vue[debut + 30:debut + 30 + long_nom])
        heure, jour = entete[4], entete[5]
        drapeaux = info.flag_bits & ~0x8               # tailles connues : pas de descripteur de données
        if info.filename in nouveaux:
            brut = nouveaux[info.filename]
            compresseur = zlib.compressobj(6, zlib.DEFLATED, -15)
            donnees = compresseur.compress(brut) + compresseur.flush()
            methode, crc, taille = zipfile.ZIP_DEFLATED, zlib.crc32(brut), len(brut)
        else:
            position = debut + 30 + long_nom + long_extra
            donnees = vue[position:position + info.compress_size]
            methode, crc, taille = info.compress_type, info.CRC, info.file_size
        decalage = taille_sortie
        morceaux += (_LOCAL.pack(0x04034B50, info.extract_version, drapeaux, methode, heure, jour,
                                 crc, len(donnees), taille, len(nom), 0), nom, donnees)
        taille_sortie += 30 + len(nom) + len(donnees)
        centrale += _CENTRAL.pack(0x02014B50, info.create_version | (info.create_system << 8),
                                  info.extract_version, drapeaux, methode, heure, jour, crc, len(donnees),
                                  taille, len(nom), 0, 0, 0, info.internal_attr, info.external_attr, decalage)
        centrale += nom
    if taille_sortie + len(centrale) >= 0xFFFFFFFF:
        raise _CopieBruteImpossible
    fin = _FIN.pack(0x06054B50, 0, 0, len(infos), len(infos), len(centrale), taille_sortie, 0)
    return b"".join([*morceaux, centrale, fin])


def valeurs_champs(regles: ReglesPpt, valeurs: Mapping[str, str], manquantes: set[str] | None = None):
    """``(analyse, lien)`` résolus pour un ID (``None`` : champ inactif ou valeur vide)."""
    def resoudre(champ):
        if not champ.actif:
            return None
        inconnues: set[str] = set()
        texte = remplir(champ.valeur, dict(valeurs), inconnues).strip()
        if inconnues:                 # jamais « {Lien Street View} » écrit tel quel dans un PPT
            if manquantes is not None:
                manquantes.update(inconnues)
            return None
        return texte or None
    return resoudre(regles.analyse), resoudre(regles.lien)


VALEUR_VIDE = "valeur vide ou variable sans valeur — non modifié"


def apercu(chemin: str, regles: ReglesPpt, valeurs: Mapping[str, str] | None = None) -> EditionPpt:
    """Ce que les règles changeraient dans le PPT ``chemin`` (rien n'est écrit)."""
    manquantes: set[str] = set()
    analyse, lien = valeurs_champs(regles, valeurs or {}, manquantes)
    with open(chemin, "rb") as f:
        edition = editer_ppt(f.read(), regles.actives, valeurs, analyse=analyse, lien=lien)
    edition.manquantes |= manquantes
    for nom, champ, resolu in ((ANALYSE, regles.analyse, analyse), (LIEN, regles.lien, lien)):
        if champ.actif and resolu is None:
            edition.champs[nom] = VALEUR_VIDE
    return edition


def valeurs_exemple(commune: str = "", id_erreur: str = "", aujourd_hui: date | None = None) -> dict[str, str]:
    """Variables de base (sans les colonnes du fichier audit)."""
    return {"date": (aujourd_hui or date.today()).strftime("%d/%m/%Y"),
            "commune": commune, "id_erreur": id_erreur, "id_imm": ""}


# ── Résultats ─────────────────────────────────────────────────────
@dataclass
class PptTraite:
    id_erreur: str
    fichier: str
    nb_remplacements: int = 0
    ids: list[str] = field(default_factory=list)     # ID saisis concernés
    remarques: list[str] = field(default_factory=list)   # champ introuvable, valeur vide…


@dataclass
class ResultatPpt:
    commune: str
    modifies: list[PptTraite] = field(default_factory=list)
    inchanges: list[PptTraite] = field(default_factory=list)    # aucun texte à remplacer
    echecs: dict[str, str] = field(default_factory=dict)         # ID saisi → raison
    manquantes: set[str] = field(default_factory=set)
    duree: float = 0.0

    @property
    def nb_remplacements(self) -> int:
        return sum(p.nb_remplacements for p in self.modifies)

    @property
    def traites(self) -> list[PptTraite]:
        return self.modifies + self.inchanges


@dataclass
class BilanPpt:
    resultats: list[ResultatPpt] = field(default_factory=list)
    simulation: bool = False
    duree: float = 0.0

    @property
    def nb_modifies(self) -> int:
        return sum(len(r.modifies) for r in self.resultats)

    @property
    def nb_inchanges(self) -> int:
        return sum(len(r.inchanges) for r in self.resultats)

    @property
    def nb_remplacements(self) -> int:
        return sum(r.nb_remplacements for r in self.resultats)

    @property
    def echecs(self) -> dict[str, str]:
        return {i: m for r in self.resultats for i, m in r.echecs.items()}

    @property
    def manquantes(self) -> list[str]:
        return sorted({v for r in self.resultats for v in r.manquantes})

    def remarques(self) -> dict[str, list[str]]:
        """``{remarque: [PPT]}`` : champ introuvable, valeur vide pour l'ID…"""
        par_remarque: dict[str, list[str]] = {}
        for r in self.resultats:
            for p in r.traites:
                for remarque in p.remarques:
                    par_remarque.setdefault(remarque, []).append(os.path.basename(p.fichier))
        return par_remarque


class PptOuvert(RuntimeError):
    """PPT ouvert / extrait par quelqu'un : laissé intact."""


# ── Accès aux PPT d'une commune ───────────────────────────────────
class _PptsLocaux:
    """Dossier local, WebDAV ou bibliothèque synchronisée."""

    def __init__(self, racine: str):
        self.racine = racine

    def lister(self, commune: str) -> list[str]:
        dossier = dossier_commune(self.racine, commune)
        trouves = []
        for base, _dossiers, fichiers in os.walk(dossier):
            trouves.extend(os.path.join(base, f) for f in fichiers if f.lower().endswith(".pptx"))
        return sorted(trouves)

    def afficher(self, chemin: str) -> str:
        return os.path.relpath(chemin, self.racine)

    def modifier(self, chemin: str, transformer: Callable[[bytes], EditionPpt], simuler: bool) -> EditionPpt:
        verrou = os.path.join(os.path.dirname(chemin), "~$" + os.path.basename(chemin))
        if not simuler and os.path.exists(verrou):
            raise PptOuvert("PPT ouvert dans PowerPoint (fichier « ~$ » présent) — non modifié")
        with open(chemin, "rb") as f:
            edition = transformer(f.read())
        if simuler or edition.contenu is None:
            return edition
        temporaire = chemin + ".avf.tmp"
        try:
            with open(temporaire, "wb") as f:
                f.write(edition.contenu)
            os.replace(temporaire, chemin)
        except PermissionError as exc:
            raise PptOuvert(f"PPT ouvert ou verrouillé ({exc.strerror or exc}) — non modifié") from None
        finally:
            if os.path.exists(temporaire):
                os.remove(temporaire)
        return edition


class _PptsApi:
    """SharePoint par l'API (session du navigateur)."""

    TENTATIVES = 3

    def __init__(self, source: SourceAudit, client=None):
        from . import sharepoint_rest as rest
        from .sharepoint import client_pour
        self.rest = rest
        self.client = client or client_pour(source.lien)
        self.racine = rest.chemin_serveur(source.lien)

    def lister(self, commune: str) -> list[str]:
        code = commune.strip().upper()
        dossier = f"{self.racine}/Dep{code[:2]}/{code}"
        try:
            trouves = [f"{dossier}/{f['Name']}" for f in self.client.fichiers(dossier)]
        except FileNotFoundError:
            return []
        for sous, fichiers in self.client.dossiers_et_fichiers(dossier).items():
            trouves.extend(f"{dossier}/{sous}/{f['Name']}" for f in fichiers)
        return sorted(t for t in trouves if t.lower().endswith(".pptx"))

    def afficher(self, chemin: str) -> str:
        return chemin[len(self.racine):].lstrip("/") if chemin.startswith(self.racine) else chemin

    def modifier(self, chemin: str, transformer: Callable[[bytes], EditionPpt], simuler: bool) -> EditionPpt:
        import tempfile
        rest = self.rest
        if not simuler:
            etat = self.client.etat_fichier(chemin)
            if etat["CheckOutType"] != 2:
                raise PptOuvert(f"PPT extrait (check-out) par {etat['CheckedOutBy'] or 'un autre utilisateur'} "
                                "— non modifié")
        for _ in range(self.TENTATIVES):
            with tempfile.TemporaryDirectory(prefix="avf_ppt_") as dossier:
                local = os.path.join(dossier, "p.pptx")
                etag = self.client.telecharger_version(chemin, local)
                with open(local, "rb") as f:
                    edition = transformer(f.read())
            if simuler or edition.contenu is None:
                return edition
            try:
                self.client.remplacer(chemin, edition.contenu, etag)
            except rest.VersionModifiee:
                continue                       # enregistré par quelqu'un entre-temps : on relit
            except rest.FichierVerrouille as exc:
                qui = self.client.verrou_par(chemin)
                raise PptOuvert(f"PPT ouvert sur SharePoint{f' par {qui}' if qui else ''} ({exc}) "
                                "— non modifié") from None
            return edition
        raise PptOuvert(f"PPT enregistré par d'autres à chaque tentative ({self.TENTATIVES}) — rejouez plus tard")


def _acces_ppts(source: SourceAudit):
    if source.mode == API:
        return _PptsApi(source)
    if source.mode == URL:
        return None
    return _PptsLocaux(source.racine)


# ── Traitement ────────────────────────────────────────────────────
def _valeurs(lignes: LignesCommune, commune: str, id_erreur: str, ids_imm: list[str], jour: str) -> dict[str, str]:
    valeurs: dict[str, str] = {}
    premieres = lignes.lignes_de_l_id_erreur(id_erreur)
    if premieres:
        valeurs.update({cle_variable(k): v for k, v in premieres[0].valeurs.items()})
    valeurs.update({"date": jour, "commune": commune, "id_erreur": id_erreur,
                    "id_imm": ", ".join(dict.fromkeys(i for i in ids_imm if i))})
    return valeurs


# PPT d'une même commune traités en parallèle : lecture, édition et écriture d'un PPT de
# 2 Mo sont surtout des entrées / sorties (fichier, OneDrive, réseau), qui libèrent le GIL.
# Moins de fils par l'API, pour ménager SharePoint (limitation 429).
PARALLELES_PPT_LOCAL = 8
PARALLELES_PPT_API = 4
ARRET = "PPT non traité — arrêt demandé"


def traiter_commune(
    commune: str, ids: Sequence[str], lignes: LignesCommune, regles: ReglesPpt, acces,
    simuler: bool = False, jour: str = "", on_etape: Callable[[str, str], None] | None = None,
    paralleles: int = 1, on_ppt: Callable[[int], None] | None = None,
    doit_arreter: Callable[[], bool] | None = None,
) -> ResultatPpt:
    """Met à jour les PPT des ``ids`` (ID imm ou ID erreur, cf. ``lignes.par_imm``) d'une commune.

    ``paralleles`` PPT sont traités à la fois ; ``on_ppt(n)`` est appelé après chaque PPT
    avec le nombre d'ID saisis qu'il couvrait (avancement) ; ``doit_arreter`` est consulté
    avant chaque PPT : les PPT non commencés sont alors signalés « arrêt demandé ».
    """
    depart = time.perf_counter()
    res = ResultatPpt(commune)
    if lignes.erreur:
        res.echecs = {i: f"PPT non traité — {lignes.erreur}" for i in ids}
        return res
    if acces is None:
        res.echecs = {i: "PPT non traité — dossier SharePoint non parcourable (accès par adresse) : "
                         "connectez-vous par le navigateur (« 🔗 Se connecter »)" for i in ids}
        return res
    # ID saisi → ID erreur du PPT
    par_id_erreur: dict[str, list[str]] = {}
    ids_imm: dict[str, list[str]] = {}
    for identifiant in ids:
        siennes = lignes.lignes_de(identifiant)
        if lignes.par_imm:
            erreurs = list(dict.fromkeys(cle_id(l.id_erreur) for l in siennes if l.id_erreur))
            if not siennes:
                res.echecs[identifiant] = "PPT non traité — ID imm absent du fichier audit"
                continue
            if not erreurs:
                res.echecs[identifiant] = "PPT non traité — ligne sans ID erreur (le PPT est nommé par l'ID erreur)"
                continue
        else:
            erreurs = [cle_id(identifiant)]
        for e in erreurs:
            par_id_erreur.setdefault(e, []).append(identifiant)
            ids_imm.setdefault(e, []).extend([identifiant] if lignes.par_imm else [l.id_imm for l in siennes])
    if not par_id_erreur:
        return res
    try:
        tous = acces.lister(commune)
    except Exception as exc:  # noqa: BLE001
        for saisis in par_id_erreur.values():
            res.echecs.update({i: f"PPT non traité — dossier de la commune illisible : {exc}" for i in saisis})
        return res
    index: dict[str, list[str]] = {}
    for chemin in tous:
        e = id_erreur_du_nom(chemin)
        if e:
            index.setdefault(e, []).append(chemin)
    actives = regles.actives
    a_traiter: list[tuple[str, list[str], str]] = []
    for id_erreur, saisis in par_id_erreur.items():
        candidats = index.get(id_erreur, [])
        if not candidats:
            raison = f"aucun PPT « *_{id_erreur}.pptx » dans le dossier de la commune"
            res.echecs.update({i: raison for i in saisis})
        elif len(candidats) > 1:
            noms = ", ".join(os.path.basename(c) for c in candidats[:4])
            raison = f"plusieurs PPT portent l'ID erreur {id_erreur} ({noms}) : aucun modifié — gardez-en un seul"
            res.echecs.update({i: raison for i in saisis})
        else:
            a_traiter.append((id_erreur, saisis, candidats[0]))
    if on_ppt is not None:
        on_ppt(len(ids) - sum(len(s) for _, s, _ in a_traiter))     # ID déjà réglés (échecs)

    def un_ppt(tache: tuple[str, list[str], str]):
        """``(PptTraite | None, échecs, variables inconnues)`` — sans toucher à ``res`` (fils)."""
        id_erreur, saisis, chemin = tache
        if doit_arreter is not None and doit_arreter():
            return None, {i: ARRET for i in saisis}, set()
        valeurs = _valeurs(lignes, commune, id_erreur, ids_imm.get(id_erreur, []), jour)
        manquantes: set[str] = set()
        analyse, lien = valeurs_champs(regles, valeurs, manquantes)
        remarques = [f"{nom} : valeur vide pour cet ID ({champ.valeur}) — champ non modifié"
                     for nom, champ, resolu in ((ANALYSE, regles.analyse, analyse), (LIEN, regles.lien, lien))
                     if champ.actif and resolu is None]
        try:
            edition = acces.modifier(
                chemin, lambda contenu: editer_ppt(contenu, actives, valeurs, analyse=analyse, lien=lien), simuler)
        except PptOuvert as exc:
            return None, {i: str(exc) for i in saisis}, set()
        except zipfile.BadZipFile:
            return None, {i: f"{os.path.basename(chemin)} n'est pas un PPT lisible (fichier abîmé ?)"
                          for i in saisis}, set()
        except Exception as exc:  # noqa: BLE001
            return None, {i: f"PPT non modifié : {exc}" for i in saisis}, set()
        remarques += [f"zone « {nom} » introuvable dans le PPT — non modifiée" if nom == ANALYSE
                      else f"ligne « {nom} : » introuvable dans le PPT — non modifiée"
                      for nom, statut in edition.champs.items() if statut == INTROUVABLE]
        if on_etape is not None and edition.nb_remplacements:
            on_etape(commune, f"🖼 {os.path.basename(chemin)} — {edition.nb_remplacements} remplacement(s)"
                              + (" (simulation)" if simuler else ""))
        traite = PptTraite(id_erreur, acces.afficher(chemin), edition.nb_remplacements, list(saisis), remarques)
        return traite, {}, edition.manquantes | manquantes

    def suivi(tache):
        resultat = un_ppt(tache)
        if on_ppt is not None:
            on_ppt(len(tache[1]))
        return resultat

    fils = max(1, min(paralleles, len(a_traiter)))
    if fils == 1:
        issues = [suivi(t) for t in a_traiter]
    else:
        with ThreadPoolExecutor(max_workers=fils, thread_name_prefix=f"ppt_{commune}") as pool:
            issues = list(pool.map(suivi, a_traiter))           # ordre des ID conservé
    for traite, echecs, manquantes in issues:                   # assemblage sur un seul fil
        res.echecs.update(echecs)
        res.manquantes |= manquantes
        if traite is not None:
            (res.modifies if traite.nb_remplacements else res.inchanges).append(traite)
    res.duree = time.perf_counter() - depart
    return res


def mettre_a_jour_ppts(
    groupes: Mapping[str, Sequence[str]],
    regles: ReglesPpt,
    source: SourceAudit,
    colonnes: ColonnesAudit,
    type_ids: str = PAR_ID_IMM,
    ligne_entete: int = 1,
    simuler: bool = False,
    paralleles: int = 4,
    on_progression: Callable[[int, int, str], None] | None = None,
    on_etape: Callable[[str, str], None] | None = None,
    on_resultat: Callable[[ResultatPpt], None] | None = None,
    doit_arreter: Callable[[], bool] | None = None,
    aujourd_hui: date | None = None,
    acces_ppts=None,
    paralleles_ppt: int | None = None,
) -> BilanPpt:
    """Met à jour les PPT des ID de ``groupes`` (``{commune: [ID imm ou ID erreur]}``).

    Le fichier audit de chaque commune est relu (après la mise à jour de l'Excel) : ID
    erreur des ID imm, valeurs des colonnes pour les variables des règles.

    ``paralleles`` communes à la fois, et dans chacune ``paralleles_ppt`` PPT à la fois
    (par défaut 8 en local, 4 par l'API) : une seule commune de 1 000 PPT n'est plus
    traitée PPT après PPT. L'avancement (``on_progression``) se compte en ID saisis.
    """
    depart = time.perf_counter()
    jour = (aujourd_hui or date.today()).strftime("%d/%m/%Y")
    acces = acces_ppts if acces_ppts is not None else _acces_ppts(source)
    if paralleles_ppt is None:
        paralleles_ppt = PARALLELES_PPT_API if isinstance(acces, _PptsApi) else PARALLELES_PPT_LOCAL
    total = sum(len(v) for v in groupes.values())
    fait = [0]
    verrou = threading.Lock()

    def avancer(commune: str, n: int) -> None:
        with verrou:
            fait[0] += n
            courant = fait[0]
        if on_progression is not None and n:
            on_progression(min(courant, total), total, commune)

    lectures = {l.commune: l for l in lire_communes(
        groupes, source, colonnes, type_ids, ligne_entete, paralleles=paralleles, doit_arreter=doit_arreter)}
    communes = list(groupes)

    def une(commune: str) -> ResultatPpt | None:
        if doit_arreter and doit_arreter():
            return None
        res = traiter_commune(commune, groupes[commune], lectures[commune], regles, acces,
                              simuler=simuler, jour=jour, on_etape=on_etape, paralleles=paralleles_ppt,
                              on_ppt=lambda n: avancer(commune, n), doit_arreter=doit_arreter)
        if on_resultat is not None:
            on_resultat(res)
        return res

    with ThreadPoolExecutor(max_workers=max(1, min(paralleles, len(communes) or 1))) as pool:
        resultats = [r for r in pool.map(une, communes) if r is not None]
    return BilanPpt(resultats=resultats, simulation=simuler, duree=time.perf_counter() - depart)
