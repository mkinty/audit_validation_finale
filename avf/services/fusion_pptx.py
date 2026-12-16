"""Concaténation de présentations PowerPoint (.pptx) en une seule, sans PowerPoint.

Le premier PPT sert de **base** : son modèle (masques, dispositions, thèmes) est gardé tel
quel. Les diapositives des PPT suivants y sont ajoutées, avec leurs images, graphiques,
notes et liens :

- une diapositive dont la disposition (et son masque) existe déjà, à l'identique, dans le
  résultat réutilise celle-ci : des centaines de PPT d'un même modèle ne dupliquent pas
  les 60 dispositions et 9 masques du modèle (le résultat reste léger) ;
- sinon le masque de la diapositive est importé avec ses dispositions et son thème : la
  diapositive garde exactement son aspect ;
- une image identique (même contenu) n'est stockée qu'une fois.

Une **section** par PPT ajouté (son libellé, l'ID erreur) facilite la navigation dans
PowerPoint. Les commentaires des diapositives ajoutées ne sont pas repris (ils dépendent
des auteurs du fichier d'origine).

Usage ::

    fusion = FusionPptx()
    fusion.ajouter(contenu1, "73150_88")
    fusion.ajouter(contenu2, "73150_89")
    fusion.enregistrer("cas_analyse_73.pptx")
"""

from __future__ import annotations

from dataclasses import dataclass
from hashlib import md5
from html import escape, unescape
import io
import os
import posixpath
import re
import uuid
import zipfile

_REL = re.compile(r"<Relationship\b([^>]*?)/?>", re.S)
_ATTR = re.compile(r'([\w:]+)\s*=\s*"([^"]*)"')
_DEFAULT = re.compile(r'<Default\b[^>]*?Extension="([^"]+)"[^>]*?ContentType="([^"]+)"[^>]*/>', re.I)
_OVERRIDE = re.compile(r'<Override\b[^>]*?PartName="([^"]+)"[^>]*?ContentType="([^"]+)"[^>]*/>', re.I)
_SLD_ID = re.compile(r'<p:sldId\b[^>]*?\bid="(\d+)"[^>]*?\br:id="([^"]+)"[^>]*/>')
_MASTER_ID = re.compile(r'<p:sldMasterId\b[^>]*?\bid="(\d+)"')
_LAYOUT_ID = re.compile(r'(<p:sldLayoutId\b[^>]*?\bid=")(\d+)(")')
_LISTE_LAYOUTS = re.compile(r"<p:sldLayoutIdLst>.*?</p:sldLayoutIdLst>", re.S)
_EXT = re.compile(r"<p:ext\b[^>]*>.*?</p:ext>", re.S)
_SECTIONS = re.compile(r'<p:ext\b[^>]*uri="\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}"[^>]*>.*?</p:ext>', re.S)
_FIN_EXTLST = re.compile(r"</p:extLst>\s*</p:presentation>\s*$")
_URI_SECTIONS = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_TYPE_DOC = "/officeDocument"
_PREMIER_ID_MASQUE = 2147483648           # ids des masques et dispositions : ≥ 2^31 (norme)
_PREMIER_ID_DIAPO = 256
# Relations non reprises pour une diapositive ajoutée (auteurs propres au fichier d'origine).
_IGNOREES = ("/comments", "/modernComment", "/commentAuthors", "/authors")
_SANS_COMPRESSION = {".png", ".jpg", ".jpeg", ".gif", ".wdp", ".jxr", ".mp4", ".m4v", ".mp3", ".wav",
                     ".wmv", ".avi", ".zip", ".emf.gz"}


class PptIllisible(ValueError):
    """Le contenu n'est pas une présentation PowerPoint (.pptx) exploitable."""


@dataclass
class _Relation:
    id: str
    type: str
    cible: str
    externe: bool = False

    def suffixe(self) -> str:
        return self.type[self.type.rfind("/"):]


def _relations(xml: bytes | None) -> list[_Relation]:
    if not xml:
        return []
    relations = []
    for m in _REL.finditer(xml.decode("utf-8", "replace")):
        a = dict(_ATTR.findall(m.group(1)))
        relations.append(_Relation(a.get("Id", ""), a.get("Type", ""), unescape(a.get("Target", "")),
                                   a.get("TargetMode", "").lower() == "external"))
    return relations


def _xml_relations(relations: list[_Relation]) -> bytes:
    lignes = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for r in relations:
        mode = ' TargetMode="External"' if r.externe else ""
        lignes.append(f'<Relationship Id="{escape(r.id)}" Type="{escape(r.type)}" '
                      f'Target="{escape(r.cible)}"{mode}/>')
    lignes.append("</Relationships>")
    return "".join(lignes).encode("utf-8")


def _chemin_rels(partie: str) -> str:
    dossier, nom = posixpath.split(partie)
    return posixpath.join(dossier, "_rels", nom + ".rels")


def _resoudre(partie: str, cible: str) -> str:
    if cible.startswith("/"):
        return cible.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(partie), cible))


def _relatif(partie: str, cible: str) -> str:
    return posixpath.relpath(cible, posixpath.dirname(partie) or ".")


def _extension(partie: str) -> str:
    return posixpath.splitext(partie)[1].lower()


class _Paquet:
    """Lecture d'un .pptx source (parties lues à la demande)."""

    def __init__(self, contenu: bytes):
        self.remplacements: dict[str, bytes] = {}
        try:
            self.zip = zipfile.ZipFile(io.BytesIO(contenu))
            self.noms = set(self.zip.namelist())
            types = self.zip.read("[Content_Types].xml").decode("utf-8", "replace")
        except (zipfile.BadZipFile, KeyError) as exc:
            raise PptIllisible(f"pas une présentation .pptx lisible ({exc})") from None
        self.defauts = {e.lower(): t for e, t in _DEFAULT.findall(types)}
        self.surcharges = {n.lstrip("/"): t for n, t in _OVERRIDE.findall(types)}
        principal = next((r.cible for r in _relations(self.lire("_rels/.rels")) if r.type.endswith(_TYPE_DOC)), "")
        self.presentation = _resoudre("", principal) if principal else "ppt/presentation.xml"
        if self.presentation not in self.noms:
            raise PptIllisible("présentation principale absente du fichier")

    def remplacer(self, parties: dict[str, bytes]) -> None:
        """Parties modifiées (ou ajoutées) avant la copie, sans réécrire le .pptx."""
        self.remplacements.update(parties)
        self.noms |= set(parties)

    def lire(self, partie: str) -> bytes | None:
        if partie in self.remplacements:
            return self.remplacements[partie]
        return self.zip.read(partie) if partie in self.noms else None

    def relations(self, partie: str) -> list[_Relation]:
        return _relations(self.lire(_chemin_rels(partie)))

    def type_contenu(self, partie: str) -> str | None:
        return self.surcharges.get(partie) or self.defauts.get(_extension(partie).lstrip("."))

    def diapos(self) -> list[str]:
        """Diapositives dans l'ordre de la présentation."""
        xml = (self.lire(self.presentation) or b"").decode("utf-8", "replace")
        cibles = {r.id: _resoudre(self.presentation, r.cible) for r in self.relations(self.presentation)}
        return [cibles[rid] for _id, rid in _SLD_ID.findall(xml) if cibles.get(rid) in self.noms]


def _cle_disposition(paquet, disposition: str) -> tuple[str, str] | None:
    """Empreinte d'une disposition et de son masque (sans la liste d'id des dispositions)."""
    contenu = paquet.lire(disposition)
    masque = next((_resoudre(disposition, r.cible) for r in paquet.relations(disposition)
                   if r.suffixe() == "/slideMaster"), None)
    xml_masque = paquet.lire(masque) if masque else None
    if contenu is None or xml_masque is None:
        return None
    sans_ids = _LISTE_LAYOUTS.sub("", xml_masque.decode("utf-8", "replace")).encode("utf-8")
    return md5(contenu).hexdigest(), md5(sans_ids).hexdigest()


class FusionPptx:
    """Présentation résultat, construite PPT après PPT (un seul PPT source en mémoire à la fois)."""

    def __init__(self):
        self.parties: dict[str, bytes] = {}
        self.defauts: dict[str, str] = {}
        self.surcharges: dict[str, str] = {}
        self.presentation = ""
        self._xml_pres = ""
        self._rels_pres: list[_Relation] = []
        self._sections: list[tuple[str, list[str]]] = []      # (libellé, ids des diapositives)
        self._dispositions: dict[tuple[str, str], str] = {}    # empreinte → disposition du résultat
        self._medias: dict[tuple[str, str], str] = {}          # (empreinte, extension) → partie
        self._compteurs: dict[tuple[str, str, str], int] = {}
        self._masque_notes: str | None = None
        self.nb_ppt = 0

    # ── Lecture du résultat ───────────────────────────────────────
    @property
    def nb_diapos(self) -> int:
        return len(_SLD_ID.findall(self._xml_pres))

    def ajouter(self, contenu: bytes, libelle: str = "", modifier=None) -> int:
        """Ajoute toutes les diapositives de ``contenu`` (un .pptx) ; retourne leur nombre.

        ``modifier(paquet) → {partie: contenu}`` (facultatif) remplace des parties du PPT au
        passage (encart ajouté à une diapositive…) : le PPT d'origine n'est pas réécrit.
        """
        paquet = _Paquet(contenu)
        if modifier is not None:
            paquet.remplacer(modifier(paquet) or {})
        if not self.parties:
            nb = self._initialiser(paquet, contenu)
        else:
            nb = _Import(self, paquet).importer()
        self._sections[-1] = (libelle or f"PPT {len(self._sections)}", self._sections[-1][1])
        self.nb_ppt += 1
        return nb

    def contenu(self) -> bytes:
        if not self.parties:
            raise ValueError("aucune présentation ajoutée")
        parties = dict(self.parties)
        parties[self.presentation] = self._presentation_finale().encode("utf-8")
        parties[_chemin_rels(self.presentation)] = _xml_relations(self._rels_pres)
        parties["[Content_Types].xml"] = self._xml_types()
        tampon = io.BytesIO()
        with zipfile.ZipFile(tampon, "w", zipfile.ZIP_DEFLATED) as z:
            for nom in ["[Content_Types].xml"] + [n for n in parties if n != "[Content_Types].xml"]:
                mode = zipfile.ZIP_STORED if _extension(nom) in _SANS_COMPRESSION else zipfile.ZIP_DEFLATED
                z.writestr(zipfile.ZipInfo(nom, (1980, 1, 1, 0, 0, 0)), parties[nom], compress_type=mode)
        return tampon.getvalue()

    def enregistrer(self, chemin: str) -> str:
        """Écrit le résultat (fichier temporaire remplacé d'un coup)."""
        donnees = self.contenu()
        temporaire = chemin + ".avf.tmp"
        try:
            with open(temporaire, "wb") as f:
                f.write(donnees)
            os.replace(temporaire, chemin)
        finally:
            if os.path.exists(temporaire):
                os.remove(temporaire)
        return chemin

    # ── Base ──────────────────────────────────────────────────────
    def _initialiser(self, paquet: _Paquet, contenu: bytes) -> int:
        self.parties = {n: paquet.lire(n) for n in paquet.noms
                        if n != "[Content_Types].xml" and not n.endswith("/")}
        self.defauts = dict(paquet.defauts)
        self.surcharges = dict(paquet.surcharges)
        self.presentation = paquet.presentation
        self._xml_pres = self.parties.pop(self.presentation).decode("utf-8")
        self._rels_pres = paquet.relations(self.presentation)
        self.parties.pop(_chemin_rels(self.presentation), None)
        self._xml_pres = _SECTIONS.sub("", self._xml_pres)          # sections refaites, une par PPT
        for r in self._rels_pres:
            if r.suffixe() == "/notesMaster" and not r.externe:
                self._masque_notes = _resoudre(self.presentation, r.cible)
        # Dispositions et images déjà présentes : réutilisées par les PPT suivants.
        for nom in list(self.parties):
            if nom.startswith("ppt/slideLayouts/") and nom.endswith(".xml"):
                cle = _cle_disposition(self, nom)
                if cle:
                    self._dispositions.setdefault(cle, nom)
            elif "/_rels/" not in nom and _extension(nom) not in (".xml", ".rels") and nom.startswith("ppt/media/"):
                self._medias.setdefault((md5(self.parties[nom]).hexdigest(), _extension(nom)), nom)
        ids = [i for i, _rid in _SLD_ID.findall(self._xml_pres)]
        self._sections.append(("", ids))
        return len(ids)

    # Interface « paquet » de la base, pour _cle_disposition.
    def lire(self, partie: str) -> bytes | None:
        return self.parties.get(partie)

    def relations(self, partie: str) -> list[_Relation]:
        return _relations(self.parties.get(_chemin_rels(partie)))

    # ── Allocation ────────────────────────────────────────────────
    def nouveau_nom(self, partie: str) -> str:
        dossier, nom = posixpath.split(partie)
        base, ext = posixpath.splitext(nom)
        prefixe = base.rstrip("0123456789") or base
        cle = (dossier, prefixe, ext)
        if cle not in self._compteurs:
            motif = re.compile(rf"^{re.escape(prefixe)}(\d+){re.escape(ext)}$")
            numeros = [int(m.group(1)) for n in self.parties if posixpath.dirname(n) == dossier
                       for m in [motif.match(posixpath.basename(n))] if m]
            self._compteurs[cle] = max(numeros, default=0)
        while True:
            self._compteurs[cle] += 1
            candidat = posixpath.join(dossier, f"{prefixe}{self._compteurs[cle]}{ext}")
            if candidat not in self.parties:
                self.parties[candidat] = b""                # réservé
                return candidat

    def nouvel_id_relation(self) -> str:
        pris = self.__dict__.get("_rids")
        if pris is None:                                      # tenu à jour : pas de recherche par ajout
            pris = self._rids = {r.id for r in self._rels_pres}
        n = self.__dict__.get("_rid_suivant", len(pris) + 1)
        while f"rId{n}" in pris:
            n += 1
        pris.add(f"rId{n}")
        self._rid_suivant = n + 1
        return f"rId{n}"

    def _ids_masques(self) -> list[int]:
        ids = [int(i) for i in _MASTER_ID.findall(self._xml_pres)]
        for nom, xml in self.parties.items():
            if nom.startswith("ppt/slideMasters/") and nom.endswith(".xml"):
                ids += [int(m.group(2)) for m in _LAYOUT_ID.finditer(xml.decode("utf-8", "replace"))]
        return ids

    # ── Présentation ──────────────────────────────────────────────
    def ajouter_diapo(self, partie: str) -> str:
        rid = self.nouvel_id_relation()
        self._rels_pres.append(_Relation(rid, "http://schemas.openxmlformats.org/officeDocument/2006/"
                                              "relationships/slide", _relatif(self.presentation, partie)))
        ids = self.__dict__.get("_ids_diapos")
        if ids is None:                                       # tenu à jour : pas de relecture par ajout
            ids = self._ids_diapos = {int(i) for i, _ in _SLD_ID.findall(self._xml_pres)}
        suivant = max(self.__dict__.get("_id_max", max(ids | {_PREMIER_ID_DIAPO - 1})) + 1, _PREMIER_ID_DIAPO)
        if suivant >= _PREMIER_ID_MASQUE:                  # plafond de la norme : premier id libre
            suivant = next(i for i in range(_PREMIER_ID_DIAPO, _PREMIER_ID_MASQUE) if i not in ids)
        else:
            self._id_max = suivant
        ids.add(suivant)
        nouvel = str(suivant)
        balise = f'<p:sldId id="{nouvel}" r:id="{rid}"/>'
        x = self._xml_pres
        if "</p:sldIdLst>" in x:
            x = x.replace("</p:sldIdLst>", balise + "</p:sldIdLst>", 1)
        elif "<p:sldIdLst/>" in x:
            x = x.replace("<p:sldIdLst/>", f"<p:sldIdLst>{balise}</p:sldIdLst>", 1)
        else:
            for apres in ("</p:handoutMasterIdLst>", "</p:notesMasterIdLst>", "</p:sldMasterIdLst>"):
                if apres in x:
                    x = x.replace(apres, f"{apres}<p:sldIdLst>{balise}</p:sldIdLst>", 1)
                    break
            else:
                raise PptIllisible("liste des diapositives introuvable dans la présentation de base")
        self._xml_pres = x
        self._sections[-1][1].append(nouvel)
        return nouvel

    def ajouter_masque(self, partie: str) -> None:
        """Déclare un masque importé (et renumérote ses dispositions)."""
        prochain = max(self._ids_masques() + [_PREMIER_ID_MASQUE - 1]) + 1
        xml = self.parties[partie].decode("utf-8")

        def renumeroter(m):
            nonlocal prochain
            prochain += 1
            return f"{m.group(1)}{prochain}{m.group(3)}"
        self.parties[partie] = _LAYOUT_ID.sub(renumeroter, xml).encode("utf-8")
        prochain += 1
        rid = self.nouvel_id_relation()
        self._rels_pres.append(_Relation(rid, "http://schemas.openxmlformats.org/officeDocument/2006/"
                                              "relationships/slideMaster", _relatif(self.presentation, partie)))
        balise = f'<p:sldMasterId id="{prochain}" r:id="{rid}"/>'
        if "</p:sldMasterIdLst>" not in self._xml_pres:
            raise PptIllisible("liste des masques introuvable dans la présentation de base")
        self._xml_pres = self._xml_pres.replace("</p:sldMasterIdLst>", balise + "</p:sldMasterIdLst>", 1)
        for r in self.relations(partie):
            if r.suffixe() == "/slideLayout":
                nom = _resoudre(partie, r.cible)
                cle = _cle_disposition(self, nom)
                if cle:
                    self._dispositions.setdefault(cle, nom)

    def _presentation_finale(self) -> str:
        sections = [(libelle, ids) for libelle, ids in self._sections if ids]
        if not sections:
            return self._xml_pres
        corps = "".join(
            f'<p14:section name="{escape(libelle or "PPT")}" id="{{{str(uuid.uuid4()).upper()}}}">'
            f'<p14:sldIdLst>{"".join(f"<p14:sldId id={chr(34)}{i}{chr(34)}/>" for i in ids)}</p14:sldIdLst>'
            "</p14:section>" for libelle, ids in sections)
        ext = (f'<p:ext uri="{_URI_SECTIONS}"><p14:sectionLst xmlns:p14="{_NS_P14}">{corps}'
               "</p14:sectionLst></p:ext>")
        x = self._xml_pres
        fin = _FIN_EXTLST.search(x)                     # extensions de la présentation (dernier enfant)
        if fin:
            debut = x.rfind("<p:extLst>", 0, fin.start())
            position = debut + len("<p:extLst>") if debut >= 0 else fin.start()
            return x[:position] + ext + x[position:]
        fin = x.rindex("</p:presentation>")
        return x[:fin] + f"<p:extLst>{ext}</p:extLst>" + x[fin:]

    def _xml_types(self) -> bytes:
        utiles = {n for n in self.parties}
        morceaux = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">']
        morceaux += [f'<Default Extension="{escape(e)}" ContentType="{escape(t)}"/>' for e, t in self.defauts.items()]
        surcharges = dict(self.surcharges)
        morceaux += [f'<Override PartName="/{escape(n)}" ContentType="{escape(t)}"/>'
                     for n, t in surcharges.items() if n in utiles or n == self.presentation]
        morceaux.append("</Types>")
        return "".join(morceaux).encode("utf-8")


class _Import:
    """Copie des diapositives d'un PPT source dans le résultat."""

    def __init__(self, fusion: FusionPptx, paquet: _Paquet):
        self.f = fusion
        self.p = paquet
        self.copies: dict[str, str] = {}          # partie source → partie du résultat

    def importer(self) -> int:
        self.f._sections.append(("", []))
        diapos = self.p.diapos()
        noms = {d: self.f.nouveau_nom("ppt/slides/slide1.xml") for d in diapos}
        self.copies.update(noms)
        for d in diapos:
            self._copier(d, noms[d], force=True)
            self.f.ajouter_diapo(noms[d])
        return len(diapos)

    def _disposition(self, disposition: str) -> str | None:
        cle = _cle_disposition(self.p, disposition)
        if cle and cle in self.f._dispositions:
            return self.f._dispositions[cle]
        masque = next((_resoudre(disposition, r.cible) for r in self.p.relations(disposition)
                       if r.suffixe() == "/slideMaster"), None)
        if masque is None or masque not in self.p.noms:
            return None
        deja = masque in self.copies
        copie = self._copier(masque)
        if not deja:
            self.f.ajouter_masque(copie)
        return self.copies.get(disposition) or self._copier(disposition)

    def _copier(self, partie: str, destination: str | None = None, force: bool = False) -> str | None:
        if partie in self.copies and not force:
            return self.copies[partie]
        donnees = self.p.lire(partie)
        if donnees is None:
            return None
        relations = self.p.relations(partie)
        ext = _extension(partie)
        if not relations and ext not in (".xml", ".rels"):
            cle = (md5(donnees).hexdigest(), ext)
            if cle in self.f._medias:                       # image déjà présente : réutilisée
                self.copies[partie] = self.f._medias[cle]
                return self.copies[partie]
            destination = destination or self.f.nouveau_nom(partie)
            self.f._medias[cle] = destination
        destination = destination or self.f.nouveau_nom(partie)
        self.copies[partie] = destination
        type_contenu = self.p.surcharges.get(partie)
        if type_contenu:
            self.f.surcharges[destination] = type_contenu
        else:
            e = ext.lstrip(".")
            if e and e not in self.f.defauts and e in self.p.defauts:
                self.f.defauts[e] = self.p.defauts[e]
        nouvelles, retirees = [], []
        for r in relations:
            if r.externe:
                nouvelles.append(r)
                continue
            cible = _resoudre(partie, r.cible)
            suffixe = r.suffixe()
            if cible not in self.p.noms:                      # cible absente de l'original : inchangée
                nouvelles.append(r)
                continue
            if suffixe in _IGNOREES:
                retirees.append(r.id)
                continue
            if suffixe == "/slideLayout" and partie.startswith("ppt/slides/"):
                copie = self._disposition(cible)
            elif suffixe == "/notesMaster":
                copie = self.f._masque_notes
            elif suffixe == "/notesSlide" and self.f._masque_notes is None:
                copie = None                                  # pas de masque des notes dans la base
            elif suffixe == "/slide":
                copie = self.copies.get(cible)                # autre diapositive du même PPT
            else:
                copie = self._copier(cible)
            if copie is None:
                retirees.append(r.id)
                continue
            nouvelles.append(_Relation(r.id, r.type, _relatif(destination, copie)))
        if retirees and ext == ".xml":
            donnees = _retirer_references(donnees, retirees)
        self.f.parties[destination] = donnees
        if relations:
            self.f.parties[_chemin_rels(destination)] = _xml_relations(nouvelles)
        return destination


def _retirer_references(xml: bytes, ids: list[str]) -> bytes:
    """Retire les extensions (``<p:ext>``) qui citent une relation non reprise (commentaires…)."""
    texte = xml.decode("utf-8")
    for rid in ids:
        texte = _EXT.sub(lambda m: "" if f'"{rid}"' in m.group(0) else m.group(0), texte)
    texte = texte.replace("<p:extLst></p:extLst>", "")
    return texte.encode("utf-8")
