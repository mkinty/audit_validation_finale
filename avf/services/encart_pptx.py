"""Encart d'informations ajouté à la première diapositive d'un PPT (export des PPT).

L'encart est une zone de texte qui reprend des valeurs du fichier audit (« Remarque : … »)
et porte des liens cliquables (« lien sharepoint ppt »…). Il est placé dans l'espace libre
de la diapositive : sous les textes de la colonne de gauche et au-dessus de l'image (modèle
des PPT d'analyse) ou, faute de place, sous l'image. La taille du texte est choisie pour que
tout tienne (de 9 à 6 points).

Rien n'est réécrit : :func:`parties_encart` rend la diapositive et ses relations modifiées,
remplacées au passage lors de la concaténation (``FusionPptx.ajouter(..., modifier=...)``).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from html import escape
import math
import re

from .fusion_pptx import _chemin_rels

NOM_FORME = "Infos audit (export AVF)"
_POSITION = re.compile(r'<a:off x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*/>')
_TAILLE = re.compile(r'<p:sldSz\b[^>]*?\bcx="(\d+)"[^>]*?\bcy="(\d+)"')
_ID_FORME = re.compile(r'<p:cNvPr\b[^>]*?\bid="(\d+)"')
_REL_ID = re.compile(r'\bId="([^"]+)"')
_TAILLE_DEFAUT = (9144000, 5143500)               # 16:9 (modèle des PPT d'analyse)
_EMU_PT = 12700
_COULEUR_LIEN = "0563C1"
_TAILLES_PT = (9, 8, 7.5, 7, 6.5, 6)
_HYPERLIEN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"


@dataclass
class Encart:
    lignes: list[tuple[str, str]] = field(default_factory=list)     # (libellé, valeur)
    liens: list[tuple[str, str]] = field(default_factory=list)      # (texte affiché, adresse)

    @property
    def vide(self) -> bool:
        return not self.lignes and not any(url for _t, url in self.liens)


@dataclass
class _Rect:
    x: int
    y: int
    cx: int
    cy: int

    @property
    def bas(self) -> int:
        return self.y + self.cy

    @property
    def droite(self) -> int:
        return self.x + self.cx


def _rectangles(xml: str) -> list[_Rect]:
    return [_Rect(*map(int, m.groups())) for m in _POSITION.finditer(xml) if int(m.group(3)) and int(m.group(4))]


def zones_libres(xml: str, largeur: int, hauteur: int) -> list[_Rect]:
    """Zones où poser l'encart, par préférence : colonne de gauche entre les textes et l'image,
    puis sous l'image (sur toute la largeur, avant le pied de page)."""
    formes = _rectangles(xml)
    marge = int(largeur * 0.045)
    ecart = int(hauteur * 0.012)
    # Image : grande forme haute (le titre, large mais bas, n'en est pas une).
    grandes = [f for f in formes if f.cx * f.cy > 0.1 * largeur * hauteur and f.cy > 0.2 * hauteur]
    image = min(grandes, key=lambda f: f.y, default=None)
    haut_image = image.y if image else int(hauteur * 0.78)
    dessus = [f for f in formes if f.bas <= haut_image + ecart and f is not image]
    gauche = min((f.x for f in dessus if f.x < largeur * 0.3), default=marge)
    droite = min((f.x for f in dessus if f.x >= largeur * 0.3 and f.cx < largeur * 0.8), default=largeur // 2) - ecart
    haut = max((f.bas for f in dessus if f.x < droite and f.droite > gauche and f.cx < largeur * 0.8),
               default=int(hauteur * 0.25)) + ecart
    zones = [_Rect(gauche, haut, max(droite - gauche, largeur // 4), max(haut_image - ecart - haut, 0))]
    if image is not None:
        bas = max((f.bas for f in formes if f.y >= image.y and f.x < image.droite), default=image.bas)
        zones.append(_Rect(gauche, bas + ecart, largeur - 2 * gauche, max(int(hauteur * 0.885) - bas - ecart, 0)))
    return zones


def choisir_zone(zones: list[_Rect], textes: list[str]) -> tuple[_Rect, float]:
    """Première zone où les textes tiennent (taille la plus grande possible), sinon celle qui
    déborde le moins, en 6 points."""
    for zone in zones:
        taille = taille_texte(textes, zone)
        if _tient(textes, taille, zone):
            return zone, taille
    minimum = _TAILLES_PT[-1]
    return min(zones, key=lambda z: _hauteur(textes, minimum, z) - z.cy), minimum


def _hauteur(textes: list[str], taille: float, zone: _Rect) -> float:
    return _lignes_affichees(textes, taille, zone.cx - 2 * 36000) * taille * 1.2 * _EMU_PT + 2 * 18000


def _tient(textes: list[str], taille: float, zone: _Rect) -> bool:
    return _hauteur(textes, taille, zone) <= zone.cy


def _lignes_affichees(textes: list[str], taille_pt: float, largeur: int) -> int:
    par_ligne = max(10, int(largeur / _EMU_PT / (taille_pt * 0.5)))     # ~0,5 em par caractère
    return sum(max(1, math.ceil(len(t) / par_ligne)) for t in textes)


def taille_texte(textes: list[str], zone: _Rect) -> float:
    """Plus grande taille (points) qui fait tenir les textes dans la zone (6 au minimum)."""
    return next((taille for taille in _TAILLES_PT if _tient(textes, taille, zone)), _TAILLES_PT[-1])


def _run(texte: str, taille: int, gras: bool = False, lien: str | None = None) -> str:
    attributs = f' lang="fr-FR" sz="{taille}"' + (' b="1"' if gras else "") + (' u="sng"' if lien else "")
    interieur = (f'<a:solidFill><a:srgbClr val="{_COULEUR_LIEN}"/></a:solidFill><a:hlinkClick r:id="{lien}"/>'
                 if lien else "")
    return f"<a:r><a:rPr{attributs} dirty=\"0\">{interieur}</a:rPr><a:t>{escape(texte, quote=False)}</a:t></a:r>"


def forme_encart(encart: Encart, zone: _Rect, ident: int, rids: list[str | None], taille_pt: float) -> str:
    taille = int(round(taille_pt * 100))
    paragraphes = [f"<a:p>{_run(f'{libelle}: ', taille, gras=True)}{_run(valeur, taille) if valeur else ''}</a:p>"
                   for libelle, valeur in encart.lignes]
    liens = [_run(texte, taille, lien=rid) for (texte, _url), rid in zip(encart.liens, rids) if rid]
    if liens:
        paragraphes.append("<a:p>" + _run("   |   ", taille).join(liens) + "</a:p>")
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{ident}" name="{NOM_FORME}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{zone.x}" y="{zone.y}"/><a:ext cx="{zone.cx}" cy="{zone.cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000" rtlCol="0">'
            f'<a:noAutofit/></a:bodyPr><a:lstStyle/>{"".join(paragraphes)}</p:txBody></p:sp>')


def parties_encart(paquet, encart: Encart) -> dict[str, bytes]:
    """``{partie: contenu}`` : première diapositive avec l'encart, et ses relations (liens)."""
    diapos = paquet.diapos()
    if not diapos or encart.vide:
        return {}
    diapo = diapos[0]
    xml = paquet.lire(diapo).decode("utf-8")
    if NOM_FORME in xml or "</p:spTree>" not in xml:
        return {}
    taille = _TAILLE.search((paquet.lire(paquet.presentation) or b"").decode("utf-8", "replace"))
    largeur, hauteur = (int(taille.group(1)), int(taille.group(2))) if taille else _TAILLE_DEFAUT
    # Liens : relations externes ajoutées à la diapositive.
    chemin_rels = _chemin_rels(diapo)
    rels = (paquet.lire(chemin_rels) or b"").decode("utf-8") or (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
        'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
    pris = set(_REL_ID.findall(rels))
    rids: list[str | None] = []
    ajouts = []
    for n, (_texte, url) in enumerate(encart.liens, 1):
        if not url:
            rids.append(None)
            continue
        rid = f"rIdAvf{n}"
        while rid in pris:
            rid += "x"
        pris.add(rid)
        rids.append(rid)
        ajouts.append(f'<Relationship Id="{rid}" Type="{_HYPERLIEN}" Target="{escape(url)}" TargetMode="External"/>')
    rels = rels.replace("</Relationships>", "".join(ajouts) + "</Relationships>", 1)
    textes = [f"{l}: {v}" for l, v in encart.lignes] + ["   |   ".join(t for (t, u) in encart.liens if u)]
    zone, taille_pt = choisir_zone(zones_libres(xml, largeur, hauteur), textes)
    ident = max((int(i) for i in _ID_FORME.findall(xml)), default=1) + 1
    forme = forme_encart(encart, zone, ident, rids, taille_pt)
    if 'xmlns:r="' not in xml[:xml.find(">", xml.find("<p:sld")) + 1]:
        xml = xml.replace("<p:sld ", '<p:sld xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
                                     'relationships" ', 1)
    position = xml.rfind("</p:spTree>")
    xml = xml[:position] + forme + xml[position:]
    return {diapo: xml.encode("utf-8"), chemin_rels: rels.encode("utf-8")}
