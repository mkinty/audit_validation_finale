"""Règles PPT, édition des diapositives, PPT des ID, lignes Excel complètes."""

from __future__ import annotations

from datetime import date, datetime
import io
import os
import zipfile

import pytest

from avf.models.audit import PAR_ID_ERREUR, PAR_ID_IMM
from avf.models.colonnes import ColonnesAudit
from avf.models.regles_ppt import CONTIENT, LIGNE, REGEX, ChampPpt, ReglesPpt, RegleTexte, remplir
from avf.models.source import LOCAL, URL, SourceAudit
from avf.services import ppt as module_ppt
from avf.services.lignes_excel import bilan_lignes, generer_csv_lignes, lire_communes, lire_lignes
from avf.services.ppt import editer_ppt, id_erreur_du_nom, mettre_a_jour_ppts

from .conftest import ecrire_audit, imm

JOUR = date(2026, 12, 2)

_DIAPO = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>
<p:sp><p:txBody><a:p><a:r><a:rPr b="1"/><a:t>(1 - IPE OK): adresse au 5 rue A</a:t></a:r>\
<a:r><a:rPr/><a:t> (Etat IPE: DEPLOYE)</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:txBody><a:p><a:r><a:rPr/><a:t>type de probl</a:t></a:r><a:r><a:rPr i="1"/><a:t>ème: IPE pas SNA</a:t></a:r></a:p>\
<a:p><a:r><a:t>Lien &amp; vue &lt;ok&gt;</a:t></a:r></a:p><a:p/></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>"""


def faire_ppt(chemin: str | None = None, diapo: str = _DIAPO) -> bytes:
    tampon = io.BytesIO()
    with zipfile.ZipFile(tampon, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("ppt/slides/slide1.xml", diapo)
        z.writestr("ppt/slides/slide2.xml", diapo.replace("IPE OK", "IPE OK bis"))
        z.writestr("ppt/media/image1.png", b"\x89PNG binaire")
    contenu = tampon.getvalue()
    if chemin:
        os.makedirs(os.path.dirname(chemin), exist_ok=True)
        with open(chemin, "wb") as f:
            f.write(contenu)
    return contenu


def textes(contenu: bytes) -> str:
    import re
    from html import unescape
    with zipfile.ZipFile(io.BytesIO(contenu)) as z:
        xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
    return " | ".join(unescape("".join(re.findall(r"<a:t>(.*?)</a:t>", p)))
                      for p in re.findall(r"<a:p>.*?</a:p>", xml, re.S))


# ── Modèle ────────────────────────────────────────────────────────
def test_regle_contient_ligne_regex():
    r = RegleTexte("ipe ok", "IPE KO")
    assert r.appliquer("(1 - IPE OK): x") == ("(1 - IPE KO): x", 1)
    assert RegleTexte("ipe ok", "IPE KO", casse=True).appliquer("IPE OK") == ("IPE OK", 0)
    ligne = RegleTexte("type de problème", "type de problème: {Audit}", mode=LIGNE)
    assert ligne.appliquer("  Type de problème: ancien", {"audit": "OK"}) == ("  type de problème: OK", 1)
    assert ligne.appliquer("type de problème: OK", {"audit": "OK"}) == ("type de problème: OK", 0)
    regex = RegleTexte(r"Etat IPE: (\w+)", r"Etat IPE: \1 / {commune}", mode=REGEX)
    assert regex.appliquer("(Etat IPE: DEPLOYE)", {"commune": "13\\001"}) == ("(Etat IPE: DEPLOYE / 13\\001)", 1)
    assert RegleTexte("(", "x", mode=REGEX).erreur().startswith("expression régulière invalide")
    assert RegleTexte("  ", "x").erreur() == "texte à rechercher vide"


def test_variables_et_serialisation():
    manquantes = set()
    assert remplir("{date} {Date  AUDIT} {inconnue}", {"date": "02/12/2026", "date audit": "01/12/2026"},
                   manquantes) == "02/12/2026 01/12/2026 {inconnue}"
    assert manquantes == {"inconnue"}
    regles = ReglesPpt([RegleTexte("a", "b", "x", mode=LIGNE, casse=True), RegleTexte("", "c", actif=True)])
    copie = ReglesPpt.from_dict(regles.to_dict())
    assert copie.regles[0] == regles.regles[0]
    assert len(copie.actives) == 1 and copie.erreurs() == ["R2 : texte à rechercher vide"]
    vide = ReglesPpt.from_dict(None)
    assert vide.regles == [] and not vide.a_appliquer and vide.lien.valeur == "{Lien Street View}"
    champs = ReglesPpt(analyse=ChampPpt(True, "{Remarque}"), lien=ChampPpt(True, "  "))
    relu = ReglesPpt.from_dict(champs.to_dict())
    assert relu.analyse == ChampPpt(True, "{Remarque}") and relu.a_appliquer
    assert relu.erreurs() == ["Lien Street View : nouvelle valeur vide"]
    assert relu.resumes()[0] == "Analyse → « {Remarque} »"


def test_config_garde_les_regles_ppt(tmp_path):
    from avf.config import Parametres, charger, enregistrer
    p = Parametres()
    p.regles_ppt = ReglesPpt([RegleTexte("IPE OK", "IPE KO", "état")])
    p.maj_ppt = True
    enregistrer(p, str(tmp_path / "c.json"))
    relu = charger(str(tmp_path / "c.json"))
    assert relu.maj_ppt and relu.regles_ppt.regles[0].remplacer == "IPE KO"


# ── Édition d'un PPT ──────────────────────────────────────────────
def test_nom_du_ppt():
    assert id_erreur_du_nom("cas_analyse_73150_88.pptx") == "73150_88"
    assert id_erreur_du_nom("Analyse/cas_analyse_2a004_1.PPTX") == "2A004_1"
    assert id_erreur_du_nom("73150_88.pptx") == "73150_88"
    assert id_erreur_du_nom("cas_analyse_73150_88 (1).pptx") is None
    assert id_erreur_du_nom("~$cas_analyse_73150_88.pptx") is None
    assert id_erreur_du_nom("cas_analyse_73150_88.xlsx") is None


def test_editer_ppt_garde_la_mise_en_forme_et_l_echappement():
    regles = [RegleTexte("IPE OK", "IPE KO"), RegleTexte("type de problème", "type de problème: <revu> & {date}",
                                                          mode=LIGNE)]
    edition = editer_ppt(faire_ppt(), regles, {"date": "02/12/2026"})
    assert edition.comptes == {0: 2, 1: 2} and edition.nb_remplacements == 4
    texte = textes(edition.contenu)
    assert "(1 - IPE KO): adresse au 5 rue A (Etat IPE: DEPLOYE)" in texte
    assert "type de problème: <revu> & 02/12/2026" in texte
    assert "Lien & vue <ok>" in texte                           # entités intactes
    with zipfile.ZipFile(io.BytesIO(edition.contenu)) as z:
        xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
        assert z.read("ppt/media/image1.png") == b"\x89PNG binaire"
    assert '<a:rPr b="1"/><a:t>(1 - IPE KO): adresse au 5 rue A</a:t>' in xml   # même fragment, gras gardé
    assert "&lt;revu&gt; &amp;" in xml and "<a:p/>" in xml
    assert ("diapo 1", "type de problème: IPE pas SNA", "type de problème: <revu> & 02/12/2026") in edition.changements
    # Rien à changer : pas de nouveau fichier
    assert editer_ppt(edition.contenu, regles, {"date": "02/12/2026"}).contenu is None


# ── PPT des ID d'une commune ──────────────────────────────────────
@pytest.fixture
def arbo(tmp_path):
    r = str(tmp_path / "audit_SNA")
    entetes = ["ID erreur", "Adresse", "Audit", "Date audit", "Auditeur", "Validation finale", "ID imm", "Remarque"]
    ecrire_audit(os.path.join(r, "Dep13", "13001", "audit_13001.xlsx"), [
        ["13001_1", "1 rue A", "OK", datetime(2026, 3, 12), "Alice", "OK", imm("13001", 2), "rien"],
        ["13001_2", "2 rue A", "KO", None, None, None, imm("13001", 3), ""],
        ["13001_2", "2 bis rue A", None, None, None, None, imm("13001", 4), ""],
        ["13001_3", "3 rue A", None, None, None, None, imm("13001", 5), ""],
        ["13001_4", "4 rue A", None, None, None, None, imm("13001", 6), ""],
        [None, "sans ID erreur", None, None, None, None, imm("13001", 7), ""],
    ], entetes=entetes)
    analyse = os.path.join(r, "Dep13", "13001", "Analyse")
    faire_ppt(os.path.join(analyse, "cas_analyse_13001_1.pptx"))
    faire_ppt(os.path.join(analyse, "cas_analyse_13001_2.pptx"))
    faire_ppt(os.path.join(r, "Dep13", "13001", "cas_analyse_13001_3.pptx"))   # hors « Analyse »
    faire_ppt(os.path.join(analyse, "cas_analyse_13001_3.pptx"))               # doublon → ambigu
    faire_ppt(os.path.join(analyse, "cas_analyse_13001_10.pptx"))              # pas 13001_1
    return r


REGLES = ReglesPpt([
    RegleTexte("IPE OK", "IPE KO", "état"),
    RegleTexte("type de problème", "type de problème: {Audit} — {Adresse} — {id_imm} — {date} {nulle}",
               "type", mode=LIGNE),
])


def test_ppt_des_id_imm(arbo):
    source = SourceAudit(LOCAL, arbo)
    groupes = {"13001": [imm("13001", 3), imm("13001", 4), imm("13001", 5), imm("13001", 6),
                         imm("13001", 7), "ID-1300100000XX"]}
    etapes = []
    bilan = mettre_a_jour_ppts(groupes, REGLES, source, ColonnesAudit(), PAR_ID_IMM, aujourd_hui=JOUR,
                               on_etape=lambda c, m: etapes.append(m))
    r = bilan.resultats[0]
    assert [p.id_erreur for p in r.modifies] == ["13001_2"]          # deux ID imm, un seul PPT
    assert r.modifies[0].ids == [imm("13001", 3), imm("13001", 4)]
    assert r.modifies[0].fichier == os.path.join("Dep13", "13001", "Analyse", "cas_analyse_13001_2.pptx")
    assert "plusieurs PPT portent l'ID erreur 13001_3" in r.echecs[imm("13001", 5)]
    assert r.echecs[imm("13001", 6)] == "aucun PPT « *_13001_4.pptx » dans le dossier de la commune"
    assert "ligne sans ID erreur" in r.echecs[imm("13001", 7)]
    assert "absent du fichier audit" in r.echecs["ID-1300100000XX"]
    assert bilan.manquantes == ["nulle"] and bilan.nb_remplacements == 4
    assert any("cas_analyse_13001_2.pptx — 4 remplacement(s)" in e for e in etapes)
    with open(os.path.join(arbo, "Dep13", "13001", "Analyse", "cas_analyse_13001_2.pptx"), "rb") as f:
        texte = textes(f.read())
    assert f"type de problème: KO — 2 rue A — {imm('13001', 3)}, {imm('13001', 4)} — 02/12/2026 {{nulle}}" in texte
    with open(os.path.join(arbo, "Dep13", "13001", "Analyse", "cas_analyse_13001_1.pptx"), "rb") as f:
        assert "IPE OK" in textes(f.read())                           # autre ID : intact


def test_ppt_des_id_erreur_simulation_et_verrou(arbo):
    source = SourceAudit(LOCAL, arbo)
    chemin = os.path.join(arbo, "Dep13", "13001", "Analyse", "cas_analyse_13001_1.pptx")
    avant = open(chemin, "rb").read()
    bilan = mettre_a_jour_ppts({"13001": ["13001_1"]}, REGLES, source, ColonnesAudit(), PAR_ID_ERREUR,
                               simuler=True, aujourd_hui=JOUR)
    assert bilan.simulation and bilan.nb_modifies == 1 and open(chemin, "rb").read() == avant
    # PPT ouvert dans PowerPoint : laissé intact
    open(os.path.join(os.path.dirname(chemin), "~$cas_analyse_13001_1.pptx"), "w").close()
    bilan = mettre_a_jour_ppts({"13001": ["13001_1"]}, REGLES, source, ColonnesAudit(), PAR_ID_ERREUR)
    assert "PPT ouvert dans PowerPoint" in bilan.echecs["13001_1"] and open(chemin, "rb").read() == avant
    os.remove(os.path.join(os.path.dirname(chemin), "~$cas_analyse_13001_1.pptx"))
    bilan = mettre_a_jour_ppts({"13001": ["13001_1"]}, REGLES, source, ColonnesAudit(), PAR_ID_ERREUR,
                               aujourd_hui=JOUR)
    assert bilan.nb_modifies == 1 and "type de problème: OK — 1 rue A" in textes(open(chemin, "rb").read())
    # Deuxième passage : plus rien à remplacer
    bilan = mettre_a_jour_ppts({"13001": ["13001_1"]}, REGLES, source, ColonnesAudit(), PAR_ID_ERREUR,
                               aujourd_hui=JOUR)
    assert bilan.nb_modifies == 0 and bilan.nb_inchanges == 1


def test_ppt_commune_sans_fichier_ou_par_adresse(arbo, monkeypatch):
    bilan = mettre_a_jour_ppts({"13009": ["13009_1"]}, REGLES, SourceAudit(LOCAL, arbo), ColonnesAudit(),
                               PAR_ID_ERREUR)
    assert "fichier audit introuvable" in bilan.echecs["13009_1"]
    res = module_ppt.traiter_commune("13001", ["13001_1"], lire_communes(
        {"13001": ["13001_1"]}, SourceAudit(LOCAL, arbo), ColonnesAudit(), PAR_ID_ERREUR)[0], REGLES, None)
    assert "non parcourable" in res.echecs["13001_1"]
    assert module_ppt._acces_ppts(SourceAudit(URL, "", "https://x/y")) is None


class _ClientFactice:
    """Client SharePoint en mémoire : fichiers, ETag, remplacement conditionnel."""

    def __init__(self, fichiers: dict[str, bytes]):
        from avf.services import sharepoint_rest as rest
        self.rest = rest
        self.contenus = dict(fichiers)
        self.versions = {k: 1 for k in fichiers}
        self.envois = 0
        self.concurrent = False

    def fichiers(self, dossier):
        return [{"Name": k[len(dossier) + 1:]} for k in self.contenus
                if k.startswith(dossier + "/") and "/" not in k[len(dossier) + 1:]]

    def dossiers_et_fichiers(self, dossier):
        sous = {}
        for k in self.contenus:
            reste = k[len(dossier) + 1:] if k.startswith(dossier + "/") else ""
            if reste.count("/") == 1:
                nom, fichier = reste.split("/")
                sous.setdefault(nom, []).append({"Name": fichier})
        return sous

    def etat_fichier(self, chemin):
        return {"ETag": str(self.versions[chemin]), "CheckOutType": 2, "CheckedOutBy": ""}

    def telecharger_version(self, chemin, destination):
        with open(destination, "wb") as f:
            f.write(self.contenus[chemin])
        if self.concurrent:                       # quelqu'un enregistre juste après la lecture
            self.concurrent = False
            self.versions[chemin] += 1
        return str(self.versions[chemin])

    def remplacer(self, chemin, contenu, etag):
        if etag != str(self.versions[chemin]):
            raise self.rest.VersionModifiee("modifié")
        self.envois += 1
        self.contenus[chemin] = contenu
        self.versions[chemin] += 1

    def verrou_par(self, chemin):
        return ""


def test_ppt_par_l_api_sharepoint(monkeypatch):
    racine = "/sites/S/Docs/audit_SNA"
    chemin = f"{racine}/Dep13/13001/Analyse/cas_analyse_13001_1.pptx"
    client = _ClientFactice({chemin: faire_ppt(), f"{racine}/Dep13/13001/audit_13001.xlsx": b""})
    client.concurrent = True
    source = SourceAudit("api", "", "https://h.sharepoint.com/sites/S/Docs/audit_SNA")
    acces = module_ppt._PptsApi(source, client=client)
    assert acces.lister("13001") == [chemin]
    lignes = module_ppt.LignesCommune("13001", demandes=["13001_1"], par_imm=False)
    res = module_ppt.traiter_commune("13001", ["13001_1"], lignes, REGLES, acces, jour="02/12/2026")
    assert res.modifies[0].fichier == "Dep13/13001/Analyse/cas_analyse_13001_1.pptx"
    assert client.envois == 1 and "IPE KO" in textes(client.contenus[chemin])   # relu après le conflit


# ── Lignes Excel complètes ────────────────────────────────────────
def test_lignes_completes_et_csv(arbo):
    source = SourceAudit(LOCAL, arbo)
    entetes, lignes = lire_lignes(os.path.join(arbo, "Dep13", "13001", "audit_13001.xlsx"),
                                  ["13001_2"], ColonnesAudit(), par_imm=False)
    assert entetes[-1] == "Remarque" and [l.ligne for l in lignes] == [3, 4]
    assert lignes[0].valeurs["Adresse"] == "2 rue A" and lignes[0].id_imm == imm("13001", 3)
    resultats = lire_communes({"13001": [imm("13001", 2), "ID-1300100000XX"], "13009": [imm("13009", 2)]},
                              source, ColonnesAudit(), PAR_ID_IMM)
    assert bilan_lignes(resultats) == (1, 2, 1)
    csv = generer_csv_lignes(resultats).splitlines()
    assert csv[0].startswith("Commune;Fichier audit;Ligne Excel;ID saisi;Statut;ID erreur;Adresse;Audit")
    assert any(l.startswith("13001;") and f";2;{imm('13001', 2)};trouvé;13001_1;1 rue A;OK;12/03/2026;Alice"
               in l for l in csv)
    assert any("ID-1300100000XX;absent du fichier audit" in l for l in csv)
    assert any(l.startswith("13009;;;") and "fichier audit introuvable" in l for l in csv)


# ── Champs « Analyse » et « Lien Street View » (comme bp_app) ─────
_NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def _forme(nom: str, paras: str) -> str:
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="1" name="{nom}"/></p:nvSpPr>'
            f"<p:txBody><a:bodyPr/>{paras}</p:txBody></p:sp>")


def _para(*runs: str) -> str:
    return "<a:p>" + "".join(f'<a:r><a:rPr lang="fr-FR"/><a:t>{t}</a:t></a:r>' for t in runs) + "</a:p>"


_LIEN_HYPERTEXTE = ('<a:p><a:r><a:rPr lang="fr-FR" b="1"/><a:t>Lien Street View : </a:t></a:r>'
                    '<a:r><a:rPr lang="fr-FR"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Voir</a:t></a:r></a:p>')


def _diapo(*formes_: str) -> str:
    return (f'<?xml version="1.0" encoding="UTF-8"?><p:sld {_NS}><p:cSld><p:spTree>'
            f'{"".join(formes_)}</p:spTree></p:cSld></p:sld>')


DIAPO_BP = _diapo(_forme("Titre", _para("(1 - IPE OK): adresse au 5 rue A")),
                  _forme("Analyses", _para("Analyses:")),
                  _forme("Rectangle 8", _para("Analyse")),
                  _forme("Lien", _LIEN_HYPERTEXTE))
DIAPO_IA = _diapo(_forme("Titre", _para("(1 - IPE OK): adresse au 5 rue A")),
                  _forme("Analyses", _para("Analyses:")),
                  _forme("Zone 5", '<a:p><a:endParaRPr lang="fr-FR" sz="1400"/></a:p>'),
                  _forme("Lien", _para("Lien Street View : https://ancien")),
                  _forme("Rectangle 8", '<a:p><a:endParaRPr lang="fr-FR"/></a:p>'))
ORPHELINE = _diapo(_forme("Analyses", _para("Analyses:")), _forme("Rectangle 8", _para("{{JUSTIFICATION}}")),
                   _forme("Lien", _para("Lien Street View : {{LIEN}}")))
RELS_LIEN = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId2" Type="http://x/hyperlink" Target="https://ancien" TargetMode="External"/>'
             '</Relationships>')


def faire_ppt_champs(chemin: str | None = None, diapo: str = DIAPO_BP) -> bytes:
    """PPT avec presentation.xml : diapo 1 (titre), diapo 2 (analyse) ; diapo 3 orpheline (template)."""
    tampon = io.BytesIO()
    with zipfile.ZipFile(tampon, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("ppt/presentation.xml", f'<p:presentation {_NS}><p:sldIdLst><p:sldId id="256" r:id="rId7"/>'
                                           '<p:sldId id="257" r:id="rId8"/></p:sldIdLst></p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels",
                   '<Relationships><Relationship Id="rId7" Target="slides/slide1.xml"/>'
                   '<Relationship Id="rId8" Target="slides/slide2.xml"/></Relationships>')
        z.writestr("ppt/slides/slide1.xml", _diapo(_forme("Titre", _para("Cas 13001"))))
        z.writestr("ppt/slides/slide2.xml", diapo)
        z.writestr("ppt/slides/_rels/slide2.xml.rels", RELS_LIEN)
        z.writestr("ppt/slides/slide3.xml", ORPHELINE)
    contenu = tampon.getvalue()
    if chemin:
        os.makedirs(os.path.dirname(chemin), exist_ok=True)
        with open(chemin, "wb") as f:
            f.write(contenu)
    return contenu


def formes(contenu: bytes, nom: str = "ppt/slides/slide2.xml") -> dict[str, list[str]]:
    """Nom de forme → textes de ses paragraphes."""
    import re
    from html import unescape
    with zipfile.ZipFile(io.BytesIO(contenu)) as z:
        xml = z.read(nom).decode("utf-8")
    return {re.search(r'name="([^"]+)"', f).group(1):
            [unescape("".join(re.findall(r"<a:t>(.*?)</a:t>", p))) for p in re.findall(r"<a:p>.*?</a:p>", f, re.S)]
            for f in re.findall(r"<p:sp>.*?</p:sp>", xml, re.S)}


def test_champs_template_bp_vierge_avec_lien_hypertexte():
    contenu = faire_ppt_champs()
    edition = editer_ppt(contenu, analyse="IPE à déplacer\nvoir photo & plan", lien="https://maps.google/?q=1&x=2")
    assert edition.champs == {"Analyse": "modifié", "Lien Street View": "modifié"} and edition.nb_remplacements == 2
    f = formes(edition.contenu)
    assert f["Rectangle 8"] == ["IPE à déplacer", "voir photo & plan"]             # une ligne par paragraphe
    assert f["Lien"] == ["Lien Street View : https://maps.google/?q=1&x=2"]
    assert f["Titre"] == ["(1 - IPE OK): adresse au 5 rue A"] and f["Analyses"] == ["Analyses:"]
    with zipfile.ZipFile(io.BytesIO(edition.contenu)) as z:
        xml = z.read("ppt/slides/slide2.xml").decode("utf-8")
        rels = z.read("ppt/slides/_rels/slide2.xml.rels").decode("utf-8")
        assert z.read("ppt/slides/slide3.xml").decode("utf-8") == ORPHELINE     # diapo orpheline intacte
    assert 'Target="https://maps.google/?q=1&amp;x=2"' in rels                  # cible du lien hypertexte
    assert ('<a:rPr lang="fr-FR"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>https://maps.google/?q=1&amp;x=2</a:t>'
            in xml)
    assert '<a:rPr lang="fr-FR" b="1"/><a:t>Lien Street View : </a:t>' in xml   # libellé : gras gardé
    # Deuxième passage : déjà à jour, aucun nouveau fichier
    encore = editer_ppt(edition.contenu, analyse="IPE à déplacer\nvoir photo & plan",
                        lien="https://maps.google/?q=1&x=2")
    assert encore.contenu is None and set(encore.champs.values()) == {"déjà à jour"}
    # Analyse déjà écrite : remplacée (zone retrouvée sans le mot « Analyse »), lien non demandé : intact
    autre = editer_ppt(edition.contenu, analyse="Nouvelle analyse")
    assert formes(autre.contenu)["Rectangle 8"] == ["Nouvelle analyse"] and "Lien Street View" not in autre.champs
    assert ("diapo 2", "IPE à déplacer ⏎ voir photo & plan", "Nouvelle analyse") in autre.changements


def test_champs_template_ia_zone_vide_et_lien_texte():
    edition = editer_ppt(faire_ppt_champs(diapo=DIAPO_IA), analyse="RAS", lien="https://neuf")
    f = formes(edition.contenu)
    assert f["Zone 5"] == ["RAS"] and f["Rectangle 8"] == [""]                    # zone juste avant le lien
    assert f["Lien"] == ["Lien Street View : https://neuf"]
    with zipfile.ZipFile(io.BytesIO(edition.contenu)) as z:
        assert '<a:r><a:rPr lang="fr-FR" sz="1400"/><a:t>RAS</a:t></a:r>' in z.read("ppt/slides/slide2.xml").decode()


def test_champs_introuvables():
    edition = editer_ppt(faire_ppt(), analyse="RAS", lien="https://neuf")      # pas de libellé « Analyses: »
    assert edition.contenu is None
    assert edition.champs == {"Analyse": "introuvable", "Lien Street View": "introuvable"}


def test_seules_les_diapos_modifiees_sont_recompressees():
    """Images, thèmes… recopiés octet pour octet (sans décompression) : ce qui rend la mise à
    jour de 1 000 PPT de 2 Mo rapide. Ordre, dates et compression d'origine gardés."""
    tampon = io.BytesIO()
    with zipfile.ZipFile(tampon, "w") as z:
        z.writestr(zipfile.ZipInfo("[Content_Types].xml", (2024, 5, 6, 7, 8, 10)), "<Types/>",
                   compress_type=zipfile.ZIP_DEFLATED)
        z.writestr(zipfile.ZipInfo("ppt/media/image1.png", (2023, 1, 2, 3, 4, 6)), os.urandom(5000),
                   compress_type=zipfile.ZIP_STORED)
        z.writestr("ppt/slides/slide2.xml", DIAPO_BP, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("ppt/slides/_rels/slide2.xml.rels", RELS_LIEN, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("ppt/theme/theme1.xml", "x" * 20000, compress_type=zipfile.ZIP_DEFLATED)
    avant = tampon.getvalue()
    edition = editer_ppt(avant, analyse="RAS", lien="https://neuf")
    with zipfile.ZipFile(io.BytesIO(avant)) as za, zipfile.ZipFile(io.BytesIO(edition.contenu)) as zb:
        assert zb.testzip() is None
        assert [i.filename for i in za.infolist()] == [i.filename for i in zb.infolist()]
        for a, b in zip(za.infolist(), zb.infolist()):
            assert (a.date_time, a.compress_type) == (b.date_time, b.compress_type)
            if a.filename.startswith("ppt/slides/"):
                assert za.read(a.filename) != zb.read(b.filename)
            else:
                assert za.read(a.filename) == zb.read(b.filename) and a.compress_size == b.compress_size
    assert formes(edition.contenu)["Rectangle 8"] == ["RAS"]
    # Archive hors du cas simple (ZIP64, chiffrée…) : réécriture classique, même contenu
    def impossible(*a, **k):
        raise module_ppt._CopieBruteImpossible
    original = module_ppt._zip_modifie
    module_ppt._zip_modifie = impossible
    try:
        repli = editer_ppt(avant, analyse="RAS", lien="https://neuf")
    finally:
        module_ppt._zip_modifie = original
    with zipfile.ZipFile(io.BytesIO(repli.contenu)) as zr, zipfile.ZipFile(io.BytesIO(edition.contenu)) as zb:
        assert {n: zr.read(n) for n in zr.namelist()} == {n: zb.read(n) for n in zb.namelist()}


def test_ppt_d_une_commune_traites_en_parallele_avec_avancement_et_arret(tmp_path):
    """1 seule commune, beaucoup de PPT : traités à plusieurs à la fois, avancement par ID,
    arrêt pris en compte entre deux PPT."""
    import threading
    r = str(tmp_path / "audit_SNA")
    n = 24
    ecrire_audit(os.path.join(r, "Dep13", "13001", "audit_13001.xlsx"),
                 [[f"13001_{i}", f"{i} rue A", "OK", None, None, None, imm("13001", i + 1), f"Remarque {i}"]
                  for i in range(1, n + 1)],
                 entetes=["ID erreur", "Adresse", "Audit", "Date audit", "Auditeur", "Validation finale", "ID imm",
                          "Remarque"])
    dossier = os.path.join(r, "Dep13", "13001", "Analyse")
    for i in range(1, n + 1):
        faire_ppt_champs(os.path.join(dossier, f"cas_analyse_13001_{i}.pptx"))
    ids = [imm("13001", i + 1) for i in range(1, n + 1)]
    regles = ReglesPpt(analyse=ChampPpt(True, "{Remarque}"))
    fils, avancement = set(), []
    original = module_ppt._PptsLocaux.modifier

    def espion(self, *a, **k):
        fils.add(threading.current_thread().name)
        return original(self, *a, **k)
    module_ppt._PptsLocaux.modifier = espion
    try:
        bilan = mettre_a_jour_ppts({"13001": ids}, regles, SourceAudit(LOCAL, r), ColonnesAudit(), PAR_ID_IMM,
                                   paralleles=1, on_progression=lambda f, t, c: avancement.append((f, t)))
    finally:
        module_ppt._PptsLocaux.modifier = original
    assert bilan.nb_modifies == n and len(fils) > 1                     # plusieurs PPT à la fois
    assert [p.id_erreur for p in bilan.resultats[0].modifies] == [f"13001_{i}" for i in range(1, n + 1)]
    assert avancement[-1] == (n, n) and len(avancement) == n            # avancement compté en ID
    with open(os.path.join(dossier, "cas_analyse_13001_7.pptx"), "rb") as f:
        assert formes(f.read())["Rectangle 8"] == ["Remarque 7"]
    # Arrêt demandé : les PPT non commencés sont signalés, pas modifiés
    compte = [0]

    def arreter():
        compte[0] += 1
        return compte[0] > 3
    regles = ReglesPpt(analyse=ChampPpt(True, "Autre {Remarque}"))
    bilan = mettre_a_jour_ppts({"13001": ids}, regles, SourceAudit(LOCAL, r), ColonnesAudit(), PAR_ID_IMM,
                               paralleles=1, paralleles_ppt=1, doit_arreter=arreter)
    assert 0 < bilan.nb_modifies < n
    assert sum(1 for m in bilan.echecs.values() if m == module_ppt.ARRET) == n - bilan.nb_modifies


def test_index_des_lignes_d_une_commune():
    from avf.services.lignes_excel import LigneComplete, LignesCommune
    lc = LignesCommune("13001", demandes=["ID-A", "ID-Z"], par_imm=True)
    lc.lignes = [LigneComplete(2, {}, "13001_1", "id-a"), LigneComplete(3, {}, "13001_1", "ID-B")]
    assert [l.ligne for l in lc.lignes_de("ID-A ")] == [2] and lc.introuvables == ["ID-Z"]
    assert [l.ligne for l in lc.lignes_de_l_id_erreur("13001_1")] == [2, 3]
    lc.lignes = lc.lignes + [LigneComplete(4, {}, "13001_2", "ID-Z")]     # lignes remplacées : index refait
    assert lc.introuvables == [] and [l.ligne for l in lc.lignes_de("ID-Z")] == [4]


def test_valeurs_des_champs_par_id():
    from avf.services.ppt import valeurs_champs
    regles = ReglesPpt(analyse=ChampPpt(True, "{Remarque} ({date})"), lien=ChampPpt(True, "{Lien Street View}"))
    manquantes = set()
    assert valeurs_champs(regles, {"remarque": "RAS", "date": "02/12/2026", "lien street view": "https://l"},
                          manquantes) == ("RAS (02/12/2026)", "https://l")
    # Colonne absente ou valeur vide : champ non modifié (jamais « {Lien Street View} » écrit tel quel)
    assert valeurs_champs(regles, {"remarque": "RAS", "date": "x"}, manquantes) == ("RAS (x)", None)
    assert manquantes == {"Lien Street View"}
    assert valeurs_champs(regles, {"remarque": "", "date": "", "lien street view": ""}) == ("()", None)
    assert valeurs_champs(ReglesPpt(), {}) == (None, None)


def test_champs_remplis_depuis_le_fichier_audit(tmp_path):
    """Lien hypertexte de la cellule (affichée « Voir ») préféré, comme bp_app ; valeur vide : remarque."""
    from openpyxl import load_workbook
    r = str(tmp_path / "audit_SNA")
    fichier = ecrire_audit(os.path.join(r, "Dep13", "13001", "audit_13001.xlsx"), [
        ["13001_1", "1 rue A", "OK", None, None, None, imm("13001", 2), "Câble à reprendre", "Voir"],
        ["13001_2", "2 rue A", "OK", None, None, None, imm("13001", 3), "", ""],
    ], entetes=["ID erreur", "Adresse", "Audit", "Date audit", "Auditeur", "Validation finale", "ID imm",
                "Remarque", "Lien Street View"])
    wb = load_workbook(fichier)
    wb["Audit"]["I2"].hyperlink = "https://www.google.com/maps?q=1"
    wb.save(fichier)
    dossier = os.path.join(r, "Dep13", "13001", "Analyse")
    faire_ppt_champs(os.path.join(dossier, "cas_analyse_13001_1.pptx"))
    vierge = faire_ppt_champs(os.path.join(dossier, "cas_analyse_13001_2.pptx"))
    _, lignes = lire_lignes(fichier, ["13001_1"], ColonnesAudit(), par_imm=False)
    assert lignes[0].valeurs["Lien Street View"] == "https://www.google.com/maps?q=1"
    regles = ReglesPpt(analyse=ChampPpt(True, "{Remarque}"), lien=ChampPpt(True, "{Lien Street View}"))
    bilan = mettre_a_jour_ppts({"13001": ["13001_1", "13001_2"]}, regles, SourceAudit(LOCAL, r), ColonnesAudit(),
                               PAR_ID_ERREUR, aujourd_hui=JOUR)
    assert bilan.nb_modifies == 1 and bilan.nb_inchanges == 1
    with open(os.path.join(dossier, "cas_analyse_13001_1.pptx"), "rb") as f:
        f1 = formes(f.read())
    assert f1["Rectangle 8"] == ["Câble à reprendre"]
    assert f1["Lien"] == ["Lien Street View : https://www.google.com/maps?q=1"]
    with open(os.path.join(dossier, "cas_analyse_13001_2.pptx"), "rb") as f:
        assert f.read() == vierge                                              # valeurs vides : intact
    remarques = bilan.remarques()
    assert any(k.startswith("Analyse : valeur vide pour cet ID") for k in remarques)
    assert any(k.startswith("Lien Street View : valeur vide pour cet ID") for k in remarques)
