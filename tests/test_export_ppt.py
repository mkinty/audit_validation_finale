"""Export des PPT des ID saisis : concaténation par département (``Dep<XX>/cas_analyse_<XX>.pptx``)."""

from __future__ import annotations

from hashlib import md5
import io
import os
import posixpath
import re
import zipfile

import pytest

from avf.models.audit import PAR_ID_ERREUR, PAR_ID_IMM
from avf.models.source import LOCAL, URL, SourceAudit
from avf.services import export_ppt
from avf.services import ppt as module_ppt
from avf.services.export_ppt import choisir_ppt, exporter_ppts, fichiers_existants
from avf.services.fusion_pptx import FusionPptx, PptIllisible

from .conftest import ecrire_audit, imm

# ── Fabrique de .pptx complets (masque, disposition, thème, notes, commentaires) ─
_NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
       'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_CT = "application/vnd.openxmlformats-officedocument.presentationml."
PNG = b"\x89PNG\r\n\x1a\n" + b"image commune" * 50


def _rels(*relations) -> str:
    corps = "".join(f'<Relationship Id="{i}" Type="{_R}{t}" Target="{c}"{" TargetMode=\"External\"" if e else ""}/>'
                    for i, t, c, *x in relations for e in [bool(x and x[0])])
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships '
            f'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{corps}</Relationships>')


def faire_pptx(textes: list[str], modele: str = "A", image: bytes = PNG, notes: bool = False,
               commentaire: bool = False, chemin: str | None = None, sections: bool = False) -> bytes:
    fichiers: dict[str, str | bytes] = {}
    surcharges = {"/ppt/presentation.xml": _CT + "presentation.main+xml",
                  "/ppt/slideMasters/slideMaster1.xml": _CT + "slideMaster+xml",
                  "/ppt/slideLayouts/slideLayout1.xml": _CT + "slideLayout+xml",
                  "/ppt/slideLayouts/slideLayout2.xml": _CT + "slideLayout+xml",
                  "/ppt/theme/theme1.xml": "application/vnd.openxmlformats-officedocument.theme+xml"}
    fichiers["_rels/.rels"] = _rels(("rId1", "officeDocument", "ppt/presentation.xml"))
    fichiers["ppt/slideMasters/slideMaster1.xml"] = (
        f'<p:sldMaster {_NS}><p:cSld name="Masque {modele}"><p:spTree/></p:cSld>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/>'
        '</p:sldLayoutIdLst></p:sldMaster>')
    fichiers["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = _rels(
        ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
        ("rId2", "slideLayout", "../slideLayouts/slideLayout2.xml"), ("rId3", "theme", "../theme/theme1.xml"))
    for n in (1, 2):
        fichiers[f"ppt/slideLayouts/slideLayout{n}.xml"] = (
            f'<p:sldLayout {_NS}><p:cSld name="Disposition {modele}{n}"><p:spTree/></p:cSld></p:sldLayout>')
        fichiers[f"ppt/slideLayouts/_rels/slideLayout{n}.xml.rels"] = _rels(
            ("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"))
    fichiers["ppt/theme/theme1.xml"] = f'<a:theme {_NS} name="Thème {modele}"/>'
    rels_pres = [("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "theme", "theme/theme1.xml")]
    ids_diapos = []
    if notes:
        surcharges["/ppt/notesMasters/notesMaster1.xml"] = _CT + "notesMaster+xml"
        fichiers["ppt/notesMasters/notesMaster1.xml"] = f'<p:notesMaster {_NS}><p:cSld><p:spTree/></p:cSld></p:notesMaster>'
        fichiers["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _rels(("rId1", "theme", "../theme/theme1.xml"))
        rels_pres.append(("rId3", "notesMaster", "notesMasters/notesMaster1.xml"))
    for n, texte in enumerate(textes, 1):
        surcharges[f"/ppt/slides/slide{n}.xml"] = _CT + "slide+xml"
        extension = ('<p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}">'
                     '<p188:commentRel xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
                     'r:id="rId9"/></p:ext></p:extLst>' if commentaire else "")
        fichiers[f"ppt/slides/slide{n}.xml"] = (
            f'<p:sld {_NS}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>{texte}</a:t></a:r></a:p>'
            '</p:txBody></p:sp><p:pic><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic>'
            '<p:sp><p:txBody><a:p><a:r><a:rPr><a:hlinkClick r:id="rId3"/></a:rPr><a:t>Lien</a:t></a:r></a:p>'
            f'</p:txBody></p:sp></p:spTree></p:cSld>{extension}</p:sld>')
        relations = [("rId1", "slideLayout", f"../slideLayouts/slideLayout{1 + (n % 2 == 0)}.xml"),
                     ("rId2", "image", f"../media/image{n}.png"),
                     ("rId3", "hyperlink", "https://www.google.com/maps/@43.79", True)]
        fichiers[f"ppt/media/image{n}.png"] = image if n == 1 else image + texte.encode()
        if notes:
            surcharges[f"/ppt/notesSlides/notesSlide{n}.xml"] = _CT + "notesSlide+xml"
            fichiers[f"ppt/notesSlides/notesSlide{n}.xml"] = (
                f'<p:notes {_NS}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Note {texte}</a:t></a:r></a:p>'
                '</p:txBody></p:sp></p:spTree></p:cSld></p:notes>')
            fichiers[f"ppt/notesSlides/_rels/notesSlide{n}.xml.rels"] = _rels(
                ("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"), ("rId2", "slide", f"../slides/slide{n}.xml"))
            relations.append(("rId4", "notesSlide", f"../notesSlides/notesSlide{n}.xml"))
        if commentaire:
            surcharges[f"/ppt/comments/modernComment_{n}.xml"] = "application/vnd.ms-powerpoint.comments+xml"
            fichiers[f"ppt/comments/modernComment_{n}.xml"] = "<p188:cmLst/>"
            relations.append(("rId9", "../../../schemas.microsoft.com/office/2018/10/relationships/comments",
                              f"../comments/modernComment_{n}.xml"))
        fichiers[f"ppt/slides/_rels/slide{n}.xml.rels"] = _rels(*relations)
        rels_pres.append((f"rId{10 + n}", "slide", f"slides/slide{n}.xml"))
        ids_diapos.append(f'<p:sldId id="{255 + n}" r:id="rId{10 + n}"/>')
    ext = ('<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst '
           'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Ancienne" '
           'id="{00000000-0000-0000-0000-000000000001}"><p14:sldIdLst/></p14:section></p14:sectionLst></p:ext>'
           '</p:extLst>' if sections else "")
    fichiers["ppt/presentation.xml"] = (
        f'<p:presentation {_NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        + ('<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>' if notes else "")
        + f'<p:sldIdLst>{"".join(ids_diapos)}</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/>'
        f'<p:notesSz cx="6858000" cy="9144000"/>{ext}</p:presentation>')
    fichiers["ppt/_rels/presentation.xml.rels"] = _rels(*rels_pres)
    types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
             + "".join(f'<Override PartName="{n}" ContentType="{t}"/>' for n, t in surcharges.items()) + "</Types>")
    tampon = io.BytesIO()
    with zipfile.ZipFile(tampon, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        for nom, contenu in fichiers.items():
            z.writestr(nom, contenu)
    contenu = tampon.getvalue()
    if chemin:
        os.makedirs(os.path.dirname(chemin), exist_ok=True)
        with open(chemin, "wb") as f:
            f.write(contenu)
    return contenu


# ── Contrôle d'un paquet produit ──────────────────────────────────
def verifier(contenu: bytes) -> dict:
    """Contrôle de cohérence (comme PowerPoint à l'ouverture) ; retourne un résumé."""
    z = zipfile.ZipFile(io.BytesIO(contenu))
    assert z.testzip() is None
    noms = set(z.namelist())
    types = z.read("[Content_Types].xml").decode()
    defauts = set(re.findall(r'Default Extension="([^"]+)"', types))
    surcharges = set(re.findall(r'Override PartName="/([^"]+)"', types))
    assert surcharges <= noms, surcharges - noms                       # pas de type pour une partie absente
    for nom in noms:
        if nom != "[Content_Types].xml":
            assert nom in surcharges or nom.rsplit(".", 1)[-1] in defauts, nom
        if nom.endswith(".rels"):
            dossier = posixpath.dirname(posixpath.dirname(nom))
            for cible, mode in re.findall(r'Target="([^"]+)"(\s+TargetMode="External")?', z.read(nom).decode()):
                if not mode:
                    assert posixpath.normpath(posixpath.join(dossier, cible)) in noms, (nom, cible)
    pres = z.read("ppt/presentation.xml").decode()
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', z.read("ppt/_rels/presentation.xml.rels").decode()))
    sld = re.findall(r'<p:sldId id="(\d+)" r:id="([^"]+)"', pres)
    ids = [int(i) for i, _ in sld]
    assert len(set(ids)) == len(ids) and all(256 <= i < 2 ** 31 for i in ids)
    masques = [int(i) for i in re.findall(r'<p:sldMasterId id="(\d+)"', pres)]
    dispositions = []
    for nom in noms:
        if nom.startswith("ppt/slideMasters/") and nom.endswith(".xml"):
            dispositions += [int(i) for i in re.findall(r'<p:sldLayoutId id="(\d+)"', z.read(nom).decode())]
    tous = masques + dispositions
    assert len(set(tous)) == len(tous) and all(i >= 2 ** 31 for i in tous)
    diapos = ["ppt/" + rels[rid] for _, rid in sld]
    textes = [re.search(r"<a:t>(.*?)</a:t>", z.read(d).decode()).group(1) for d in diapos]
    sections = re.findall(r'<p14:section name="([^"]*)"[^>]*><p14:sldIdLst>(.*?)</p14:sldIdLst>', pres)
    if sections:
        assert [int(i) for _, s in sections for i in re.findall(r'id="(\d+)"', s)] == ids
    return {"z": z, "noms": noms, "textes": textes, "diapos": diapos, "masques": len(masques),
            "sections": [(n, len(re.findall("sldId ", s))) for n, s in sections],
            "dispositions": sorted(n for n in noms if re.match(r"ppt/slideLayouts/[^/]+\.xml$", n)),
            "images": sorted(n for n in noms if n.startswith("ppt/media/"))}


def _cible(z, partie: str, type_: str) -> str:
    rels = z.read(posixpath.join(posixpath.dirname(partie), "_rels", posixpath.basename(partie) + ".rels")).decode()
    cible = re.search(rf'Type="[^"]*/{type_}" Target="([^"]+)"', rels).group(1)
    return posixpath.normpath(posixpath.join(posixpath.dirname(partie), cible))


# ── Fusion ────────────────────────────────────────────────────────
def test_fusion_d_un_meme_modele_sans_doublon():
    f = FusionPptx()
    assert f.ajouter(faire_pptx(["A1", "A2"]), "13001_1") == 2
    assert f.ajouter(faire_pptx(["B1"]), "13001_2") == 1
    assert f.ajouter(faire_pptx(["C1", "C2", "C3"]), "13001_10") == 3
    r = verifier(f.contenu())
    assert r["textes"] == ["A1", "A2", "B1", "C1", "C2", "C3"] and f.nb_diapos == 6 and f.nb_ppt == 3
    assert r["sections"] == [("13001_1", 2), ("13001_2", 1), ("13001_10", 3)]
    assert r["masques"] == 1 and len(r["dispositions"]) == 2                # modèle réutilisé, pas dupliqué
    # image1 (identique dans les 3 PPT) stockée une seule fois ; les autres sont distinctes
    assert len(r["images"]) == 1 + 1 + 2
    z = r["z"]
    for d, attendu in zip(r["diapos"], ["slideLayout1", "slideLayout2", "slideLayout1", "slideLayout1",
                                         "slideLayout2", "slideLayout1"]):
        assert _cible(z, d, "slideLayout").endswith(attendu + ".xml")        # disposition de la diapo gardée
    assert {_cible(z, d, "image") for d in (r["diapos"][0], r["diapos"][2], r["diapos"][3])} == {"ppt/media/image1.png"}
    assert z.read(_cible(z, r["diapos"][4], "image")) == PNG + b"C2"
    rels = z.read("ppt/slides/_rels/slide4.xml.rels").decode()
    assert 'Target="https://www.google.com/maps/@43.79" TargetMode="External"' in rels   # lien gardé


def test_fusion_d_un_autre_modele_importe_son_masque():
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1"], modele="A"), "a")
    f.ajouter(faire_pptx(["B1", "B2"], modele="B"), "b")
    f.ajouter(faire_pptx(["B3"], modele="B"), "c")                  # le masque B n'est importé qu'une fois
    r = verifier(f.contenu())
    assert r["masques"] == 2 and len(r["dispositions"]) == 4 and r["textes"] == ["A1", "B1", "B2", "B3"]
    z = r["z"]
    for d, modele in zip(r["diapos"], "ABBB"):
        disposition = _cible(z, d, "slideLayout")
        assert f"Disposition {modele}" in z.read(disposition).decode()
        masque = _cible(z, disposition, "slideMaster")
        assert f"Masque {modele}" in z.read(masque).decode()
        assert f"Thème {modele}" in z.read(_cible(z, masque, "theme")).decode()


def test_fusion_notes_gardees_commentaires_retires():
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1"], notes=True), "a")
    f.ajouter(faire_pptx(["B1", "B2"], notes=True, commentaire=True), "b")
    r = verifier(f.contenu())
    z = r["z"]
    note = _cible(z, r["diapos"][2], "notesSlide")
    assert "Note B2" in z.read(note).decode()
    assert _cible(z, note, "slide") == r["diapos"][2]                     # la note pointe sa diapositive
    assert _cible(z, note, "notesMaster") == "ppt/notesMasters/notesMaster1.xml"
    xml = z.read(r["diapos"][1]).decode()
    assert "commentRel" not in xml and "<p:extLst></p:extLst>" not in xml
    assert not any("comments" in n for n in r["noms"])


def test_fusion_notes_sans_masque_de_notes_dans_la_base():
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1"]), "a")
    f.ajouter(faire_pptx(["B1"], notes=True), "b")
    r = verifier(f.contenu())
    assert not any(n.startswith("ppt/notesSlides/") for n in r["noms"])


def test_fusion_remplace_les_anciennes_sections_et_un_seul_ppt():
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1", "A2"], sections=True), "04112_1")
    r = verifier(f.contenu())
    assert r["sections"] == [("04112_1", 2)] and "Ancienne" not in r["z"].read("ppt/presentation.xml").decode()


def test_fusion_de_centaines_de_ppt():
    f = FusionPptx()
    for n in range(300):
        f.ajouter(faire_pptx([f"D{n}"]), f"13001_{n}")
    contenu = f.contenu()
    r = verifier(contenu)
    assert len(r["textes"]) == 300 and r["textes"][-1] == "D299" and len(r["dispositions"]) == 2
    assert len(contenu) < 300 * 2000                                     # modèle et image non dupliqués


def test_fusion_contenu_illisible():
    f = FusionPptx()
    with pytest.raises(PptIllisible):
        f.ajouter(b"pas un zip")
    with pytest.raises(ValueError):
        f.contenu()


def test_fusion_enregistrer(tmp_path):
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1"]), "a")
    chemin = f.enregistrer(str(tmp_path / "r.pptx"))
    assert verifier(open(chemin, "rb").read())["textes"] == ["A1"]
    assert os.listdir(tmp_path) == ["r.pptx"]                            # pas de fichier temporaire


# ── Choix du PPT d'un ID ──────────────────────────────────────────
def test_choisir_ppt():
    analyse = "R/Dep13/13001/Analyse/cas_analyse_13001_1.pptx"
    ailleurs = "R/Dep13/13001/cas_analyse_13001_1.pptx"
    assert choisir_ppt("13001_1", [ailleurs, analyse]) == (analyse, "")
    assert choisir_ppt("13001_1", [ailleurs]) == (ailleurs, "")
    autre_nom = "R/Dep13/13001/Analyse/copie_13001_1.pptx"
    assert choisir_ppt("13001_1", [autre_nom, analyse]) == (analyse, "")
    chemin, raison = choisir_ppt("13001_1", ["R/a/x_13001_1.pptx", "R/b/y_13001_1.pptx"])
    assert chemin is None and "plusieurs PPT" in raison
    assert "aucun PPT « cas_analyse_13001_1.pptx »" in choisir_ppt("13001_1", [])[1]


# ── Export par département ────────────────────────────────────────
@pytest.fixture
def racine(tmp_path):
    r = str(tmp_path / "audit_SNA")

    def ppt(commune, numero, sous="Analyse", nom=None):
        identifiant = f"{commune}_{numero}"
        dossier = os.path.join(r, f"Dep{commune[:2]}", commune, *([sous] if sous else []))
        faire_pptx([f"PPT {identifiant}"], chemin=os.path.join(dossier, nom or f"cas_analyse_{identifiant}.pptx"))

    for numero in (1, 2, 10):
        ppt("04112", numero)
    ppt("04113", 1)
    ppt("04113", 1, sous="", nom="vieux_04113_1.pptx")             # hors « Analyse » : écarté
    ppt("13001", 2)
    ppt("13001", 3, sous="Archives", nom="a_13001_3.pptx")
    ppt("13001", 3, sous="Ancien", nom="b_13001_3.pptx")              # deux candidats à égalité : ambigu
    ppt("2A004", 1)
    os.makedirs(os.path.join(r, "Dep13", "13002"))                    # commune sans PPT
    return r


def _empreintes(dossier):
    return {os.path.join(b, f): md5(open(os.path.join(b, f), "rb").read()).hexdigest()
            for b, _, fs in os.walk(dossier) for f in fs}


def test_export_par_departement(racine, tmp_path):
    avant = _empreintes(racine)
    sortie = str(tmp_path / "export")
    os.makedirs(sortie)
    groupes = {"04112": ["04112_10", "04112_1", "04112_2"], "04113": ["04113_1"], "13001": ["13001_2", "13001_3",
               "13001_9"], "13002": ["13002_1"], "2A004": ["2a004_1"], "05001": ["05001_1"]}
    etapes, progression = [], []
    bilan = exporter_ppts(groupes, SourceAudit(LOCAL, racine), sortie, PAR_ID_ERREUR,
                          on_etape=etapes.append, on_progression=lambda f, t, l: progression.append((f, t)))
    assert sorted(os.listdir(sortie)) == ["Dep04", "Dep13", "Dep2A"]                 # pas de Dep05 vide
    assert os.listdir(os.path.join(sortie, "Dep04")) == ["cas_analyse_04.pptx"]
    r04 = verifier(open(os.path.join(sortie, "Dep04", "cas_analyse_04.pptx"), "rb").read())
    assert r04["textes"] == ["PPT 04112_1", "PPT 04112_2", "PPT 04112_10", "PPT 04113_1"]     # ordre naturel
    assert [n for n, _ in r04["sections"]] == ["04112_1", "04112_2", "04112_10", "04113_1"]
    r13 = verifier(open(os.path.join(sortie, "Dep13", "cas_analyse_13.pptx"), "rb").read())
    assert r13["textes"] == ["PPT 13001_2"]
    assert verifier(open(os.path.join(sortie, "Dep2A", "cas_analyse_2A.pptx"), "rb").read())["textes"] == ["PPT 2A004_1"]
    assert bilan.nb_ppt == 6 and len(bilan.fichiers) == 3
    assert set(bilan.echecs) == {"13001_3", "13001_9", "13002_1", "05001_1"}
    assert "plusieurs PPT" in bilan.echecs["13001_3"] and "aucun PPT" in bilan.echecs["13001_9"]
    assert "aucun PPT" in bilan.echecs["05001_1"]                     # commune sans dossier
    assert len(bilan.par_raison()) == 4
    assert any("Dep04/cas_analyse_04.pptx — 4 PPT, 4 diapositive(s)" in e for e in etapes)
    assert progression[-1] == (10, 10)
    assert _empreintes(racine) == avant                                # PPT d'origine intacts


def test_export_remplace_un_export_precedent_et_fichier_bloque(racine, tmp_path):
    sortie = str(tmp_path / "export")
    os.makedirs(os.path.join(sortie, "Dep13"))
    with open(os.path.join(sortie, "Dep13", "cas_analyse_13.pptx"), "wb") as f:
        f.write(b"ancien")
    assert fichiers_existants(sortie, ["13001", "13002", "04112"]) == [os.path.join(sortie, "Dep13", "cas_analyse_13.pptx")]
    os.makedirs(os.path.join(sortie, "Dep04", "cas_analyse_04.pptx"))   # place prise : écriture impossible
    bilan = exporter_ppts({"13001": ["13001_2"], "04112": ["04112_1"]}, SourceAudit(LOCAL, racine), sortie)
    assert verifier(open(os.path.join(sortie, "Dep13", "cas_analyse_13.pptx"), "rb").read())["textes"] == ["PPT 13001_2"]
    dep04 = next(d for d in bilan.departements if d.departement == "04")
    assert "non écrit" in dep04.erreur and "non écrit" in bilan.echecs["04112_1"]
    assert bilan.fichiers == [os.path.join(sortie, "Dep13", "cas_analyse_13.pptx")]


def test_export_ppt_abime_et_arret(racine, tmp_path):
    with open(os.path.join(racine, "Dep04", "04112", "Analyse", "cas_analyse_04112_2.pptx"), "wb") as f:
        f.write(b"abime")
    bilan = exporter_ppts({"04112": ["04112_1", "04112_2"]}, SourceAudit(LOCAL, racine), str(tmp_path))
    assert "n'est pas un PPT lisible" in bilan.echecs["04112_2"] and bilan.nb_ppt == 1
    bilan = exporter_ppts({"04112": ["04112_1"]}, SourceAudit(LOCAL, racine), str(tmp_path / "x"),
                          doit_arreter=lambda: True)
    assert bilan.echecs == {"04112_1": export_ppt.ARRET} and not os.path.exists(tmp_path / "x")


def test_export_par_id_imm(tmp_path):
    r = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(r, "Dep13", "13001", "audit_13001.xlsx"), [
        ["13001_1", "a", None, None, None, None, imm("13001", 2)],
        ["13001_2", "b", None, None, None, None, imm("13001", 3)],
        ["13001_2", "c", None, None, None, None, imm("13001", 4)],          # même ID erreur : un seul PPT
        [None, "d", None, None, None, None, imm("13001", 5)],
    ])
    for n in (1, 2):
        faire_pptx([f"PPT 13001_{n}"], chemin=os.path.join(r, "Dep13", "13001", "Analyse", f"cas_analyse_13001_{n}.pptx"))
    ids = [imm("13001", 4), imm("13001", 2), imm("13001", 3), imm("13001", 5), "ID-1300199999ZZ"]
    bilan = exporter_ppts({"13001": ids}, SourceAudit(LOCAL, r), str(tmp_path / "out"), PAR_ID_IMM)
    res = verifier(open(tmp_path / "out" / "Dep13" / "cas_analyse_13.pptx", "rb").read())
    assert res["textes"] == ["PPT 13001_1", "PPT 13001_2"]
    assert "sans ID erreur" in bilan.echecs[imm("13001", 5)] and "absent" in bilan.echecs["ID-1300199999ZZ"]


def test_export_par_adresse_impossible(tmp_path):
    bilan = exporter_ppts({"13001": ["13001_1"]}, SourceAudit(URL, "https://x/y"), str(tmp_path))
    assert "Se connecter" in bilan.echecs["13001_1"]


def test_export_par_l_api_sharepoint(tmp_path):
    from .test_ppt import _ClientFactice
    racine = "/sites/S/Docs/audit_SNA"
    client = _ClientFactice({
        f"{racine}/Dep13/13001/Analyse/cas_analyse_13001_1.pptx": faire_pptx(["PPT 13001_1"]),
        f"{racine}/Dep13/13002/Analyse/cas_analyse_13002_4.pptx": faire_pptx(["PPT 13002_4"]),
    })
    source = SourceAudit("api", "", "https://h.sharepoint.com/sites/S/Docs/audit_SNA")
    acces = module_ppt._PptsApi(source, client=client)
    bilan = exporter_ppts({"13001": ["13001_1"], "13002": ["13002_4"]}, source, str(tmp_path), acces_ppts=acces)
    assert verifier(open(tmp_path / "Dep13" / "cas_analyse_13.pptx", "rb").read())["textes"] == \
        ["PPT 13001_1", "PPT 13002_4"]
    assert client.envois == 0 and not bilan.echecs                       # lecture seule


def test_export_telechargement_interdit(tmp_path):
    class Acces:
        def lister(self, commune):
            return [f"/r/Dep13/{commune}/Analyse/cas_analyse_{commune}_1.pptx"]

        def lire(self, chemin):
            raise RuntimeError("TelechargementInterdit : accès conditionnel")

    bilan = exporter_ppts({"13001": ["13001_1"]}, SourceAudit(LOCAL, "x"), str(tmp_path), acces_ppts=Acces())
    assert "TelechargementInterdit" in bilan.echecs["13001_1"] and not bilan.fichiers


# ── Interface ─────────────────────────────────────────────────────
def test_bouton_exporter_les_ppt(racine, tmp_path, monkeypatch):
    import tkinter as tk

    from avf.ui import application as module_app
    from avf.ui.composants import DialogueSaisie
    from .test_ui import attendre

    traces = []
    for nom in ("showinfo", "showwarning", "showerror"):
        monkeypatch.setattr(module_app.messagebox, nom, lambda t, m="", **k: traces.append((t, m)))
    monkeypatch.setattr(module_app.messagebox, "askyesno", lambda t, m="", **k: traces.append((t, m)) or True)
    monkeypatch.setattr(module_app.messagebox, "askyesnocancel", lambda *a, **k: False)
    ouverts = []
    monkeypatch.setattr(module_app, "ouvrir_fichier", ouverts.append)
    app = module_app.Application(fichier_config=str(tmp_path / "cfg.json"),
                                 fichier_attente=str(tmp_path / "att.json"))
    app.withdraw()
    try:
        app.var_racine.set(racine)
        app._enregistrer_racine()
        attendre(app)
        assert str(app.btn_export_ppt["state"]) == "disabled"
        app._exporter_ppts(dossier=str(tmp_path))                     # rien de saisi : expliqué
        assert any("🎯 ID erreur" in m for _, m in traces)
        monkeypatch.setattr(DialogueSaisie, "montrer", lambda self: "04112_1 04112_2 13001_2 13001_9 2A004_1")
        app._renseigner_ids("id_erreur")
        attendre(app)
        assert str(app.btn_export_ppt["state"]) == "normal" and app.btn_export_ppt["text"] == "📦 Exporter les 5 PPT"
        sortie = tmp_path / "sortie"
        sortie.mkdir()
        app._exporter_ppts(dossier=str(sortie), ouvrir=True)
        attendre(app)
        attendre(app)
        assert sorted(os.listdir(sortie)) == ["Dep04", "Dep13", "Dep2A"]
        assert verifier(open(sortie / "Dep04" / "cas_analyse_04.pptx", "rb").read())["textes"] == \
            ["PPT 04112_1", "PPT 04112_2"]
        journal = app.txt_log.get("1.0", tk.END)
        assert "📦 4 PPT exporté(s) dans 3 fichier(s), 1 ID erreur sans PPT exporté" in journal
        assert "13001_9" in journal and ouverts == [str(sortie)]
        # Deuxième export : le remplacement des fichiers existants est demandé
        traces.clear()
        app._exporter_ppts(dossier=str(sortie), ouvrir=False)
        attendre(app)
        attendre(app)
        assert any("3 PPT d'export existe(nt) déjà" in m for _, m in traces)
    finally:
        app.destroy()


def test_export_rapide_lectures_et_departements_en_parallele(tmp_path):
    """Lecture lente (réseau, OneDrive) : 48 PPT de 4 départements à 0,05 s chacun = 2,4 s
    en série ; en parallèle, une fraction."""
    import threading
    import time

    contenus = {d: faire_pptx([f"PPT {d}"]) for d in ("04", "05", "13", "2A")}
    actifs, pic = [0], [0]
    verrou = threading.Lock()

    class Lent:
        def lister(self, commune):
            return [f"/r/{commune}/Analyse/cas_analyse_{commune}_{n}.pptx" for n in range(12)]

        def lire(self, chemin):
            with verrou:
                actifs[0] += 1
                pic[0] = max(pic[0], actifs[0])
            time.sleep(0.05)
            with verrou:
                actifs[0] -= 1
            return contenus[chemin.split("/")[2][:2]]

    groupes = {c: [f"{c}_{n}" for n in range(12)] for c in ("04112", "05001", "13001", "2A004")}
    depart = time.perf_counter()
    bilan = exporter_ppts(groupes, SourceAudit(LOCAL, "x"), str(tmp_path), acces_ppts=Lent())
    duree = time.perf_counter() - depart
    assert bilan.nb_ppt == 48 and not bilan.echecs and len(bilan.fichiers) == 4
    assert duree < 1.2 and pic[0] > export_ppt.LECTURES_PARALLELES      # plusieurs départements à la fois
    r = verifier(open(tmp_path / "Dep13" / "cas_analyse_13.pptx", "rb").read())
    assert [n for n, _ in r["sections"]] == [f"13001_{n}" for n in range(12)]   # ordre gardé malgré le parallélisme
