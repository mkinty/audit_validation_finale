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
        assert "ℹ 4 PPT : fichier audit illisible (fichier audit introuvable) : PPT exporté sans les valeurs" in journal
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


# ── Encart : valeurs du fichier audit et liens SharePoint ─────────
from avf.services.encart_pptx import NOM_FORME, Encart, _Rect, choisir_zone, parties_encart, zones_libres  # noqa: E402
from avf.services.export_ppt import encart_pour, racine_depuis_lien, url_sharepoint  # noqa: E402
from avf.services.fusion_pptx import _Paquet  # noqa: E402
from avf.services.lignes_excel import LigneComplete, LignesCommune  # noqa: E402

SP = "https://globaltelko.sharepoint.com/sites/SwapAdresse/Documents partages/Etude Cible/audit_SNA"
LIEN_PPT = ("https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/"
            "audit_SNA/Dep94/94078/analyse/cas_analyse_94078_10.pptx?web=1")
ENTETES_ENCART = ["ID erreur", "Adresse", "Audit", "Date audit", "Auditeur", "Validation finale", "ID imm",
                  "remarque ", "Analyse nombre de Logement", "Analyse log cible (si IPE OK, SNA OK, mettre vide)",
                  "Lien vers le .ppt"]


def test_urls_sharepoint():
    assert url_sharepoint(SP, "Dep94/94078/analyse/cas_analyse_94078_10.pptx", "p") == LIEN_PPT
    assert url_sharepoint(SP + "/", "Dep94\\94078\\audit_94078.xlsx") == (
        "https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/"
        "audit_SNA/Dep94/94078/audit_94078.xlsx?web=1")
    # Lien de partage (« /:f:/r/… ») ou déjà encodé : même résultat
    assert url_sharepoint(LIEN_PPT.split("/Dep94")[0], "Dep94/94078/analyse/cas_analyse_94078_10.pptx", "p") == LIEN_PPT
    assert racine_depuis_lien(LIEN_PPT, "94") == SP
    assert racine_depuis_lien("https://x/y/z.pptx", "94") == ""


def _lignes(valeurs: list[dict], erreur: str = "") -> LignesCommune:
    return LignesCommune("94078", chemin="C:/R/Dep94/94078/audit_94078.xlsx", entetes=ENTETES_ENCART,
                         lignes=[LigneComplete(n, v, id_erreur=v.get("ID erreur", "")) for n, v in enumerate(valeurs, 2)],
                         erreur=erreur, par_imm=False)


def test_encart_pour_valeurs_et_liens():
    lignes = _lignes([
        {"ID erreur": "94078_10", "remarque ": "1 BAL visible", "Analyse nombre de Logement": "IPE OK",
         "Analyse log cible (si IPE OK, SNA OK, mettre vide)": "", "Lien vers le .ppt": LIEN_PPT},
        {"ID erreur": "94078_10", "remarque ": "2 BAL", "Analyse nombre de Logement": "IPE OK",
         "Analyse log cible (si IPE OK, SNA OK, mettre vide)": "3", "Lien vers le .ppt": LIEN_PPT},
    ])
    encart, remarques = encart_pour("94078_10", "94078", lignes, "Dep94/94078/Analyse/cas_analyse_94078_10.pptx")
    assert encart.lignes == [("remarque", "1 BAL visible / 2 BAL"), ("Analyse nombre de Logement", "IPE OK"),
                             ("Analyse log cible (si IPE OK, SNA OK, mettre vide)", "3")]
    assert encart.liens == [("lien sharepoint ppt", LIEN_PPT), (
        "lien sharepoint vers audit_94078",
        "https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/"
        "audit_SNA/Dep94/94078/audit_94078.xlsx?web=1")]
    assert remarques == []


def test_encart_pour_lien_absent_ou_audit_illisible():
    lignes = _lignes([{"ID erreur": "94078_10", "remarque ": "x"}])
    encart, remarques = encart_pour("94078_10", "94078", lignes, "Dep94/94078/Analyse/cas_analyse_94078_10.pptx",
                                    racine_sharepoint="https://autre.sharepoint.com/sites/S/Docs/audit_SNA")
    assert encart.liens[0][1] == ("https://autre.sharepoint.com/:p:/r/sites/S/Docs/audit_SNA/Dep94/94078/Analyse/"
                                  "cas_analyse_94078_10.pptx?web=1")
    assert encart.liens[1][1].startswith("https://autre.sharepoint.com/:p:/r/sites/S/Docs/audit_SNA/Dep94/94078/")
    assert any("reconstruit" in r for r in remarques)
    encart, remarques = encart_pour("94078_10", "94078", _lignes([], erreur="fichier audit introuvable"),
                                    "Dep94/94078/Analyse/cas_analyse_94078_10.pptx")
    assert encart.lignes[0] == ("Remarque", "") and encart.liens[0][1].startswith(
        "https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/")               # adresse par défaut
    assert any("fichier audit illisible" in r for r in remarques)
    _e, remarques = encart_pour("94078_99", "94078", lignes, "x.pptx")
    assert any("absent du fichier audit" in r for r in remarques)


ENCART = Encart([("Remarque", "1 BAL visible & <ok>"), ("Analyse nombre de Logement", "IPE OK"),
                 ("Analyse log cible (si IPE OK, SNA OK, mettre vide)", "")],
                [("lien sharepoint ppt", LIEN_PPT + "&x=1"), ("lien sharepoint vers audit_94078", "https://h/a.xlsx")])


def test_parties_encart_premiere_diapo_et_liens():
    paquet = _Paquet(faire_pptx(["A1", "A2"]))
    parties = parties_encart(paquet, ENCART)
    assert set(parties) == {"ppt/slides/slide1.xml", "ppt/slides/_rels/slide1.xml.rels"}
    xml = parties["ppt/slides/slide1.xml"].decode()
    assert NOM_FORME in xml and "Remarque: </a:t>" in xml and "1 BAL visible &amp; &lt;ok&gt;" in xml
    assert "Analyse log cible (si IPE OK, SNA OK, mettre vide): </a:t></a:r></a:p>" in xml    # valeur vide
    rels = parties["ppt/slides/_rels/slide1.xml.rels"].decode()
    assert 'Id="rIdAvf1"' in rels and 'Id="rIdAvf2"' in rels and rels.count('TargetMode="External"') == 3
    assert "&amp;x=1" in rels and '<a:hlinkClick r:id="rIdAvf1"/>' in xml and '<a:hlinkClick r:id="rIdAvf2"/>' in xml
    paquet.remplacer(parties)
    assert parties_encart(paquet, ENCART) == {}                          # jamais deux fois
    assert parties_encart(_Paquet(faire_pptx(["A"])), Encart()) == {}     # rien à écrire


def test_encart_dans_la_fusion():
    f = FusionPptx()
    f.ajouter(faire_pptx(["A1", "A2"]), "a", modifier=lambda p: parties_encart(p, ENCART))
    f.ajouter(faire_pptx(["B1"]), "b", modifier=lambda p: parties_encart(p, ENCART))
    f.ajouter(faire_pptx(["C1"]), "c")
    r = verifier(f.contenu())
    z = r["z"]
    avec = [NOM_FORME in z.read(d).decode() for d in r["diapos"]]
    assert avec == [True, False, True, False]                            # 1re diapo de chaque PPT annoté
    rels = z.read(r["diapos"][2].replace("slides/", "slides/_rels/") + ".rels").decode()
    assert "cas_analyse_94078_10.pptx?web=1&amp;x=1" in rels and 'TargetMode="External"' in rels
    assert NOM_FORME not in z.read(r["diapos"][3]).decode()


def _diapo_modele(image_y: int) -> str:
    """Positions du modèle réel (px de 800 × 450, 1 px = 11 430 EMU)."""
    def forme(x, y, cx, cy):
        return (f'<p:sp><p:spPr><a:xfrm><a:off x="{x * 11430}" y="{y * 11430}"/><a:ext cx="{cx * 11430}" '
                f'cy="{cy * 11430}"/></a:xfrm></p:spPr></p:sp>')
    return ("<p:sld><p:cSld><p:spTree>" + forme(41, 10, 717, 61) + forme(41, 60, 122, 20) + forme(41, 77, 192, 20)
            + forme(41, 100, 250, 20) + forme(347, 69, 144, 22) + forme(347, 90, 400, 79)
            + forme(92, image_y, 616, 184) + "</p:spTree></p:cSld></p:sld>")


def test_zone_libre_sous_les_textes_au_dessus_de_l_image():
    zones = zones_libres(_diapo_modele(190), 9144000, 5143500)
    gauche = zones[0]
    assert round(gauche.x / 11430) == 41 and 120 < gauche.y / 11430 < 130
    assert gauche.x + gauche.cx < 347 * 11430 and gauche.y + gauche.cy < 190 * 11430
    textes = [f"{l}: {v}" for l, v in ENCART.lignes] + ["lien sharepoint ppt   |   lien sharepoint vers audit_94078"]
    zone, taille = choisir_zone(zones, textes)
    assert zone is gauche and 6 <= taille <= 9
    # Image plus haute : plus la place à gauche → sous l'image, sur toute la largeur
    zones = zones_libres(_diapo_modele(130), 9144000, 5143500)
    zone, _taille = choisir_zone(zones, textes)
    assert zone is zones[1] and zone.y > (130 + 184) * 11430 and zone.cx > 600 * 11430


def test_choisir_zone_trop_petite_prend_celle_qui_deborde_le_moins():
    petites = [_Rect(0, 0, 3000000, 100000), _Rect(0, 0, 9000000, 300000)]
    zone, taille = choisir_zone(petites, ["x" * 300] * 6)
    assert zone is petites[1] and taille == 6


def test_export_avec_encart_depuis_le_fichier_audit(tmp_path):
    r = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(r, "Dep94", "94078", "audit_94078.xlsx"), [
        ["94078_10", "a", None, None, None, None, imm("94078", 2), "1 BAL visible", "IPE OK", "", LIEN_PPT],
        ["94078_2", "b", None, None, None, None, imm("94078", 3), "", "SNA KO", "4", ""],
    ], entetes=ENTETES_ENCART)
    for n in (10, 2):
        faire_pptx([f"PPT 94078_{n}"], chemin=os.path.join(r, "Dep94", "94078", "Analyse", f"cas_analyse_94078_{n}.pptx"))
    bilan = exporter_ppts({"94078": ["94078_10", "94078_2"]}, SourceAudit(LOCAL, r), str(tmp_path / "out"),
                          racine_sharepoint=SP)
    res = verifier(open(tmp_path / "out" / "Dep94" / "cas_analyse_94.pptx", "rb").read())
    z = res["z"]
    assert res["textes"] == ["PPT 94078_2", "PPT 94078_10"]
    deuxieme = z.read(res["diapos"][1]).decode()
    assert "Remarque: </a:t></a:r><a:r>" not in deuxieme      # libellé tel qu'en-tête du fichier : « remarque »
    assert "remarque: </a:t>" in deuxieme and "1 BAL visible" in deuxieme and "IPE OK" in deuxieme
    rels = z.read(res["diapos"][1].replace("slides/", "slides/_rels/") + ".rels").decode()
    assert LIEN_PPT in rels and "/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/audit_SNA/" \
        "Dep94/94078/audit_94078.xlsx?web=1" in rels
    premier = z.read(res["diapos"][0]).decode()
    assert "SNA KO" in premier and "mettre vide): </a:t></a:r><a:r>" in premier
    rels = z.read(res["diapos"][0].replace("slides/", "slides/_rels/") + ".rels").decode()
    assert "/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/audit_SNA/Dep94/94078/Analyse/" \
        "cas_analyse_94078_2.pptx?web=1" in rels                      # colonne vide : lien reconstruit
    assert list(bilan.remarques) == ["lien absent de la colonne « Lien vers le .ppt » : lien du PPT reconstruit"]
    assert bilan.remarques[list(bilan.remarques)[0]] == ["94078_2"]
    # Sans encart : PPT inchangés
    exporter_ppts({"94078": ["94078_10"]}, SourceAudit(LOCAL, r), str(tmp_path / "brut"), encart=False)
    brut = verifier(open(tmp_path / "brut" / "Dep94" / "cas_analyse_94.pptx", "rb").read())
    assert NOM_FORME not in brut["z"].read(brut["diapos"][0]).decode()


def test_export_avec_encart_rapide(tmp_path):
    """300 PPT, fichier audit de 300 lignes : encart et liens compris, l'export reste rapide."""
    import time
    r = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(r, "Dep94", "94078", "audit_94078.xlsx"),
                 [[f"94078_{n}", "a", None, None, None, None, imm("94078", n + 2), f"BAL {n}", "IPE OK", "", ""]
                  for n in range(300)], entetes=ENTETES_ENCART)
    contenu = faire_pptx(["PPT"])

    class Acces:
        def lister(self, commune):
            return [f"{r}/Dep94/94078/Analyse/cas_analyse_94078_{n}.pptx" for n in range(300)]

        def lire(self, chemin):
            return contenu

    depart = time.perf_counter()
    bilan = exporter_ppts({"94078": [f"94078_{n}" for n in range(300)]}, SourceAudit(LOCAL, r), str(tmp_path / "o"),
                          acces_ppts=Acces(), racine_sharepoint=SP)
    assert time.perf_counter() - depart < 5 and bilan.nb_ppt == 300 and not bilan.echecs
    res = verifier(open(tmp_path / "o" / "Dep94" / "cas_analyse_94.pptx", "rb").read())
    assert "BAL 299" in res["z"].read(res["diapos"][-1]).decode()


# ── Liens SharePoint : formes d'adresse réelles (diagnostic des liens invalides) ─
VUE = ("https://globaltelko.sharepoint.com/sites/SwapAdresse/Documents%20partages/Forms/AllItems.aspx?id=%2Fsites"
       "%2FSwapAdresse%2FDocuments%20partages%2FEtude%20Cible%2Faudit%5FSNA&viewid=1b411da7%2D44ee&sharingv2=true"
       "&FolderCTID=0x0120")
BON_PPT = ("https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/audit_SNA/"
           "Dep77/77482/analyse/cas_analyse_77482_214.pptx?web=1")
BON_AUDIT = ("https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/"
             "audit_SNA/Dep77/77482/audit_77482.xlsx?web=1")


@pytest.mark.parametrize("racine", [
    VUE,                                                                             # vue de bibliothèque (config)
    SP, SP + "/", SP.replace(" ", "%20"),                                            # lien direct
    "https://globaltelko.sharepoint.com/:f:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/audit_SNA?csf=1&web=1",
    "https://globaltelko.sharepoint.com/sites/SwapAdresse/Documents%20partages/Forms/AllItems.aspx?RootFolder="
    "%2Fsites%2FSwapAdresse%2FDocuments%20partages%2FEtude%20Cible%2Faudit%5FSNA",
])
def test_liens_identiques_aux_exemples_quelle_que_soit_l_adresse(racine):
    assert url_sharepoint(racine, "Dep77/77482/analyse/cas_analyse_77482_214.pptx") == BON_PPT
    assert url_sharepoint(racine, "Dep77/77482/audit_77482.xlsx") == BON_AUDIT


def _lignes_77(lien: str) -> LignesCommune:
    return LignesCommune("77482", chemin="C:/R/Dep77/77482/audit_77482.xlsx", entetes=["ID erreur", "Lien vers le .ppt"],
                         lignes=[LigneComplete(2, {"ID erreur": "77482_214", "Lien vers le .ppt": lien},
                                               id_erreur="77482_214")], par_imm=False)


@pytest.mark.parametrize("lien, remarque", [
    (BON_PPT, None),                                                                  # colonne remplie : gardé
    ("", "lien absent de la colonne"),                                                # vide : reconstruit
    (BON_PPT.replace("_214", "_215"), "pour un autre PPT"),                           # lien d'une autre ligne
])
def test_encart_avec_la_config_reelle(lien, remarque):
    """Diagnostic : la config garde une vue « AllItems.aspx?id=… » ; les liens en étaient faux
    (« …/Forms/AllItems.aspx/Dep77/… » : PPT « cannot download », audit vers une autre page)."""
    encart, remarques = encart_pour("77482_214", "77482", _lignes_77(lien),
                                    "Dep77\\77482\\analyse\\cas_analyse_77482_214.pptx", racine_sharepoint=VUE)
    assert encart.liens == [("lien sharepoint ppt", BON_PPT), ("lien sharepoint vers audit_77482", BON_AUDIT)]
    assert (remarque is None and remarques == []) or any(remarque in r for r in remarques)


def test_lien_reconstruit_sans_dossier_analyse_connu():
    encart, _r = encart_pour("77482_214", "77482", _lignes_77(""), "ailleurs/cas_analyse_77482_214.pptx",
                             racine_sharepoint=VUE)
    assert encart.liens[0][1] == BON_PPT
    # Adresse inexploitable (sans hôte) : adresse par défaut
    encart, _r = encart_pour("77482_214", "77482", _lignes_77(""), "Dep77/77482/analyse/cas_analyse_77482_214.pptx",
                             racine_sharepoint="C:\\Users\\x\\Documents")
    assert encart.liens == [("lien sharepoint ppt", BON_PPT), ("lien sharepoint vers audit_77482", BON_AUDIT)]
