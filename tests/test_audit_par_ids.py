"""Audit restreint à des ID saisis — ID erreur ou ID imm — au lieu de communes entières."""

import csv
import io

from openpyxl import load_workbook

from avf.config import Parametres, charger, enregistrer
from avf.services.audit import auditer_communes
from avf.services.detection import verifier_ids
from avf.services.export import exporter_xlsx
from avf.services.mise_a_jour import groupes_depuis_rapport
from avf.views import presentation as p
from avf.views.rapport_html import generer_html
from avf.views.rapport_tableur import generer_csv

from .conftest import ecrire_audit, imm

IDS = {"13001": ["13001_2", "13001_5", "13001_99"], "2A004": ["2a004_2"]}


def test_saisie_libre_regroupee_par_commune(racine):
    s = verifier_ids(racine, "13001_2, 13001_5\n2a004_2 ; 99999_1 13002  13001_2")
    assert s.groupes == {"13001": ["13001_2", "13001_5"], "2A004": ["2A004_2"]}
    assert s.absents == {"99999": ["99999_1"]}      # pas de dossier Dep99/99999
    assert s.codes_sans_id == ["13002"]               # code INSEE sans numéro : ignoré
    assert s.nb_ids == 3 and s.ids == ["13001_2", "13001_5", "2A004_2"]
    assert [c.code for c in s.trouvees] == ["13001", "2A004"]


def test_saisie_vide():
    s = verifier_ids("x", "rien d'exploitable ici")
    assert s.groupes == {} and s.nb_ids == 0


def test_seules_les_lignes_des_ids_saisis_sont_auditees(racine):
    r = auditer_communes(["13001", "2A004"], racine, ids=IDS)
    c = r.commune("13001")
    assert [(l.id_erreur, l.ligne) for l in c.lignes] == [("13001_2", 3), ("13001_5", 6), ("13001_5", 7)]
    assert c.nb_ids == 3 and c.ids_demandes == ["13001_2", "13001_5", "13001_99"]   # 13001_5 : 2 ID imm
    assert c.ids_introuvables == ["13001_99"]
    assert any("introuvable(s) dans le fichier : 13001_99" in a for a in c.avertissements)
    assert r.commune("2A004").ids_non_valides == [imm("2A004", 3)]   # 2A004_1 non demandé : hors audit
    assert r.par_ids and r.nb_ids_demandes == 4
    assert r.ids_introuvables() == ["13001_99"]
    assert r.nb_lignes == 4


def test_commune_hors_saisie_auditee_entierement(racine):
    r = auditer_communes(["13001", "13002"], racine, ids={"13001": ["13001_1"]})
    assert r.commune("13001").nb_lignes == 1
    assert r.commune("13002").nb_lignes == 2 and r.commune("13002").ids_demandes is None


def test_commune_illisible_ses_ids_sont_introuvables(racine):
    r = auditer_communes(["13003"], racine, ids={"13003": ["13003_1"]})
    assert r.ids_introuvables() == ["13003_1"]


def test_ids_non_audites_en_texte(racine):
    from avf.views import ids_ignores as ign
    r = auditer_communes(["13001", "13003"], racine, ids={"13001": ["13001_2", "13001_99"], "13003": ["13003_1"]})
    ignores = ign.IdsIgnores("ID erreur", {"99999": ["99999_1", "99999_2"]}, ["13002"])
    assert ign.nombre(ignores, r) == 5 and ign.nombre(None, None) == 0
    texte = ign.generer_texte(ignores, r, "R:/racine")
    lignes = texte.split("\r\n")
    assert lignes[0] == "ID erreur non audités — 5 au total" and "Racine : R:/racine" in lignes
    assert "99999_1\t99999\tdossier Dep99/99999 introuvable" in lignes
    assert "13002\t13002\tpas de numéro" in lignes
    assert any(l.startswith("13003_1\t13003\t") for l in lignes)              # fichier illisible
    assert any(l.startswith("13001_99\t13001\t") for l in lignes)             # absent du fichier
    assert not any(l.startswith("13001_2") for l in lignes)
    # Recollé dans la saisie, il redonne exactement les ID (les titres n'en contiennent aucun)
    from avf.services.detection import groupes_depuis_texte
    assert sorted(i for v in groupes_depuis_texte(texte).values() for i in v) == [
        "13001_99", "13003_1", "99999_1", "99999_2"]


def test_audit_parallele_par_ids(racine):
    seq = auditer_communes(["13001", "2A004"], racine, ids=IDS)
    par = auditer_communes(["13001", "2A004"], racine, ids=IDS, paralleles=4)
    assert [(c.commune, c.ids_non_valides, c.ids_introuvables) for c in par.communes] == \
        [(c.commune, c.ids_non_valides, c.ids_introuvables) for c in seq.communes]


def test_tous_valides_dans_le_perimetre(racine):
    r = auditer_communes(["13001"], racine, ids={"13001": ["13001_1"]})
    assert r.commune("13001").complete           # seul l'ID saisi compte


def test_mise_a_jour_limitee_aux_ids_saisis(racine):
    r = auditer_communes(["13001", "2A004"], racine, ids=IDS)
    assert groupes_depuis_rapport(r) == {"13001": [imm("13001", n) for n in (3, 6, 7)],
                                         "2A004": [imm("2A004", 3)]}


def test_perimetre_dans_le_resume_et_les_rapports(racine, tmp_path):
    r = auditer_communes(["13001", "2A004"], racine, ids=IDS)
    assert p.resume(r)[-1] == "🎯 Audit limité à 4 ID erreur saisi(s) — 1 introuvable(s) : 13001_99"
    assert "Audit limité à 4 ID erreur saisi(s)" in generer_html(r)
    lignes = list(csv.reader(io.StringIO(generer_csv(r)), delimiter=";"))
    introuvable = next(l for l in lignes if l[3] == "13001_99")      # colonne ID erreur
    assert introuvable[2] == "" and introuvable[5] == "ID introuvable" and introuvable[10] == "absent des 6 ligne(s) du fichier (5 ID erreur)"
    wb = load_workbook(exporter_xlsx(r, str(tmp_path / "r.xlsx")))
    synthese = {l[0]: l[1] for l in wb["Synthèse"].iter_rows(values_only=True) if l and l[0]}
    assert synthese["Périmètre"].startswith("Audit limité à 4 ID erreur")


def test_audit_complet_sans_perimetre(racine):
    r = auditer_communes(["13001"], racine)
    assert not r.par_ids and r.ids_introuvables() == []
    assert not p.resume(r)[-1].startswith("🎯")


def test_ids_cibles_memorises(tmp_path):
    fichier = str(tmp_path / "cfg.json")
    enregistrer(Parametres(ids_cibles=["13001_2", "2A004_1"]), fichier)
    assert charger(fichier).ids_cibles == ["13001_2", "2A004_1"]



# ── Audit restreint à des ID imm ──────────────────────────────────
def test_insee_d_un_id_imm():
    from avf.services.detection import extraire_ids_imm, grouper_ids_imm, insee_de_id_imm
    assert insee_de_id_imm("ID-58006000005V") == "58006"
    assert insee_de_id_imm("ID-2B030000006D") == "2B030"
    assert insee_de_id_imm("id-2b030000006e ") == "2B030"
    assert insee_de_id_imm("13001_2") == "" and insee_de_id_imm("ID-58") == ""
    texte = "ID imm\nID-58006000005V\nID-58006000005S, id-2B030000006D;ID-58006000005V xID-1300100000 13001_2"
    assert extraire_ids_imm(texte) == ["ID-58006000005V", "ID-58006000005S", "ID-2B030000006D"]
    assert grouper_ids_imm(extraire_ids_imm(texte)) == {
        "58006": ["ID-58006000005V", "ID-58006000005S"], "2B030": ["ID-2B030000006D"]}


def test_id_imm_au_format_imb():
    """IMB/04112/X/04L6 : le code INSEE est entre le premier et le deuxième « / »."""
    from avf.services.detection import (extraire_ids_imm, format_id_imm, grouper_ids_imm, ids_imm_non_reconnus,
                                        insee_de_id_imm)
    assert insee_de_id_imm("IMB/04112/X/04L6") == "04112"
    assert insee_de_id_imm(" imb/2a004/c/0001 ") == "2A004" and insee_de_id_imm("IMB/97411/S/AB12") == "97411"
    for mauvais in ("IMB/04112", "IMB/0411/X/1", "IMB/041123/X/1", "IMB/04112/", "XIMB/04112/X/1", "IMB/04112//1"):
        assert insee_de_id_imm(mauvais) == "", mauvais
    assert format_id_imm("IMB/04112/X/04L6") == "IMB/" and format_id_imm("ID-58006000005V") == "ID-"
    texte = ("ID imm\nIMB/04112/X/04L6, imb/04112/x/04l7;ID-58006000005V\tIMB/04112/X/04L6 "
             "IMB/0411/X/1 ID-58 C:/x/Dep13/13001/audit_13001.xlsx 13001")
    assert extraire_ids_imm(texte) == ["IMB/04112/X/04L6", "IMB/04112/X/04L7", "ID-58006000005V"]
    assert grouper_ids_imm(extraire_ids_imm(texte)) == {
        "04112": ["IMB/04112/X/04L6", "IMB/04112/X/04L7"], "58006": ["ID-58006000005V"]}
    assert ids_imm_non_reconnus(texte) == ["IMB/0411/X/1", "ID-58"]      # signalés, pas ignorés en silence


def test_saisie_d_id_imm_imb_et_id_erreur(racine):
    from avf.views import ids_ignores as ign
    s = verifier_ids(racine, "IMB/13001/X/0007 ID-1300100000AB IMB/99999/X/1 IMB/130/X/1", type_ids="id_imm")
    assert s.groupes == {"13001": ["IMB/13001/X/0007", "ID-1300100000AB"]}
    assert s.absents == {"99999": ["IMB/99999/X/1"]} and s.non_reconnus == ["IMB/130/X/1"]
    texte = ign.generer_texte(ign.IdsIgnores("ID imm", s.absents, [], s.non_reconnus), None)
    assert "IMB/130/X/1\t\tformat non reconnu" in texte and "· 1 : Format non reconnu" in texte
    # Mode ID erreur : un ID imm IMB collé n'est pas pris pour un code INSEE sans numéro
    s = verifier_ids(racine, "13001_2 IMB/13001/X/0007 2A004", type_ids="id_erreur")
    assert s.groupes == {"13001": ["13001_2"]} and s.codes_sans_id == ["2A004"]


def test_audit_et_diagnostic_d_id_imm_imb(tmp_path):
    racine = str(tmp_path)
    ecrire_audit(f"{racine}/Dep04/04112/audit_04112.xlsx", [
        ["04112_1", "a", "OK", "01/01/2026", "Al", "OK", "IMB/04112/X/04L6"],
        ["04112_2", "b", None, None, None, None, "IMB/04112/X/04L7"],
        ["04112_3", "c", None, None, None, None, "IMB/04113/X/0001"],       # code d'une autre commune
    ])
    ecrire_audit(f"{racine}/Dep04/04113/audit_04113.xlsx", [
        ["04113_1", "a", None, None, None, None, "ID-0411300000AB"],        # fichier à l'ancien format
    ])
    saisis = {"04112": ["IMB/04112/X/04L7", "IMB/04113/X/0001", "IMB/04112/X/04L8", "IMB/04112/X/1"],
              "04113": ["IMB/04113/X/0002"]}
    r = auditer_communes(["04112", "04113"], racine, ids=saisis, type_ids="id_imm")
    c = r.commune("04112")
    assert c.ids_non_valides == ["IMB/04112/X/04L7", "IMB/04113/X/0001"] and [l.ligne for l in c.lignes] == [3, 4]
    assert any("au code d'une autre commune" in a and "IMB/04113/X/0001" in a for a in c.avertissements)
    d = c.diagnostic_introuvables
    assert d["IMB/04112/X/04L8"].startswith("ID imm proche dans le fichier : IMB/04112/X/04L6 (ligne 2)")
    assert d["IMB/04112/X/1"].startswith("longueur inhabituelle : 13 caractères, 16 pour les ID imm")
    d2 = r.commune("04113").diagnostic_introuvables["IMB/04113/X/0002"]
    assert d2.startswith("aucun ID imm au format « IMB/… » dans ce fichier") and "ID-0411300000AB" in d2
    assert "1 format absent du fichier (ID-… / IMB/…)" in p.causes_introuvables(r)


def test_mise_a_jour_et_lignes_excel_d_id_imm_imb(tmp_path):
    """Chaîne complète au format IMB : mise à jour Excel, PPT de l'ID erreur, export CSV."""
    import os
    from avf.models.audit import PAR_ID_IMM
    from avf.models.colonnes import ColonnesAudit
    from avf.models.regles_ppt import ChampPpt, ReglesPpt
    from avf.models.source import LOCAL, SourceAudit
    from avf.services.lignes_excel import generer_csv_lignes, lire_communes
    from avf.services.ppt import mettre_a_jour_ppts
    from .test_ppt import faire_ppt_champs, formes
    racine = str(tmp_path)
    ecrire_audit(f"{racine}/Dep04/04112/audit_04112.xlsx", [
        ["04112_1", "a", None, None, None, None, "IMB/04112/X/04L6", "RAS"],
    ], entetes=["ID erreur", "Adresse", "Audit", "Date audit", "Auditeur", "Validation finale", "ID imm",
                "Remarque"])
    ppt = os.path.join(racine, "Dep04", "04112", "Analyse", "cas_analyse_04112_1.pptx")
    faire_ppt_champs(ppt)
    s = verifier_ids(racine, "imb/04112/x/04l6", type_ids="id_imm")
    assert s.groupes == {"04112": ["IMB/04112/X/04L6"]}
    source = SourceAudit(LOCAL, racine)
    regles = ReglesPpt(analyse=ChampPpt(True, "{Remarque} — {id_imm}"))
    bilan = mettre_a_jour_ppts(s.groupes, regles, source, ColonnesAudit(), PAR_ID_IMM)
    assert bilan.nb_modifies == 1
    with open(ppt, "rb") as f:
        assert formes(f.read())["Rectangle 8"] == ["RAS — IMB/04112/X/04L6"]
    csv_ = generer_csv_lignes(lire_communes(s.groupes, source, ColonnesAudit(), PAR_ID_IMM))
    assert ";IMB/04112/X/04L6;trouvé;04112_1;a;" in csv_


def test_saisie_d_id_imm_regroupee_par_commune(racine):
    s = verifier_ids(racine, f"{imm('13001', 3)} {imm('13001', 6)}\n{imm('2A004', 2)} ID-9999900000AB",
                     type_ids="id_imm")
    assert s.groupes == {"13001": [imm("13001", 3), imm("13001", 6)], "2A004": [imm("2A004", 2)]}
    assert s.absents == {"99999": ["ID-9999900000AB"]} and s.codes_sans_id == []


def test_audit_par_id_imm_une_seule_ligne_d_un_id_erreur_partage(racine):
    """13001_5 couvre deux logements : saisir l'ID imm de l'un n'audite que sa ligne."""
    r = auditer_communes(["13001"], racine, ids={"13001": [imm("13001", 7), "ID-1300199999ZZ"]},
                         type_ids="id_imm")
    c = r.commune("13001")
    assert [(l.ligne, l.id_erreur) for l in c.lignes] == [(7, "13001_5")]
    assert c.ids_non_valides == [imm("13001", 7)] and c.type_ids == "id_imm"
    assert c.ids_introuvables == ["ID-1300199999ZZ"]
    assert any("ID imm introuvable(s)" in a and "autre commune" in a for a in c.avertissements)
    assert r.type_ids == "id_imm"
    assert p.resume(r)[-1] == "🎯 Audit limité à 2 ID imm saisi(s) — 1 introuvable(s) : ID-1300199999ZZ"
    lignes = list(csv.reader(io.StringIO(generer_csv(r)), delimiter=";"))
    assert next(l for l in lignes if l[2] == "ID-1300199999ZZ")[5] == "ID introuvable"


def test_id_imm_au_prefixe_d_une_autre_commune(tmp_path):
    """Cas réel (diagnostic) : ID-3803300000FS dans le fichier de 38074. Saisi seul, il est
    cherché dans 38033 ; audité via 38074, il est trouvé et signalé."""
    racine = str(tmp_path)
    ecrire_audit(f"{racine}/Dep38/38074/audit_38074.xlsx",
                 [["38074_56", "a", None, None, None, None, "ID-3803300000FS"]])
    r = auditer_communes(["38074"], racine, ids={"38074": ["ID-3803300000FS"]}, type_ids="id_imm")
    assert r.commune("38074").ids_non_valides == ["ID-3803300000FS"]
    assert any("au code d'une autre commune" in a for a in r.commune("38074").avertissements)


def test_diagnostic_des_id_imm_introuvables(tmp_path):
    """Chaque ID imm introuvable reçoit une précision utile à la recherche (rapport, CSV, .txt)."""
    from avf.views import ids_ignores as ign
    racine = str(tmp_path)
    ecrire_audit(f"{racine}/Dep38/38001/audit_38001.xlsx", [
        ["38001_1", "a", None, None, None, None, "ID-3800100000AB"],
        ["38001_2", "a", None, None, None, None, "ID-3800100000AC"],
        ["ID-3800100000ZZ", "a", None, None, None, None, "ID-3800100000AD"],   # ID imm dans « ID erreur »
    ])
    ecrire_audit(f"{racine}/Dep38/38002/audit_38002.xlsx", [
        ["38002_1", "a", None, None, None, None, "ID-3800100000QQ"],          # rangé dans 38002
        ["38002_2", "a", None, None, None, None, "ID-3800200000AA"],
    ])
    saisis = {"38001": ["ID-3800100000AX",        # un caractère de différence avec …AB / …AC
                        "ID-3800100000ZZ",        # dans la colonne ID erreur
                        "ID-3800100000QQ",        # dans le fichier de 38002
                        "ID-38001000",            # tronqué
                        "ID-3800100009KK"],       # absent
              "38002": ["ID-3800200000AA"]}
    for paralleles in (1, 4):
        r = auditer_communes(["38001", "38002"], racine, ids=saisis, type_ids="id_imm", paralleles=paralleles)
        c = r.commune("38001")
        d = c.diagnostic_introuvables
        assert d["ID-3800100000AX"].startswith("ID imm proche dans le fichier : ID-3800100000AB (ligne 2)")
        assert "faute de frappe" in d["ID-3800100000AX"]
        assert d["ID-3800100000ZZ"] == "présent dans la colonne « ID erreur » (ligne 4), pas dans « ID imm »"
        assert d["ID-3800100000QQ"].startswith("trouvé dans le fichier d'une autre commune : commune 38002 (ligne 2)")
        assert d["ID-38001000"].startswith("longueur inhabituelle : 11 caractères, 15 pour les ID imm")
        assert d["ID-3800100009KK"] == "absent des 3 ligne(s) du fichier (3 ID imm)"
        assert all(not x.index_ids for x in r.communes)            # mémoire libérée après l'audit
    assert p.causes_introuvables(r) == (
        "🔬 5 ID introuvable(s) — 1 dans le fichier d'une autre commune, 1 dans l'autre colonne d'identifiant, "
        "1 faute de frappe probable (ID proche), 1 longueur inhabituelle (mal saisi ou tronqué), "
        "1 absents du fichier de leur commune · détail par ID : « 📝 ID non audités (.txt) »")
    texte = ign.generer_texte(None, r)
    assert "ID-3800100000QQ\t38001\ttrouvé dans le fichier d'une autre commune" in texte
    lignes = list(csv.reader(io.StringIO(generer_csv(r)), delimiter=";"))
    assert "faute de frappe" in next(l for l in lignes if l[2] == "ID-3800100000AX")[10]


def test_a_un_caractere():
    from avf.services.audit import _a_un_caractere
    assert _a_un_caractere("ABC", "ABD") and _a_un_caractere("ABC", "AC") and _a_un_caractere("AC", "ABC")
    assert not _a_un_caractere("ABC", "ABC") and not _a_un_caractere("ABC", "AXY") and not _a_un_caractere("A", "ABC")
