"""Exports Excel (.xlsx) et CSV du rapport."""

import csv
import io
import os
import re

import pytest
from openpyxl import load_workbook

from avf.models.audit import NON_VALIDES, VALIDEES
from avf.services.audit import auditer_communes
from avf.services.export import exporter, exporter_csv, exporter_xlsx, nom_fichier_defaut
from avf.views.rapport_tableur import generer_csv

from .conftest import imm
from .test_audit import TOUTES


@pytest.fixture
def rapport(racine):
    return auditer_communes(TOUTES, racine)


def _lire_csv(chemin):
    with open(chemin, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f, delimiter=";"))


def test_csv_une_ligne_par_ligne_auditee(rapport, tmp_path):
    chemin = exporter_csv(rapport, str(tmp_path / "r.csv"))
    assert open(chemin, "rb").read(3) == b"\xef\xbb\xbf"          # BOM : Excel lit les accents
    lignes = _lire_csv(chemin)
    assert lignes[0] == ["Département", "Commune", "ID imm", "ID erreur", "Ligne", "Statut", "Audit",
                         "Date audit", "Auditeur", "Validation finale", "Motifs", "Fichier"]
    corps = lignes[1:]
    assert len(corps) == rapport.nb_lignes + len(rapport.en_echec)
    assert sum(1 for l in corps if l[5] == "Non valide") == 8
    assert sum(1 for l in corps if l[5] == "Validée") == 3
    l5 = next(l for l in corps if l[3] == "13001_4")
    assert l5[2:11] == [imm("13001", 5), "13001_4", "5", "Non valide", "OK", "05/01/2026", "Alice", "Validé",
                        "Validation finale « Validé » ≠ OK"]
    echec = next(l for l in corps if l[1] == "75020")
    assert echec[5] == "Erreur de lecture" and "Validation finale" in echec[10]


def test_csv_par_categorie(rapport):
    nv = list(csv.reader(io.StringIO(generer_csv(rapport, NON_VALIDES)), delimiter=";"))[1:]
    assert {l[5] for l in nv if l[2]} == {"Non valide"}
    ok = list(csv.reader(io.StringIO(generer_csv(rapport, VALIDEES)), delimiter=";"))[1:]
    assert sorted(l[2] for l in ok if l[2]) == [imm("13001", 2), imm("13002", 2), imm("13002", 3)]


def test_xlsx_onglets_et_contenu(rapport, tmp_path):
    chemin = exporter_xlsx(rapport, str(tmp_path / "r.xlsx"))
    wb = load_workbook(chemin)
    assert wb.sheetnames == ["Synthèse", "Communes", "Lignes", "ID imm non valides"]

    lignes = list(wb["Lignes"].iter_rows(values_only=True))
    assert lignes[0][2:4] == ("ID imm", "ID erreur")                    # ID imm avant ID erreur
    assert lignes[0][9] == "Validation finale" and lignes[0][10] == "Motifs"
    assert len(lignes) - 1 == rapport.nb_lignes + len(rapport.en_echec)
    assert wb["Lignes"].auto_filter.ref and wb["Lignes"].freeze_panes == "A2"

    communes = {r[1]: r for r in wb["Communes"].iter_rows(min_row=2, values_only=True)}
    assert communes["13001"][2:9] == ("À corriger", 6, 5, 6, 1, 5, pytest.approx(1 / 6))
    assert communes["13002"][2] == "Complète"

    feuille = wb["ID imm non valides"]
    assert [c.value for c in feuille[1]] == ["Département", "Commune", "ID imm", "ID erreur",
                                             "Lignes non valides", "Motifs"]
    ids = [r[2] for r in feuille.iter_rows(min_row=2, values_only=True)]
    assert ids == rapport.ids_de(NON_VALIDES)                           # les ID imm à copier
    ligne_7 = next(r for r in feuille.iter_rows(min_row=2, values_only=True) if r[2] == imm("13001", 7))
    assert ligne_7[3:5] == ("13001_5", "7") and "Audit vide" in ligne_7[5]

    rangees = [r for r in wb["Synthèse"].iter_rows(values_only=True) if r and r[0]]
    synthese = {r[0]: r[1:] for r in rangees}
    assert synthese["Lignes auditées"][0] == 11 and synthese["ID imm"][0] == 11
    assert [r[1] for r in rangees if r[0] == "  non valides"] == [8, 8]   # lignes, puis ID imm
    assert synthese["Date audit = une date"][0] == 7


def test_exporter_selon_le_format_et_nom(rapport, tmp_path):
    for format in ("html", "xlsx", "csv"):
        nom = nom_fichier_defaut(rapport, format)
        assert re.fullmatch(rf"rapport_audit_vf_\d{{8}}_\d{{4}}\.{format}", nom)
        chemin = exporter(rapport, str(tmp_path / nom), format)
        assert os.path.getsize(chemin) > 0 and not os.path.exists(chemin + ".tmp")


def test_export_impossible_ne_laisse_pas_de_temporaire(rapport, tmp_path):
    cible = tmp_path / "dossier"
    cible.mkdir()   # un dossier à la place du fichier : le remplacement échoue
    with pytest.raises(OSError):
        exporter_xlsx(rapport, str(cible))
    assert not (tmp_path / "dossier.tmp").exists()


# ── Codes INSEE à zéro de tête : jamais « 4142 » dans Excel ─────────
from avf.views.presentation import cellule_csv  # noqa: E402

from .conftest import ecrire_audit  # noqa: E402


@pytest.mark.parametrize("valeur, attendu", [
    ("04142", '="04142"'), ("01001", '="01001"'), ("04", '="04"'), ("1234567890123456", '="1234567890123456"'),
    ("13001", "13001"), ("2A004", "2A004"), ("0", "0"), ("04142_1", "04142_1"), ("Dep04", "Dep04"),
    ("ID-0414200000AB", "ID-0414200000AB"), ("", ""), (None, ""), (5, 5), ("0,5", "0,5"),
])
def test_cellule_csv(valeur, attendu):
    assert cellule_csv(valeur) == attendu


@pytest.fixture
def rapport_zero(tmp_path):
    racine = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(racine, "Dep04", "04142", "audit_04142.xlsx"),
                 [["04142_1", "a", "OK", "01/12/2026", "Al", "OK"], ["04142_2", "b", None, None, None, None]])
    ecrire_audit(os.path.join(racine, "Dep13", "13001", "audit_13001.xlsx"), [["13001_1", "a", None, None, None, None]])
    return auditer_communes(["04142", "13001"], racine)


def test_csv_garde_le_zero_des_codes_insee(rapport_zero, tmp_path):
    lignes = _lire_csv(exporter_csv(rapport_zero, str(tmp_path / "r.csv")))[1:]
    communes = {l[1] for l in lignes}
    assert communes == {'="04142"', "13001"}                  # protégé pour Excel ; 13001 inchangé
    l = next(l for l in lignes if l[3] == "04142_2")
    assert l[0] == "Dep04" and l[2] == imm("04142", 3)        # ID et département intacts
    texte = open(tmp_path / "r.csv", encoding="utf-8-sig").read()
    assert ';"=""04142""";' in texte                          # forme CSV standard : Excel lit ="04142"


def test_xlsx_garde_le_zero_des_codes_insee(rapport_zero, tmp_path):
    wb = load_workbook(exporter_xlsx(rapport_zero, str(tmp_path / "r.xlsx")))
    assert {r[1] for r in wb["Lignes"].iter_rows(min_row=2, values_only=True)} == {"04142", "13001"}


def test_csv_des_lignes_excel_garde_le_zero(tmp_path):
    from avf.models.colonnes import ColonnesAudit
    from avf.models.source import LOCAL, SourceAudit
    from avf.services.lignes_excel import generer_csv_lignes, lire_communes
    racine = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(racine, "Dep04", "04142", "audit_04142.xlsx"), [["04142_1", "a", None, None, None, None]])
    res = lire_communes({"04142": ["04142_1", "04142_9"]}, SourceAudit(LOCAL, racine), ColonnesAudit(), "id_erreur")
    lignes = list(csv.reader(io.StringIO(generer_csv_lignes(res)), delimiter=";"))[1:]
    assert [l[0] for l in lignes] == ['="04142"', '="04142"'] and lignes[0][3] == "04142_1"


def test_excel_affiche_04142(rapport_zero, tmp_path):
    """Contrôle réel : le CSV ouvert dans Excel affiche « 04142 » (sauté sans Excel)."""
    win32 = pytest.importorskip("win32com.client")
    from avf.services.export import ouvrir_fichier  # noqa: F401 — même fichier que l'outil ouvre
    chemin = exporter_csv(rapport_zero, str(tmp_path / "r.csv"))
    try:
        excel = win32.DispatchEx("Excel.Application")
    except Exception:  # noqa: BLE001
        pytest.skip("Excel indisponible")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        classeur = excel.Workbooks.Open(os.path.abspath(chemin), ReadOnly=True, Local=True)
        feuille = classeur.Worksheets(1)
        valeurs = {feuille.Cells(n, 2).Text for n in range(2, feuille.UsedRange.Rows.Count + 1)}
        classeur.Close(False)
    finally:
        excel.Quit()
    assert valeurs == {"04142", "13001"}


@pytest.mark.parametrize("code, attendu", [
    ("4142", "04142"), (" 4142 ", "04142"), ("1001", "01001"), ("04142", "04142"), ("13001", "13001"),
    ("2A004", "2A004"), ("414", "414"), ("", ""), (None, ""),
])
def test_code_commune_complete_a_5_caracteres(code, attendu):
    from avf.views.presentation import code_commune
    assert code_commune(code) == attendu


def test_export_complete_un_code_de_4_chiffres(tmp_path):
    """Commune connue sous « 4142 » (zéro perdu) : exportée « 04142 », département Dep04."""
    racine = str(tmp_path / "audit_SNA")
    ecrire_audit(os.path.join(racine, "Dep41", "4142", "audit_4142.xlsx"), [["4142_1", "a", None, None, None, None]])
    rapport = auditer_communes(["4142"], racine)
    lignes = _lire_csv(exporter_csv(rapport, str(tmp_path / "r.csv")))[1:]
    assert [(l[0], l[1]) for l in lignes] == [("Dep04", '="04142"')]
    wb = load_workbook(exporter_xlsx(rapport, str(tmp_path / "r.xlsx")))
    for onglet in ("Lignes", "Communes", "ID imm non valides"):
        assert [r[:2] for r in wb[onglet].iter_rows(min_row=2, values_only=True)] == [("Dep04", "04142")], onglet
