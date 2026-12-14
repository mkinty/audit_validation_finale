"""Import d'ID imm avec la colonne INSEE du fichier : la commune vient du fichier, pas du découpage de l'ID."""

import pytest
from openpyxl import Workbook

from avf.services.detection import grouper_ids_imm, ids_imm_avec_insee, verifier_ids
from avf.services.import_liste import COLONNES_ID_IMM, ImportImpossible, lire_ids_imm, normaliser_insee
from tests.test_ui import DialogueSaisie, app, dialogues, sans_vrai_navigateur  # noqa: F401


def _xlsx(chemin, feuilles):
    wb = Workbook()
    wb.remove(wb.active)
    for titre, lignes in feuilles.items():
        ws = wb.create_sheet(titre)
        for ligne in lignes:
            ws.append(ligne)
    wb.save(chemin)
    return str(chemin)


# ── Normalisation du code INSEE ──────────────────────────────────
@pytest.mark.parametrize("valeur, attendu", [
    ("13001", "13001"), (13001, "13001"), (4112, "04112"), (4112.0, "04112"), ("4112", "04112"),
    ("13001.0", "13001"), ("2a004", "2A004"), (" 2B 030 ", "2B030"), ("1300", "01300"),
    ("130", ""), ("130011", ""), ("Marseille", ""), (None, ""), (True, ""), ("", ""), ("2C004", ""),
])
def test_normaliser_insee(valeur, attendu):
    assert normaliser_insee(valeur) == attendu


# ── Lecture du fichier ───────────────────────────────────────────
@pytest.mark.parametrize("entete_id, entete_insee", [
    ("ID imm", "INSEE"), ("id_IMM", "Code Insee"), ("ID IMM", "code_insee"), ("Id Immeuble", "CODE INSEE COMMUNE"),
    ("identifiant immeuble", "insee"), ("ID imm (IPE)", "Insee_Com"), ("IdImm", "CODGEO"), ("ID_Imm", "Commune"),
])
def test_entetes_reconnues_quelle_que_soit_la_casse(tmp_path, entete_id, entete_insee):
    chemin = _xlsx(tmp_path / "ids.xlsx", {"Feuil1": [
        ["Adresse", entete_id, "Nb imm", entete_insee],
        ["1 rue A", "ID-9999900000AB", 3, "13001"],
        ["2 rue B", "imb/04112/x/04l6", 1, 4112],             # minuscules + zéro de tête perdu
        ["3 rue C", "XYZ-42", 2, "2a004"],                    # format inconnu, mais INSEE fourni
    ]})
    liste = lire_ids_imm(chemin)
    assert liste.valeurs == ["ID-9999900000AB", "IMB/04112/X/04L6", "XYZ-42"]
    assert liste.insee == {"ID-9999900000AB": "13001", "IMB/04112/X/04L6": "04112", "XYZ-42": "2A004"}
    assert liste.colonne_insee == entete_insee and "INSEE lu" in liste.origine
    assert liste.texte.splitlines() == ["ID-9999900000AB\t13001", "IMB/04112/X/04L6\t04112", "XYZ-42\t2A004"]


def test_colonne_insee_la_plus_fournie_retenue(tmp_path):
    """« Commune » (noms) et « Code » (vide) sont candidates, mais « INSEE ref » donne des codes valides."""
    chemin = _xlsx(tmp_path / "ids.xlsx", {"Données": [
        ["Commune", "Code", "ID imm", "INSEE ref"],
        ["Marseille", None, "ID-1300100000AB", "13002"],
        ["Ajaccio", None, "ID-2A00400000AC", "2A004"],
    ]})
    liste = lire_ids_imm(chemin)
    assert liste.colonne_insee == "INSEE ref" and liste.insee["ID-1300100000AB"] == "13002"
    assert "feuille Données" in liste.origine


def test_entete_sur_une_autre_feuille_apres_un_titre(tmp_path):
    chemin = _xlsx(tmp_path / "ids.xlsx", {
        "Notes": [["Rien ici"], ["toujours rien"]],
        "Liste": [["Export du 01/12"], [], ["INSEE", "ID imm"], ["13001", "ID-1300100000AB"],
                  ["13001", "ID-1300100000AB"], [None, "ID-1300200000AA"], ["13003", None]],
    })
    liste = lire_ids_imm(chemin)
    assert liste.valeurs == ["ID-1300100000AB", "ID-1300200000AA"]      # doublon retiré, ligne sans ID ignorée
    assert liste.insee == {"ID-1300100000AB": "13001"}                   # sans INSEE : déduit de l'ID plus tard
    assert liste.texte.splitlines() == ["ID-1300100000AB\t13001", "ID-1300200000AA"]


def test_csv_point_virgule_avec_insee(tmp_path):
    chemin = tmp_path / "ids.csv"
    chemin.write_text("Code INSEE;Id_Imm;Adresse\n04112;IMB/04112/X/1;é\n2B030;ID-2B030000006D;x\n", encoding="cp1252")
    liste = lire_ids_imm(str(chemin))
    assert liste.insee == {"IMB/04112/X/1": "04112", "ID-2B030000006D": "2B030"}


def test_sans_colonne_insee_comme_avant(tmp_path):
    chemin = _xlsx(tmp_path / "ids.xlsx", {"F": [["ID imm", "Adresse"], ["ID-1300100000AB", "x"]]})
    liste = lire_ids_imm(chemin)
    assert liste.valeurs == ["ID-1300100000AB"] and liste.insee == {} and "sans colonne INSEE" in liste.origine
    txt = tmp_path / "ids.txt"
    txt.write_text("ID-1300100000AB\nIMB/04112/X/1\n", encoding="utf-8")
    assert lire_ids_imm(str(txt)).valeurs == ["ID-1300100000AB", "IMB/04112/X/1"]


def test_fichier_illisible(tmp_path):
    chemin = tmp_path / "faux.xlsx"
    chemin.write_text("pas un classeur", encoding="utf-8")
    with pytest.raises(ImportImpossible):
        lire_ids_imm(str(chemin))


# ── Saisie : l'INSEE fourni prime sur le découpage ───────────────
def test_ids_imm_avec_insee_separe_les_lignes_explicites():
    explicites, reste = ids_imm_avec_insee(
        "ID-9999900000AB\t13001\nimb/04112/x/1 ; 4112\nID-1300100000AC\n13001 13002\nID-1 ID-2\nID imm\tINSEE")
    assert explicites == {"ID-9999900000AB": "13001", "IMB/04112/X/1": "04112"}
    assert reste.splitlines() == ["ID-1300100000AC", "13001 13002", "ID-1 ID-2", "ID imm\tINSEE"]


def test_grouper_avec_insee_fourni():
    assert grouper_ids_imm(["ID-9999900000AB", "ID-1300100000AC", "XYZ"], {"ID-9999900000AB": "13001"}) == {
        "13001": ["ID-9999900000AB", "ID-1300100000AC"]}


def test_verifier_ids_insee_du_fichier(racine):
    texte = "\n".join(["ID-9999900000AB\t13001",      # l'ID dit 99999, le fichier dit 13001
                       "XYZ-42\t2A004",                # format inconnu, accepté grâce à l'INSEE
                       "ID-1300200000AA",              # sans INSEE : déduit de l'ID
                       "ID-58",                        # mal formé, sans INSEE
                       "IMB/77777/X/1\t77777"])        # commune sans dossier
    s = verifier_ids(racine, texte, type_ids="id_imm")
    assert s.groupes == {"13001": ["ID-9999900000AB"], "2A004": ["XYZ-42"], "13002": ["ID-1300200000AA"]}
    assert s.absents == {"77777": ["IMB/77777/X/1"]} and s.non_reconnus == ["ID-58"]
    assert s.ecarts_insee == {"ID-9999900000AB": "13001"}
    assert s.insee_fourni["XYZ-42"] == "2A004"
    assert s.lignes == ["ID-9999900000AB\t13001", "XYZ-42\t2A004", "ID-1300200000AA"]
    # Relue telle quelle (restauration), la saisie mémorisée redonne les mêmes groupes.
    assert verifier_ids(racine, "\n".join(s.lignes), type_ids="id_imm").groupes == s.groupes


def test_mode_id_erreur_inchange(racine):
    s = verifier_ids(racine, "13001_2\t13001", type_ids="id_erreur")
    assert s.groupes == {"13001": ["13001_2"]} and s.insee_fourni == {}


# ── Interface ────────────────────────────────────────────────────
def test_dialogue_charge_ids_et_insee(app, tmp_path):
    chemin = _xlsx(tmp_path / "ids.xlsx", {"F": [["id_IMM", "Code Insee"], ["ID-9999900000AB", 13001],
                                                  ["IMB/04112/X/1", 4112]]})
    d = DialogueSaisie(app, "t", "c", "e", colonnes_fichier=COLONNES_ID_IMM)
    assert d.charger_fichier(chemin)
    assert d.zone.get("1.0", "end").strip().splitlines() == ["ID-9999900000AB\t13001", "IMB/04112/X/1\t04112"]
    d.destroy()


def test_saisie_avec_insee_journalisee_memorisee_et_restauree(app, racine, monkeypatch, dialogues, tmp_path):
    import gc
    import tkinter as tk

    from avf.config import charger
    from avf.ui import application as module_app
    from tests.conftest import imm
    from tests.test_ui import attendre

    app.var_racine.set(racine)
    app._enregistrer_racine()
    texte = f"ID imm\tINSEE\nID-9999900000AB\t13001\n{imm('13001', 7)}\nXYZ-42\t2a004"
    monkeypatch.setattr(DialogueSaisie, "montrer", lambda self: texte)
    app._renseigner_ids("id_imm")
    attendre(app)
    attendu = {"13001": ["ID-9999900000AB", imm("13001", 7)], "2A004": ["XYZ-42"]}
    assert app.ids_cibles == attendu and sorted(app.liste_com.codes) == ["13001", "2A004"]
    journal = app.txt_log.get("1.0", tk.END)
    assert "code INSEE lu dans le fichier pour 2 ID imm, dont 1 différent(s) de celui de l'ID" in journal
    assert "ID-9999900000AB → 13001" in journal
    assert not any("sans dossier" in m for _, m in dialogues)          # 99999 n'est plus cherché
    cfg = charger(app.fichier_config)
    assert cfg.ids_cibles == ["ID-9999900000AB\t13001", imm("13001", 7), "XYZ-42\t2A004"]

    a = module_app.Application(fichier_config=app.fichier_config, fichier_attente=str(tmp_path / "att2.json"))
    a.withdraw()
    attendre(a)
    try:
        assert a.ids_cibles == attendu and a.type_cibles == "id_imm"
    finally:
        a.destroy()
        gc.collect()
