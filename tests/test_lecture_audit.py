import os
from datetime import datetime

import pytest

from avf.models.colonnes import ColonnesAudit
from avf.services import lecture_audit
from avf.services.lecture_audit import ColonneAbsente, formater_valeur, lire_audit
from sna.services.colonnes_excel import OngletIntrouvable
from sna.services.lecture_rapide import LectureImpossible

from .conftest import ENTETES, ecrire_audit


@pytest.fixture
def forcer_openpyxl(monkeypatch):
    def refuser(*args, **kwargs):
        raise LectureImpossible("forcé pour le test")

    monkeypatch.setattr(lecture_audit, "_lire_rapide", refuser)


def _chemin(racine, dep, commune):
    return os.path.join(racine, f"Dep{dep}", commune, f"audit_{commune}.xlsx")


def _resume(lecture):
    return [
        (l.ligne, l.id_erreur, l.validation, l.audit, l.date_audit, l.auditeur)
        for l in lecture.lignes
    ]


ATTENDU_13001 = [
    (2, "13001_1", "OK", "OK", "12/03/2026", "Alice"),
    (3, "13001_2", "", "", "", ""),
    (4, "13001_3", "", "KO", "", "Bob"),
    (5, "13001_4", "Validé", "OK", "05/01/2026", "Alice"),
    (6, "13001_5", "OK", "", "", ""),
    (7, "13001_5", "", "", "", ""),
]


def test_lecture_rapide(racine):
    lecture = lire_audit(_chemin(racine, "13", "13001"), "ID erreur", ColonnesAudit())
    assert lecture.mode == "rapide"
    assert _resume(lecture) == ATTENDU_13001
    assert lecture.nb_lignes_lues == 6  # dernière ligne portant un ID
    assert lecture.avertissements == []


def test_lecture_openpyxl_equivalente(racine, forcer_openpyxl):
    lecture = lire_audit(_chemin(racine, "13", "13001"), "ID erreur", ColonnesAudit())
    assert lecture.mode == "openpyxl"
    assert _resume(lecture) == ATTENDU_13001


def test_validation_espaces_seuls_lue_vide(racine):
    lecture = lire_audit(_chemin(racine, "13", "13001"), "ID erreur", ColonnesAudit())
    assert lecture.lignes[2].validation == ""  # « 13001_3 » : « ␣␣␣ »


def test_date_texte_et_casse_lues_telles_quelles(racine):
    lecture = lire_audit(_chemin(racine, "13", "13002"), "ID erreur", ColonnesAudit())
    assert [(l.audit, l.date_audit, l.validation) for l in lecture.lignes] == [
        ("OK", "01/02/2026", "OK"), ("ok", "15/02/2026", "ok"),
    ]


def test_date_numero_de_serie_dans_la_colonne_date(tmp_path):
    """Une date stockée comme nombre (sans format date) est reconvertie dans « Date audit »."""
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [["13001_1", "a", "OK", 46093, "Moi", "OK"]])
    assert lire_audit(chemin, "ID erreur", ColonnesAudit()).lignes[0].date_audit == "12/03/2026"


@pytest.mark.parametrize("forcer", [False, True])
def test_onglet_audit_par_nom_pas_le_premier(racine, request, forcer):
    if forcer:
        request.getfixturevalue("forcer_openpyxl")
    lecture = lire_audit(_chemin(racine, "2A", "2A004"), "ID erreur", ColonnesAudit())
    assert [l.id_erreur for l in lecture.lignes] == ["2A004_1", "2a004_2"]


def test_onglet_absent(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [["1_1"]], nom_feuille="Feuil1")
    with pytest.raises(OngletIntrouvable):
        lire_audit(chemin, "ID erreur", ColonnesAudit())


def test_colonne_validation_absente(racine):
    with pytest.raises(ColonneAbsente, match="Validation finale"):
        lire_audit(_chemin(racine, "75", "75020"), "ID erreur", ColonnesAudit())


def test_colonne_id_absente(racine):
    with pytest.raises(ColonneAbsente, match="Identifiant"):
        lire_audit(_chemin(racine, "13", "13001"), "Identifiant", ColonnesAudit())


def test_colonnes_controlees_toutes_obligatoires(tmp_path):
    chemin = ecrire_audit(
        str(tmp_path / "audit_x.xlsx"), [["13001_1", "OK", "ID-130010000002"]],
        entetes=["ID erreur", "Validation finale", "ID imm"],
    )
    with pytest.raises(ColonneAbsente, match="« Audit », « Date audit », « Auditeur » introuvables"):
        lire_audit(chemin, "ID erreur", ColonnesAudit())


def test_colonne_id_imm_obligatoire(tmp_path):
    entetes = ["ID erreur", "Audit", "Date audit", "Auditeur", "Validation finale"]
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [["13001_1", "OK", "01/01/2026", "Al", "OK"]],
                          entetes=entetes)
    with pytest.raises(ColonneAbsente, match="« ID imm » introuvable — c'est l'identifiant unique"):
        lire_audit(chemin, "ID erreur", ColonnesAudit())


def test_lignes_avec_id_erreur_ou_id_imm(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [
        ["13001_1", "a", "OK", None, None, None, "ID-130010000002"],
        [None, "b", "OK", None, None, None, "ID-130010000003"],     # ID imm sans ID erreur
        ["13001_3", "c", "OK", None, None, None, None],             # ID erreur sans ID imm
        [None, "rien", None, None, None, None, None],               # ignorée
    ])
    for forcer in (False, True):
        from avf.services import lecture_audit as module
        lire = module._lire_openpyxl if forcer else module._lire_rapide
        lecture = lire(chemin, "ID erreur", ColonnesAudit(), 1)
        assert [(l.ligne, l.id_erreur, l.id_imm) for l in lecture.lignes] == [
            (2, "13001_1", "ID-130010000002"), (3, "", "ID-130010000003"), (4, "13001_3", "")]


def test_noms_de_colonnes_personnalises_et_casse(tmp_path):
    chemin = ecrire_audit(
        str(tmp_path / "audit_x.xlsx"), [["13001_1", "", "Moi", "OK", "01/01/2026", "ID-1"]],
        entetes=["id ERREUR", "VF", "Contrôleur", "statut", "le", "Immeuble"],
    )
    colonnes = ColonnesAudit(validation="vf", auditeur="contrôleur", audit="Statut", date_audit="LE",
                             id_imm="IMMEUBLE")
    lecture = lire_audit(chemin, "ID erreur", colonnes)
    ligne = lecture.lignes[0]
    assert (ligne.auditeur, ligne.audit, ligne.date_audit, ligne.validation) == ("Moi", "OK", "01/01/2026", "")


def test_libelle_court_absent_pas_pris_pour_une_lettre(tmp_path):
    """« VF » absent ne doit pas être lu comme la colonne physique VF."""
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [["13001_1"] + [None] * 5])
    with pytest.raises(ColonneAbsente, match="Vf"):
        lire_audit(chemin, "ID erreur", ColonnesAudit(validation="Vf"))


def test_lettre_explicite_acceptee(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), [["13001_1", "a", "OK", None, "Moi", "OK"]])
    lecture = lire_audit(chemin, "A", ColonnesAudit(validation="F", audit="C"))
    assert (lecture.lignes[0].validation, lecture.lignes[0].audit) == ("OK", "OK")


def test_ligne_entete_decalee(tmp_path):
    chemin = ecrire_audit(
        str(tmp_path / "audit_x.xlsx"), [ENTETES, ["13001_1", "a", None, None, None, "OK"]],
        entetes=["Titre du rapport"],
    )
    lecture = lire_audit(chemin, "ID erreur", ColonnesAudit(), ligne_entete=2)
    assert [(l.ligne, l.validation) for l in lecture.lignes] == [(3, "OK")]


def test_gros_fichier(tmp_path):
    lignes = [[f"13001_{i}", "a", None, None, None, "OK" if i % 3 else None] for i in range(5000)]
    chemin = ecrire_audit(str(tmp_path / "audit_x.xlsx"), lignes)
    lecture = lire_audit(chemin, "ID erreur", ColonnesAudit())
    assert len(lecture.lignes) == 5000
    assert sum(1 for l in lecture.lignes if not l.validation) == len(range(0, 5000, 3))


@pytest.mark.parametrize("valeur, en_date, brut, attendu", [
    (None, False, False, ""),
    (datetime(2026, 3, 12), False, False, "12/03/2026"),
    (datetime(2026, 3, 12, 8, 30), False, False, "12/03/2026 08:30"),
    ("46093", True, True, "12/03/2026"),
    ("46093.5", True, True, "12/03/2026 12:00"),
    ("12", True, True, "12"),            # trop petit pour une date : inchangé
    ("texte", True, True, "texte"),
    (3.0, False, False, "3"),
    ("3.0", False, True, "3"),
    (True, False, False, "VRAI"),
    ("  OK ", False, False, "OK"),
])
def test_formater_valeur(valeur, en_date, brut, attendu):
    assert formater_valeur(valeur, en_date=en_date, brut=brut) == attendu


@pytest.mark.parametrize("mode", ["rapide", "openpyxl"])
def test_colonnes_des_regles_lues_en_plus(racine, monkeypatch, mode):
    """Ré-audit après mise à jour : les colonnes des règles sont lues en plus (nom ou lettre),
    une colonne absente donne un avertissement, jamais un échec ; les dates sont formatées."""
    if mode == "openpyxl":
        monkeypatch.setattr(lecture_audit, "_lire_rapide",
                            lambda *a, **k: (_ for _ in ()).throw(LectureImpossible("forcé")))
    lecture = lire_audit(_chemin(racine, "13", "13001"), "ID erreur", ColonnesAudit(),
                         supplementaires=["Adresse", "Date audit", "B", "Remarque"])
    premiere = lecture.lignes[0]
    assert premiere.valeurs == {"Adresse": "1 rue A", "Date audit": "12/03/2026", "B": "1 rue A"}
    assert premiere.valeur("Adresse") == "1 rue A"
    assert premiere.valeur("auditeur ") == "Alice"          # colonne contrôlée, casse ignorée
    assert premiere.valeur("Remarque") == "—"               # absente : non lue
    assert any("« Remarque »" in a and "introuvable" in a for a in lecture.avertissements)
    assert _resume(lecture) == ATTENDU_13001[:len(lecture.lignes)]
