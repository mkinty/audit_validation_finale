"""Orchestration de l'audit : une liste de communes → un :class:`RapportAudit`.

Même découplage que le traitement du moteur ``sna`` : l'interface est informée
par trois callbacks facultatifs (progression, étape, résultat), et la fonction
reste testable sans environnement graphique. Une commune en échec n'interrompt
jamais l'audit des suivantes.

Chaque ligne lue est contrôlée sur ses quatre colonnes (``services.controle``) :
validée, ou non valide avec ses motifs.

Le fichier audit d'une commune est localisé exactement comme le fait la mise à
jour (``sna.services.fichiers.trouver_fichier_audit``) : l'audit et la mise à
jour portent donc toujours sur le même fichier. Une copie de conflit
OneDrive/SharePoint dans le dossier est signalée dès l'audit, puisque la mise
à jour la refusera tant qu'elle n'est pas résolue.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable, Mapping, Sequence
from concurrent.futures import ThreadPoolExecutor
import os
import threading
import time

from sna.services.identifiants import normaliser_id

from ..models.audit import (
    PAR_ID_ERREUR, PAR_ID_IMM, AuditCommune, IdAudit, LigneAudit, RapportAudit, StatutAudit,
)
from ..models.colonnes import ColonnesAudit
from ..models.source import SourceAudit
from .controle import controler
from .sharepoint import AccesFichiers
from .detection import departement_de, normaliser_commune
from .lecture_audit import lire_audit

CallbackProgression = Callable[[int, int, str], None]   # (fait, total, libellé)
CallbackEtape = Callable[[str, str], None]              # (commune, message)
CallbackResultat = Callable[[AuditCommune], None]


def auditer_communes(
    communes: Iterable[str],
    racine: str,
    colonne_id: str = "ID erreur",
    colonnes: ColonnesAudit | None = None,
    ligne_entete: int = 1,
    on_progression: CallbackProgression | None = None,
    on_etape: CallbackEtape | None = None,
    on_resultat: CallbackResultat | None = None,
    doit_arreter: Callable[[], bool] | None = None,
    paralleles: int = 1,
    source: SourceAudit | None = None,
    acces: AccesFichiers | None = None,
    ids: Mapping[str, Sequence[str]] | None = None,
    type_ids: str = PAR_ID_ERREUR,
    colonnes_maj: Sequence[str] = (),
) -> RapportAudit:
    """Audite chaque commune et retourne le rapport complet.

    ``doit_arreter`` (facultatif) est consulté avant chaque commune : il permet
    à l'interface d'interrompre proprement un long audit.

    ``paralleles`` > 1 lit plusieurs fichiers à la fois (pool de threads) : la
    lecture est dominée par les entrées/sorties (rapatriement OneDrive,
    décompression), qui se recouvrent. Les communes du rapport restent dans
    l'ordre demandé ; ``on_progression`` et ``on_resultat`` sont appelés un à
    la fois, au fil des communes terminées.

    ``source`` (facultatif) décrit d'où viennent les fichiers — dossier local
    ou SharePoint, cf. ``services.sharepoint`` — et ``acces`` comment les lire
    (déjà ouvert par l'appelant ; par défaut : lecture directe).

    ``ids`` (facultatif) restreint l'audit à des ID saisis — **ID erreur** ou **ID imm**
    selon ``type_ids`` :
    ``{commune: [ID erreur]}`` (cf. ``sna.services.identifiants.groupes_depuis_texte``).
    Seules leurs lignes sont contrôlées ; un ID absent du fichier est signalé
    (``AuditCommune.ids_introuvables``). Une commune de ``communes`` absente de
    ``ids`` est auditée entièrement.

    ``colonnes_maj`` (ré-audit après une mise à jour) : colonnes écrites par ses règles,
    lues en plus et affichées dans le détail des lignes (``RapportAudit.colonnes_maj``).
    """
    colonnes = colonnes or ColonnesAudit()
    codes = list(dict.fromkeys(normaliser_commune(c) for c in communes if str(c).strip()))
    rapport = RapportAudit(racine=source.affichage if source else racine, colonnes=colonnes,
                           colonne_id=colonne_id, source=source,
                           colonnes_maj=list(dict.fromkeys(c for c in colonnes_maj if str(c).strip())))
    depart = time.perf_counter()
    total = len(codes)

    cibles = {normaliser_commune(c): list(v) for c, v in ids.items()} if ids else {}

    def auditer(code: str) -> AuditCommune:
        return auditer_commune(code, racine, colonne_id, colonnes, ligne_entete, on_etape=on_etape,
                               acces=acces, ids=cibles.get(code), type_ids=type_ids,
                               colonnes_maj=rapport.colonnes_maj)

    _progresser(on_progression, 0, total, "Démarrage…")
    if paralleles > 1 and total > 1:
        rapport.communes = _auditer_en_parallele(
            codes, auditer, paralleles, on_progression, on_resultat, doit_arreter,
        )
    else:
        for rang, code in enumerate(codes, start=1):
            if doit_arreter is not None and doit_arreter():
                break
            _progresser(on_progression, rang, total, code)
            resultat = auditer(code)
            rapport.communes.append(resultat)
            if on_resultat is not None:
                on_resultat(resultat)

    _chercher_dans_les_autres_communes(rapport.communes)
    rapport.duree = time.perf_counter() - depart
    _progresser(on_progression, len(rapport.communes), total, "Terminé")
    return rapport


def auditer_commune(
    commune: str,
    racine: str,
    colonne_id: str = "ID erreur",
    colonnes: ColonnesAudit | None = None,
    ligne_entete: int = 1,
    on_etape: CallbackEtape | None = None,
    acces: AccesFichiers | None = None,
    ids: Sequence[str] | None = None,
    type_ids: str = PAR_ID_ERREUR,
    colonnes_maj: Sequence[str] = (),
) -> AuditCommune:
    """Audite une seule commune (ne lève jamais).

    ``acces`` : comment lire le fichier trouvé (version serveur en source
    SharePoint via Excel) et quelle adresse afficher.

    ``ids`` : seulement ces ID erreur (toutes leurs lignes) ; ``None`` : toute la commune.
    """
    colonnes = colonnes or ColonnesAudit()
    acces = acces or AccesFichiers()
    code = normaliser_commune(commune)
    resultat = AuditCommune(commune=code, departement=departement_de(code))
    if ids is not None:
        resultat.ids_demandes = list(dict.fromkeys(normaliser_id(i) for i in ids if normaliser_id(i)))
        resultat.type_ids = type_ids

    def etape(message: str) -> None:
        if on_etape is not None:
            on_etape(code, message)

    depart = time.perf_counter()
    etape("recherche du fichier audit…")
    try:   # en source SharePoint, la recherche passe par le réseau : elle peut échouer
        fichier = acces.trouver(racine, code)
        conflits = acces.conflits(racine, code) if fichier is not None else []
    except Exception as exc:  # noqa: BLE001 — l'échec d'une commune est isolé
        resultat.statut = StatutAudit.ERREUR
        resultat.message = str(exc) or exc.__class__.__name__
        return resultat
    if fichier is None:
        resultat.statut = StatutAudit.INTROUVABLE
        resultat.message = "aucun fichier audit_*.xlsx dans le dossier de la commune"
        return resultat
    resultat.chemin = acces.adresse(fichier)

    for conflit in conflits:
        resultat.avertissements.append(
            f"copie en conflit : {os.path.basename(conflit['chemin'])} ({conflit['date']}) "
            "— la mise à jour sera refusée tant qu'elle n'est pas résolue"
        )

    etape(f"lecture de {os.path.basename(fichier)}…")
    try:
        lecture = lire_audit(acces.lisible(fichier), colonne_id, colonnes, ligne_entete,
                             supplementaires=colonnes_maj)
    except FileNotFoundError as exc:      # mode URL : rien à cette adresse sur SharePoint
        resultat.statut = StatutAudit.INTROUVABLE
        resultat.message = str(exc)
        resultat.duree = time.perf_counter() - depart
        return resultat
    except Exception as exc:  # noqa: BLE001 — l'échec d'une commune est isolé
        resultat.statut = StatutAudit.ERREUR
        resultat.message = str(exc) or exc.__class__.__name__
        resultat.duree = time.perf_counter() - depart
        return resultat

    lignes = lecture.lignes
    if resultat.ids_demandes is not None:
        voulus = set(resultat.ids_demandes)
        cle = (lambda l: normaliser_id(l.id_imm)) if type_ids == PAR_ID_IMM else (lambda l: normaliser_id(l.id_erreur))
        lignes = [l for l in lignes if cle(l) in voulus]
        trouves = {cle(l) for l in lignes}
        resultat.ids_introuvables = [i for i in resultat.ids_demandes if i not in trouves]
        resultat.index_ids = {}             # tous les ID du fichier : recherche entre communes
        for l in lecture.lignes:
            resultat.index_ids.setdefault(cle(l), l.ligne)
        resultat.index_ids.pop("", None)
        if resultat.ids_introuvables:
            resultat.diagnostic_introuvables = diagnostiquer_introuvables(
                resultat.ids_introuvables, lecture.lignes, type_ids, colonnes, resultat.index_ids)
        if resultat.ids_introuvables:
            nature = colonnes.id_imm if type_ids == PAR_ID_IMM else colonnes.id_erreur
            resultat.avertissements.append(
                f"{len(resultat.ids_introuvables)} {nature} introuvable(s) dans le fichier : "
                + ", ".join(resultat.ids_introuvables)
                + (" — un ID imm peut se trouver dans le fichier d'une autre commune que celle de son "
                   "code INSEE" if type_ids == PAR_ID_IMM else "")
            )
    resultat.ids = regrouper_par_id(controler(lignes, colonnes))
    resultat.avertissements.extend(_qualite_identifiants(resultat, colonnes))
    resultat.avertissements.extend(lecture.avertissements)
    resultat.nb_lignes_lues = lecture.nb_lignes_lues
    resultat.duree = time.perf_counter() - depart
    etape(
        f"{resultat.nb_lignes} ligne(s) · {resultat.nb_lignes_valides} validée(s) · "
        f"{resultat.nb_lignes_non_valides} non valide(s) ({resultat.nb_ids_non_valides} ID erreur)"
    )
    return resultat


def diagnostiquer_introuvables(introuvables: Sequence[str], lignes_fichier: Sequence, type_ids: str,
                               colonnes: ColonnesAudit, index: Mapping[str, int] | None = None) -> dict[str, str]:
    """Pourquoi chaque ID saisi est absent du fichier : ``{id: précision}``.

    Dans l'ordre : l'ID est dans l'autre colonne d'identifiant ; (ID imm seulement) un ID
    du fichier n'en diffère que d'un caractère (faute de frappe probable), ou sa longueur
    est inhabituelle pour ce fichier ; sinon il est simplement absent des N lignes lues.
    La recherche dans les fichiers des autres communes est faite à la fin de l'audit.
    """
    par_imm = type_ids == PAR_ID_IMM
    nom = colonnes.id_imm if par_imm else colonnes.id_erreur
    autre_nom = colonnes.id_erreur if par_imm else colonnes.id_imm
    if index is None:
        index = {}
        for l in lignes_fichier:
            index.setdefault(normaliser_id(l.id_imm if par_imm else l.id_erreur), l.ligne)
        index.pop("", None)
    autre: dict[str, int] = {}
    for l in lignes_fichier:
        autre.setdefault(normaliser_id(l.id_erreur if par_imm else l.id_imm), l.ligne)
    from .detection import format_id_imm
    # ID imm : deux formes (ID-58006000005V, IMB/04112/X/04L6) qui ne se comparent pas entre elles
    # (longueurs différentes) : proches et longueur habituelle sont cherchés dans la même forme.
    forme = format_id_imm if par_imm else (lambda _i: "")
    par_forme: dict[str, dict[int, list[str]]] = {}
    for i in index:
        par_forme.setdefault(forme(i), {}).setdefault(len(i), []).append(i)

    diagnostics = {}
    for i in introuvables:
        if i in autre:
            diagnostics[i] = f"présent dans la colonne « {autre_nom} » (ligne {autre[i]}), pas dans « {nom} »"
            continue
        par_longueur = par_forme.get(forme(i), {})
        longueur_habituelle = max(par_longueur, key=lambda n: len(par_longueur[n])) if par_longueur else 0
        if par_imm and forme(i) and not par_longueur and index:
            exemple = next(iter(index))
            diagnostics[i] = (f"aucun {nom} au format « {forme(i)}… » dans ce fichier : ils y sont écrits "
                              f"autrement (ex. {exemple}, ligne {index[exemple]}) — même immeuble sous un "
                              f"autre identifiant ? (absent des {len(lignes_fichier)} lignes)")
            continue
        proches = [c for n in (len(i) - 1, len(i), len(i) + 1) for c in par_longueur.get(n, ())
                   if _a_un_caractere(i, c)] if par_imm else []     # ID erreur : 13001_9 / 13001_99 légitimes
        if proches:
            diagnostics[i] = (f"{nom} proche dans le fichier : "
                              + ", ".join(f"{c} (ligne {index[c]})" for c in proches[:3])
                              + " — faute de frappe ?")
        elif par_imm and longueur_habituelle and len(i) != longueur_habituelle and len(par_longueur.get(len(i), ())) == 0:
            diagnostics[i] = (f"longueur inhabituelle : {len(i)} caractères, {longueur_habituelle} pour les {nom} "
                              f"de ce fichier — ID mal saisi ou tronqué ? (absent des {len(lignes_fichier)} lignes)")
        else:
            diagnostics[i] = f"absent des {len(lignes_fichier)} ligne(s) du fichier ({len(index)} {nom})"
    return diagnostics


def _a_un_caractere(a: str, b: str) -> bool:
    """``a`` et ``b`` diffèrent d'exactement un caractère (remplacé, ajouté ou retiré)."""
    if a == b or abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    court, long_ = (a, b) if len(a) < len(b) else (b, a)
    k = 0
    while k < len(court) and court[k] == long_[k]:
        k += 1
    return court[k:] == long_[k + 1:]


def _chercher_dans_les_autres_communes(communes: Sequence[AuditCommune]) -> None:
    """Un ID introuvable dans le fichier de sa commune est-il dans le fichier d'une autre ?"""
    avec_index = [c for c in communes if c.index_ids]
    for c in avec_index:
        for i in c.ids_introuvables:
            ailleurs = [(d.commune, d.index_ids[i]) for d in avec_index if d is not c and i in d.index_ids]
            if ailleurs:
                ou = ", ".join(f"commune {code} (ligne {ligne})" for code, ligne in ailleurs[:3])
                c.diagnostic_introuvables[i] = (f"trouvé dans le fichier d'une autre commune : {ou} — "
                                                "à saisir/traiter via cette commune")
    for c in avec_index:            # l'index ne sert qu'à cette recherche : on libère la mémoire
        c.index_ids = {}


def _qualite_identifiants(c: AuditCommune, colonnes: ColonnesAudit) -> list[str]:
    """Anomalies d'identifiants qui comptent pour la mise à jour par ID imm."""
    from .detection import insee_de_id_imm
    messages = []
    doublons = [i.identifiant for i in c.identifiables if i.doublon]
    if doublons:
        messages.append(f"{len(doublons)} {colonnes.id_imm} en double (la mise à jour modifiera chacune "
                        f"de leurs lignes) : " + ", ".join(doublons[:20]) + ("…" if len(doublons) > 20 else ""))
    sans = [l.ligne for l in c.lignes if not normaliser_id(l.id_imm)]
    if sans:
        messages.append(f"{len(sans)} ligne(s) sans {colonnes.id_imm} (non ciblables par la mise à jour) : "
                        "ligne(s) " + ", ".join(map(str, sans[:20])) + ("…" if len(sans) > 20 else ""))
    ailleurs = [i.identifiant for i in c.identifiables
                if insee_de_id_imm(i.identifiant) and insee_de_id_imm(i.identifiant) != c.commune]
    if ailleurs:
        messages.append(f"{len(ailleurs)} {colonnes.id_imm} au code d'une autre commune (à saisir via leur "
                        "commune réelle) : " + ", ".join(ailleurs[:20]) + ("…" if len(ailleurs) > 20 else ""))
    return messages


def regrouper_par_id(lignes: Iterable[LigneAudit]) -> list[IdAudit]:
    """Regroupe les lignes par **ID imm** (forme normalisée), dans l'ordre d'apparition.

    L'ID imm est l'identifiant unique d'une ligne : c'est lui que l'on copie et que la
    mise à jour cible. Un ID imm en double (anomalie) regroupe ses lignes. Les lignes
    sans ID imm forment un groupe sans identifiant : affichées et comptées, mais jamais
    copiées ni mises à jour. La normalisation est celle de la mise à jour
    (``normaliser_id`` : espaces supprimés, majuscules).
    """
    groupes: dict[str, IdAudit] = {}
    for ligne in lignes:
        if not normaliser_id(ligne.id_imm) and not normaliser_id(ligne.id_erreur):
            continue
        cle = normaliser_id(ligne.id_imm)
        groupes.setdefault(cle, IdAudit(identifiant=cle)).lignes.append(ligne)
    return list(groupes.values())


def _auditer_en_parallele(codes, auditer, paralleles, on_progression, on_resultat, doit_arreter):
    """Pool de threads ; résultats dans l'ordre de ``codes`` (communes non commencées omises)."""
    resultats: list[AuditCommune | None] = [None] * len(codes)
    verrou = threading.Lock()
    faits = 0

    def tache(rang: int, code: str) -> None:
        nonlocal faits
        if doit_arreter is not None and doit_arreter():
            return
        resultat = auditer(code)
        with verrou:
            faits += 1
            resultats[rang] = resultat
            _progresser(on_progression, faits, len(codes), code)
            if on_resultat is not None:
                on_resultat(resultat)

    with ThreadPoolExecutor(max_workers=min(paralleles, len(codes)), thread_name_prefix="avf-audit") as pool:
        for future in [pool.submit(tache, rang, code) for rang, code in enumerate(codes)]:
            future.result()
    return [r for r in resultats if r is not None]


def _progresser(callback, fait, total, libelle) -> None:
    if callback is not None:
        callback(fait, total, libelle)
