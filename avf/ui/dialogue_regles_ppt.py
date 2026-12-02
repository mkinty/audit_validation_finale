"""Règles PPT : champs « Analyse » et « Lien Street View », et remplacements libres.

Onglet 1 — les deux champs remplis comme le fait bp_app : la zone « Analyse » reçoit
la nouvelle analyse, la ligne « Lien Street View : » le nouveau lien. Chacun s'active
séparément ; sa valeur accepte des variables (colonnes du fichier audit…).

Onglet 2 — remplacements libres (facultatif) : texte recherché → nouveau texte.

Les variables s'insèrent d'un clic dans le dernier champ utilisé ; « 🧪 Tester sur un
PPT… » montre, sans rien écrire, chaque changement avant / après.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from sna.ui.theme import Couleurs, Polices

from ..models.colonnes import ColonnesAudit
from ..models.regles_ppt import CONTIENT, LIEN_DEFAUT, MODES, ReglesPpt, RegleTexte
from ..services.ppt import ANALYSE, LIEN, apercu, id_erreur_du_nom, valeurs_exemple
from .composants import _Modal, bouton, carte, case, champ

_MODES_INVERSES = {v: k for k, v in MODES.items()}

# Colonnes du fichier audit proposées comme variables (en plus des colonnes auditées).
COLONNES_PROPOSEES = ("Lien Street View", "Remarque", "Commentaire", "Analyse nombre de Logement",
                      "Conclusion VTL", "Adresse")


def _style_onglets(racine) -> None:
    style = ttk.Style(racine)
    style.configure("avf.TNotebook", background=Couleurs.FOND, borderwidth=0, tabmargins=(0, 4, 0, 0))
    style.configure("avf.TNotebook.Tab", background=Couleurs.FOND_PANNEAU2, foreground=Couleurs.TEXTE_SECONDAIRE,
                    padding=(14, 6), font=Polices.LABEL_GRAS, borderwidth=0)
    style.map("avf.TNotebook.Tab", background=[("selected", Couleurs.FOND_CARTE)],
              foreground=[("selected", Couleurs.TEXTE)])


class DialogueReglesPpt(_Modal):
    """Renvoie (``montrer()``) les nouvelles :class:`ReglesPpt`, ou ``None`` si annulé."""

    def __init__(self, parent, regles: ReglesPpt, colonnes: ColonnesAudit | None = None):
        super().__init__(parent, "Règles de mise à jour des PPT", 900, 780)
        self.minsize(780, 700)
        self.regles = regles.copie()
        self.colonnes = colonnes or ColonnesAudit()
        self._chargement = False
        _style_onglets(self)

        # ── En-tête ──
        entete = tk.Frame(self, bg=Couleurs.FOND_HEADER)
        entete.pack(fill="x")
        tk.Label(entete, text="  🖼  Règles PPT", font=Polices.SOUS_TITRE, bg=Couleurs.FOND_HEADER,
                 fg=Couleurs.TEXTE).pack(side="left", pady=8)
        tk.Label(entete, text="PPT « *_<ID erreur>.pptx » du dossier de la commune  ", font=Polices.MONO,
                 bg=Couleurs.FOND_HEADER, fg=Couleurs.TEXTE_SECONDAIRE).pack(side="right")

        self._pied_regles()
        self._barre_variables()

        self.onglets = ttk.Notebook(self, style="avf.TNotebook")
        self.onglets.pack(fill="both", expand=True, padx=16, pady=(10, 0))
        champs = tk.Frame(self.onglets, bg=Couleurs.FOND_CARTE)
        libres = tk.Frame(self.onglets, bg=Couleurs.FOND_CARTE)
        self.onglets.add(champs, text="  Analyse & Lien Street View  ")
        self.onglets.add(libres, text="  Autres remplacements (facultatif)  ")
        self._cible = None                       # dernier champ utilisé (insertion des variables)
        self._construire_champs(champs)
        self._construire_libres(libres)

    # ── Onglet 1 : champs ──
    def _construire_champs(self, parent) -> None:
        tk.Label(parent, text="Comme bp_app : la zone « Analyse » du PPT (sous « Analyses: ») reçoit la nouvelle "
                 "analyse, et la ligne « Lien Street View : » est suivie du nouveau lien. Fonctionne sur un PPT "
                 "vierge (texte « Analyse ») comme sur un PPT déjà rempli. Une valeur qui reste vide pour un ID "
                 "(colonne vide) ne modifie pas le champ.", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                 font=Polices.LABEL, justify="left", wraplength=820).pack(anchor="w", padx=12, pady=(10, 4))

        # Analyse
        c = carte(parent, "📝 Analyse", "zone « Analyse » remplacée par :")
        c.pack(fill="x", padx=12, pady=(6, 0))
        self.var_analyse_actif = tk.BooleanVar(value=self.regles.analyse.actif)
        case(c.interieur, "Remplacer l'analyse", self.var_analyse_actif, Couleurs.VERT,
             command=self._maj_champs).pack(anchor="w")
        self.txt_analyse = tk.Text(c.interieur, height=4, bg=Couleurs.FOND_JOURNAL, fg=Couleurs.TEXTE,
                                   font=Polices.LABEL, relief="flat", bd=6, wrap="word",
                                   insertbackground=Couleurs.BLANC, undo=True)
        self.txt_analyse.insert("1.0", self.regles.analyse.valeur)
        self.txt_analyse.pack(fill="x", pady=(4, 0))
        self.txt_analyse.bind("<FocusIn>", lambda e: self._viser(self.txt_analyse))
        self.txt_analyse.bind("<KeyRelease>", lambda e: self._maj_champs())
        tk.Label(c.interieur, text="Plusieurs lignes possibles (une ligne = un paragraphe de la zone). "
                 "Ex. : Nbre de lgts vérifié dans DGFIP  ·  {Remarque}", bg=Couleurs.FOND_CARTE,
                 fg=Couleurs.TEXTE_TERTIAIRE, font=Polices.PETIT).pack(anchor="w", pady=(3, 0))

        # Lien Street View
        c = carte(parent, "🔗 Lien Street View", "« Lien Street View : » suivi de :")
        c.pack(fill="x", padx=12, pady=(8, 0))
        self.var_lien_actif = tk.BooleanVar(value=self.regles.lien.actif)
        self.var_lien = tk.StringVar(value=self.regles.lien.valeur)
        ligne = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        ligne.pack(fill="x")
        case(ligne, "Remplacer le lien", self.var_lien_actif, Couleurs.VERT,
             command=self._maj_champs).pack(side="left")
        bouton(ligne, f"↺ {LIEN_DEFAUT}", lambda: self.var_lien.set(LIEN_DEFAUT), "discret", pady=1,
               font=Polices.JOURNAL).pack(side="right")
        ligne = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        ligne.pack(fill="x", pady=(4, 0))
        tk.Label(ligne, text="Lien Street View : ", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                 font=Polices.MONO).pack(side="left")
        self.ent_lien = champ(ligne, self.var_lien)
        self.ent_lien.pack(side="left", fill="x", expand=True)
        self.ent_lien.bind("<FocusIn>", lambda e: self._viser(self.ent_lien))
        self.var_lien.trace_add("write", lambda *_: self._maj_champs())
        tk.Label(c.interieur, text="Par défaut {Lien Street View} : la colonne du même nom du fichier audit "
                 "(l'adresse du lien hypertexte si la cellule en porte un). Un lien hypertexte déjà présent dans "
                 "le PPT est redirigé vers la nouvelle adresse.", bg=Couleurs.FOND_CARTE,
                 fg=Couleurs.TEXTE_TERTIAIRE, font=Polices.PETIT, justify="left",
                 wraplength=820).pack(anchor="w", pady=(3, 0))
        self.lbl_champs = tk.Label(parent, text="", bg=Couleurs.FOND_CARTE, font=Polices.PETIT, anchor="w",
                                   justify="left")
        self.lbl_champs.pack(fill="x", padx=12, pady=(8, 8))
        self._cible = self.txt_analyse
        self._maj_champs()

    def _maj_champs(self) -> None:
        self.regles.analyse.actif = self.var_analyse_actif.get()
        self.regles.analyse.valeur = self.txt_analyse.get("1.0", "end-1c")
        self.regles.lien.actif = self.var_lien_actif.get()
        self.regles.lien.valeur = self.var_lien.get()
        self.txt_analyse.config(fg=Couleurs.TEXTE if self.regles.analyse.actif else Couleurs.TEXTE_TERTIAIRE)
        self.ent_lien.config(fg=Couleurs.TEXTE if self.regles.lien.actif else Couleurs.TEXTE_TERTIAIRE)
        erreurs = [e for e in self.regles.erreurs() if not e.startswith("R")]
        if erreurs:
            self.lbl_champs.config(text="⚠ " + " · ".join(erreurs), fg=Couleurs.ROUGE)
        elif self.regles.a_appliquer:
            self.lbl_champs.config(text="✔ À remplir : " + " · ".join(self.regles.resumes()), fg=Couleurs.VERT)
        else:
            self.lbl_champs.config(text="Aucun champ activé : cochez « Remplacer l'analyse » et / ou "
                                        "« Remplacer le lien ».", fg=Couleurs.TEXTE_SECONDAIRE)

    # ── Variables ──
    def _barre_variables(self) -> None:
        barre = tk.Frame(self, bg=Couleurs.FOND)
        barre.pack(fill="x", side="bottom", padx=16, pady=(8, 0))
        tk.Label(barre, text="Insérer une variable dans le dernier champ utilisé :", bg=Couleurs.FOND,
                 fg=Couleurs.TEXTE_SECONDAIRE, font=Polices.PETIT).grid(row=0, column=0, columnspan=8, sticky="w")
        colonnes = [*COLONNES_PROPOSEES, self.colonnes.audit, self.colonnes.date_audit, self.colonnes.auditeur]
        lignes = (["date", "commune", "id_erreur", "id_imm"], list(dict.fromkeys(colonnes)))
        for noms in lignes:
            rangee = tk.Frame(barre, bg=Couleurs.FOND)
            rangee.grid(row=barre.grid_size()[1], column=0, columnspan=8, sticky="w")
            for nom in noms:
                bouton(rangee, "{" + nom + "}", lambda n=nom: self._inserer(n), "discret",
                       padx=6, pady=1, font=Polices.JOURNAL).pack(side="left", padx=(0, 4), pady=1)

    def _viser(self, widget) -> None:
        self._cible = widget

    def _inserer(self, nom: str) -> None:
        cible = self._cible
        if cible is None or (cible is self.ent_remplacer and self._rang() is None):
            return
        texte = "{" + nom + "}"
        # Au curseur si l'utilisateur est dans le champ, sinon à la fin.
        if isinstance(cible, tk.Text):
            cible.insert(tk.INSERT if self.focus_get() is cible else "end-1c", texte)
            self._maj_champs()
        else:
            cible.insert(tk.INSERT if self.focus_get() is cible else tk.END, texte)
        cible.focus_set()

    # ── Onglet 2 : remplacements libres ──
    def _construire_libres(self, parent) -> None:
        tk.Label(parent, text="Facultatif : chaque remplacement cherche un texte dans les diapositives et le "
                 "remplace, dans l'ordre, après le remplissage des champs.", bg=Couleurs.FOND_CARTE,
                 fg=Couleurs.TEXTE_SECONDAIRE, font=Polices.LABEL, justify="left",
                 wraplength=820).pack(anchor="w", padx=12, pady=(10, 6))
        liste = tk.Frame(parent, bg=Couleurs.FOND_CARTE)
        liste.pack(fill="both", expand=True, padx=12)
        colonnes_arbre = ("n", "actif", "libelle", "mode", "rechercher", "remplacer")
        self.arbre = ttk.Treeview(liste, columns=colonnes_arbre, show="headings", style="avf.Treeview",
                                  selectmode="browse", height=5)
        for cle, titre, largeur, etire in (("n", "#", 36, False), ("actif", "Active", 60, False),
                                           ("libelle", "Libellé", 130, True), ("mode", "Mode", 165, False),
                                           ("rechercher", "Texte recherché", 190, True),
                                           ("remplacer", "Remplacé par", 210, True)):
            self.arbre.heading(cle, text=titre, anchor="w")
            self.arbre.column(cle, width=largeur, stretch=etire, anchor="w")
        self.arbre.tag_configure("inactive", foreground=Couleurs.TEXTE_TERTIAIRE)
        self.arbre.tag_configure("erreur", foreground=Couleurs.ROUGE)
        defil = ttk.Scrollbar(liste, orient="vertical", command=self.arbre.yview)
        self.arbre.configure(yscrollcommand=defil.set)
        self.arbre.pack(side="left", fill="both", expand=True)
        defil.pack(side="left", fill="y")
        self.arbre.bind("<<TreeviewSelect>>", lambda e: self._charger_selection())
        self.arbre.bind("<Double-1>", lambda e: self.ent_rechercher.focus_set())

        outils = tk.Frame(parent, bg=Couleurs.FOND_CARTE)
        outils.pack(fill="x", padx=12, pady=(6, 0))
        bouton(outils, "➕ Ajouter", self._ajouter, "succes", pady=3).pack(side="left")
        bouton(outils, "⧉ Dupliquer", self._dupliquer, pady=3).pack(side="left", padx=6)
        bouton(outils, "🗑 Supprimer", self._supprimer, "discret", pady=3).pack(side="left")
        bouton(outils, "▲", lambda: self._deplacer(-1), "discret", pady=3, padx=8).pack(side="left", padx=(12, 2))
        bouton(outils, "▼", lambda: self._deplacer(1), "discret", pady=3, padx=8).pack(side="left")

        f = tk.Frame(parent, bg=Couleurs.FOND_CARTE)
        f.pack(fill="x", padx=12, pady=(10, 8))
        self.var_libelle = tk.StringVar()
        self.var_mode = tk.StringVar()
        self.var_rechercher = tk.StringVar()
        self.var_remplacer = tk.StringVar()
        self.var_actif = tk.BooleanVar()
        self.var_casse = tk.BooleanVar()

        def etiquette(texte, ligne):
            tk.Label(f, text=texte, bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE, font=Polices.LABEL,
                     anchor="w", width=16).grid(row=ligne, column=0, sticky="w", pady=3)

        etiquette("Libellé", 0)
        champ(f, self.var_libelle).grid(row=0, column=1, sticky="ew", pady=3)
        etiquette("Rechercher", 1)
        ligne_mode = tk.Frame(f, bg=Couleurs.FOND_CARTE)
        ligne_mode.grid(row=1, column=1, sticky="ew", pady=3)
        self.cmb_mode = ttk.Combobox(ligne_mode, textvariable=self.var_mode, values=list(MODES.values()),
                                     state="readonly", style="avf.TCombobox", width=22)
        self.cmb_mode.pack(side="left")
        self.ent_rechercher = champ(ligne_mode, self.var_rechercher)
        self.ent_rechercher.pack(side="left", fill="x", expand=True, padx=(6, 0))
        etiquette("Remplacer par", 2)
        self.ent_remplacer = champ(f, self.var_remplacer)
        self.ent_remplacer.grid(row=2, column=1, sticky="ew", pady=3)
        self.ent_remplacer.bind("<FocusIn>", lambda e: self._viser(self.ent_remplacer))
        options = tk.Frame(f, bg=Couleurs.FOND_CARTE)
        options.grid(row=3, column=1, sticky="w")
        case(options, "Active", self.var_actif, Couleurs.VERT).pack(side="left")
        case(options, "Respecter la casse (majuscules / minuscules)", self.var_casse).pack(side="left", padx=14)
        self.lbl_aide = tk.Label(f, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                                 font=Polices.PETIT, justify="left", anchor="w", wraplength=780)
        self.lbl_aide.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        f.columnconfigure(1, weight=1)
        self._formulaire = [self.cmb_mode, self.ent_rechercher, self.ent_remplacer]

        for var in (self.var_libelle, self.var_mode, self.var_rechercher, self.var_remplacer,
                    self.var_actif, self.var_casse):
            var.trace_add("write", lambda *_: self._modifier())

        self._rafraichir()
        if self.regles.regles:
            self._selectionner(0)
        else:
            self._charger_selection()

    # ── Pied ──
    def _pied_regles(self) -> None:
        pied = tk.Frame(self, bg=Couleurs.FOND)
        pied.pack(fill="x", side="bottom", padx=16, pady=12)
        bouton(pied, "🧪 Tester sur un PPT…", self._tester).pack(side="left")
        tk.Label(pied, text="aperçu avant / après — rien n'est écrit", bg=Couleurs.FOND,
                 fg=Couleurs.TEXTE_SECONDAIRE, font=Polices.PETIT).pack(side="left", padx=8)
        bouton(pied, "Valider", self._valider, "succes").pack(side="right")
        bouton(pied, "Annuler", self.destroy, "discret").pack(side="right", padx=8)

    # ── Liste des remplacements libres ──
    def _rang(self) -> int | None:
        selection = self.arbre.selection()
        return self.arbre.index(selection[0]) if selection else None

    def _rafraichir(self) -> None:
        rang = self._rang()
        self.arbre.delete(*self.arbre.get_children())
        for i, r in enumerate(self.regles.regles, 1):
            self.arbre.insert("", "end", iid=str(i - 1), values=self._ligne(i, r), tags=self._tags(r))
        if rang is not None and rang < len(self.regles.regles):
            self._selectionner(rang, charger=False)

    @staticmethod
    def _ligne(i: int, r: RegleTexte) -> tuple:
        return (f"R{i}", "✔" if r.actif else "—", r.libelle, MODES.get(r.mode, r.mode),
                r.rechercher, r.remplacer)

    @staticmethod
    def _tags(r: RegleTexte) -> tuple:
        return ("erreur",) if r.actif and r.erreur() else (() if r.actif else ("inactive",))

    def _selectionner(self, rang: int, charger: bool = True) -> None:
        iid = str(rang)
        self.arbre.selection_set(iid)
        self.arbre.see(iid)
        if charger:
            self._charger_selection()

    def _charger_selection(self) -> None:
        rang = self._rang()
        regle = self.regles.regles[rang] if rang is not None else None
        self._chargement = True
        try:
            self.var_libelle.set(regle.libelle if regle else "")
            self.var_mode.set(MODES.get(regle.mode, MODES[CONTIENT]) if regle else MODES[CONTIENT])
            self.var_rechercher.set(regle.rechercher if regle else "")
            self.var_remplacer.set(regle.remplacer if regle else "")
            self.var_actif.set(regle.actif if regle else False)
            self.var_casse.set(regle.casse if regle else False)
        finally:
            self._chargement = False
        etat = "normal" if regle else "disabled"
        for w in self._formulaire:
            w.config(state=("readonly" if w is self.cmb_mode and regle else etat))
        self._maj_aide(regle)

    def _modifier(self) -> None:
        if self._chargement:
            return
        rang = self._rang()
        if rang is None:
            return
        r = self.regles.regles[rang]
        r.libelle = self.var_libelle.get()
        r.mode = _MODES_INVERSES.get(self.var_mode.get(), CONTIENT)
        r.rechercher = self.var_rechercher.get()
        r.remplacer = self.var_remplacer.get()
        r.actif = self.var_actif.get()
        r.casse = self.var_casse.get()
        self.arbre.item(str(rang), values=self._ligne(rang + 1, r), tags=self._tags(r))
        self._maj_aide(r)

    def _maj_aide(self, regle: RegleTexte | None) -> None:
        if regle is None:
            self.lbl_aide.config(text="Aucun remplacement libre : « ➕ Ajouter » pour en créer un "
                                      "(facultatif).", fg=Couleurs.TEXTE_SECONDAIRE)
            return
        erreur = regle.erreur()
        if erreur and regle.actif:
            self.lbl_aide.config(text=f"⚠ {erreur}", fg=Couleurs.ROUGE)
            return
        aide = {
            "contient": "Le texte recherché est remplacé là où il apparaît ; le reste de la ligne est gardé.",
            "ligne": "Toute ligne (paragraphe) qui commence par le texte recherché est remplacée entièrement.",
            "regex": "Expression régulière (Python) ; \\1, \\2… dans le remplacement reprennent les groupes.",
        }[regle.mode]
        self.lbl_aide.config(text=aide, fg=Couleurs.TEXTE_SECONDAIRE)

    def _ajouter(self) -> None:
        self.regles.regles.append(RegleTexte(rechercher="", libelle=f"Remplacement {len(self.regles.regles) + 1}"))
        self._rafraichir()
        self._selectionner(len(self.regles.regles) - 1)
        self.ent_rechercher.focus_set()

    def _dupliquer(self) -> None:
        rang = self._rang()
        if rang is None:
            return
        self.regles.regles.insert(rang + 1, RegleTexte.from_dict(self.regles.regles[rang].to_dict()))
        self._rafraichir()
        self._selectionner(rang + 1)

    def _supprimer(self) -> None:
        rang = self._rang()
        if rang is None:
            return
        del self.regles.regles[rang]
        self._rafraichir()
        if self.regles.regles:
            self._selectionner(min(rang, len(self.regles.regles) - 1))
        else:
            self._charger_selection()

    def _deplacer(self, sens: int) -> None:
        rang = self._rang()
        if rang is None or not 0 <= rang + sens < len(self.regles.regles):
            return
        r = self.regles.regles
        r[rang], r[rang + sens] = r[rang + sens], r[rang]
        self._rafraichir()
        self._selectionner(rang + sens)

    # ── Test ──
    def _tester(self, chemin: str | None = None) -> None:
        self._maj_champs()
        if not self.regles.a_appliquer:
            messagebox.showinfo("Tester", "Rien à tester : activez l'analyse, le lien ou un remplacement.",
                                parent=self)
            return
        chemin = chemin or filedialog.askopenfilename(
            parent=self, title="PPT à tester (rien n'est écrit)",
            filetypes=[("PowerPoint", "*.pptx"), ("Tous les fichiers", "*.*")])
        if not chemin:
            return
        id_erreur = id_erreur_du_nom(chemin) or ""
        try:
            edition = apercu(chemin, self.regles, valeurs_exemple(id_erreur.split("_")[0], id_erreur))
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Tester", f"PPT illisible : {exc}", parent=self)
            return
        FenetreApercu(self, os.path.basename(chemin), edition, self.regles)

    # ── Validation ──
    def _valider(self) -> None:
        self._maj_champs()
        erreurs = self.regles.erreurs()
        if erreurs:
            messagebox.showwarning("Règles PPT", "Corrigez ou désactivez :\n\n" + "\n".join(erreurs), parent=self)
            return
        self.resultat = self.regles
        self.destroy()


class FenetreApercu(tk.Toplevel):
    """Avant / après de chaque changement d'un PPT."""

    def __init__(self, parent, nom: str, edition, regles: ReglesPpt):
        super().__init__(parent)
        self.title(f"Aperçu — {nom}")
        self.configure(bg=Couleurs.FOND)
        self.geometry("820x520")
        self.transient(parent)
        self.bind("<Escape>", lambda e: self.destroy())
        n = edition.nb_remplacements
        titre = (f"🧪 {nom} — {n} remplacement(s)" if n
                 else f"🧪 {nom} — rien à changer avec ces règles")
        tk.Label(self, text=titre, bg=Couleurs.FOND, fg=Couleurs.TEXTE, font=Polices.SOUS_TITRE,
                 anchor="w").pack(fill="x", padx=16, pady=(12, 2))
        details = [f"{champ} : {statut}" for champ, statut in edition.champs.items()]
        details += [f"R{regles.regles.index(r) + 1} : {edition.comptes.get(i, 0)}"
                    for i, r in enumerate(regles.actives)]
        tk.Label(self, text=" · ".join(details), bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                 font=Polices.PETIT, anchor="w").pack(fill="x", padx=16)
        if edition.manquantes:
            tk.Label(self, text="ℹ Variables sans valeur ici : "
                     + ", ".join("{" + v + "}" for v in sorted(edition.manquantes))
                     + " — à la mise à jour, elles prennent la valeur de la colonne du fichier audit de l'ID "
                       "(un champ dont la valeur est vide n'est pas modifié).",
                     bg=Couleurs.FOND, fg=Couleurs.AMBRE, font=Polices.PETIT, anchor="w", justify="left",
                     wraplength=780).pack(fill="x", padx=16, pady=(4, 0))
        bouton(self, "Fermer", self.destroy, "discret").pack(side="bottom", anchor="e", padx=16, pady=10)
        zone = tk.Text(self, bg=Couleurs.FOND_JOURNAL, fg=Couleurs.TEXTE, font=Polices.JOURNAL, relief="flat",
                       wrap="word", bd=8)
        zone.pack(fill="both", expand=True, padx=16, pady=(8, 0))
        zone.tag_configure("diapo", foreground=Couleurs.BLEU_CLAIR, font=("Consolas", 9, "bold"))
        zone.tag_configure("avant", foreground=Couleurs.ROUGE)
        zone.tag_configure("apres", foreground=Couleurs.SUCCES)
        precedente = None
        for diapo, avant, apres in edition.changements:
            if diapo != precedente:
                zone.insert("end", f"\n── {diapo} ──\n", "diapo")
                precedente = diapo
            zone.insert("end", f"  − {avant}\n", "avant")
            zone.insert("end", f"  + {apres}\n", "apres")
        if not edition.changements:
            zone.insert("end", "\nRien à changer : les champs sont déjà à jour, introuvables, ou leur valeur est "
                               "vide ici (variables du fichier audit).")
        zone.config(state="disabled")


__all__ = ["DialogueReglesPpt", "FenetreApercu", "ANALYSE", "LIEN"]
