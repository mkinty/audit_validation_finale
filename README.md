# Audit de la Validation finale — Projet SNA

Application Tkinter qui audite, ligne par ligne, les colonnes **Audit**, **Date audit**,
**Auditeur** et **Validation finale** des fichiers audit des communes. Elle produit un
rapport (fenêtre, page HTML, classeur Excel ou CSV), puis corrige en masse les ID erreur
non valides, avec le **même moteur que complete_excel_files**.

```
<racine>/Dep<XX>/<commune>/audit_*.xlsx        (XX = 2 premiers caractères du code INSEE)
```

## Déroulé dans l'interface

1. **Dossier racine** : choisir la source.
   - `📁 Dossier local (parcourir)` : le dossier saisi ou choisi est mémorisé.
   - `🌐 Lien SharePoint (version serveur)` : collez le lien du dossier racine, puis
     cliquez sur `🔗 Se connecter`. L'audit lit alors les fichiers **sur le serveur**
     (voir « Audit depuis SharePoint »).
2. **Communes** (dès que la racine est renseignée) : `🔍 Détecter toutes les
   communes` parcourt tous les `<racine>/Dep<XX>/<commune>` (celles sans fichier
   audit sont listées mais non présélectionnées) ; `✏️ Renseigner…` accepte des
   codes INSEE (`13001 2A004`…), le dossier `Dep<XX>` étant déduit des deux
   premiers caractères. Les codes sans dossier sont signalés et ignorés.
   L'utilisateur ne choisit jamais de département.
   `🎯 ID erreur…` limite l'audit à des **ID erreur** saisis (voir « Audit de
   quelques ID erreur »).
   `🗑 Communes` vide la liste des communes, et les ID saisis qui s'y rapportaient.
   `🗑 ID erreur` oublie les ID saisis et leurs communes, pour repartir de zéro.
   `✖ Communes entières` oublie les ID mais garde leurs communes, pour les auditer en
   entier.
3. **Audit** : contrôle de chaque ligne de l'onglet **« Audit »**, journal en temps réel,
   arrêt possible. Le rapport s'ouvre en popup à la fin. `💾 HTML`, `📊 Excel` et `📑 CSV`
   l'exportent, puis proposent de l'ouvrir dans le navigateur ou dans Excel.
   Avec des ID saisis, `🛠️ Mettre à jour les N ID … saisis` les met à jour **sans
   audit préalable**, avec en option leurs PPT (`🖼 Mettre à jour les PPT`,
   `⚙️ Règles PPT`). `🧾 Lignes Excel (CSV)` exporte toutes les colonnes de leurs
   lignes, pour vérifier (voir « Mettre à jour les ID saisis — et leurs PPT »).
4. **Mise à jour** : `🛠️ Mettre à jour les N ID non valides`, depuis la fenêtre
   principale ou depuis le rapport (toutes les communes, ou seulement la commune
   sélectionnée).

La sélection (racine, communes) et les options sont conservées
d'un lancement à l'autre. Toute la fenêtre **défile** (barre à droite, molette) quand
l'écran est trop petit pour l'afficher en entier. Le journal et la liste des communes
gardent leur propre défilement.

## Audit depuis SharePoint

Une modification faite dans le dossier OneDrive local peut ne jamais arriver sur
SharePoint : conflit de synchronisation, copie « -NOMDUPC », envoi en échec. Auditer
le dossier local montrerait alors un état que personne d'autre ne voit. Avec la source
**Lien SharePoint**, l'audit lit ce que contient réellement le serveur.

**Liens acceptés** : l'adresse du dossier ouvert dans le navigateur (barre d'adresse, y
compris `…/Forms/AllItems.aspx?id=…`), un lien de partage `…/:f:/r/sites/…` ou un
chemin `\\…@SSL\DavWWWRoot\…`. Un lien de partage opaque (`…/:f:/s/…/EaBc…`) ne
contient pas le chemin du dossier : il est refusé, avec la marche à suivre.

### Se connecter avec le navigateur (accès principal)

1. Collez le lien du dossier racine puis cliquez sur `🔗 Se connecter`.
2. Une fenêtre **Microsoft Edge** s'ouvre sur le dossier (Google Chrome si Edge est
   absent). Identifiez-vous normalement : compte professionnel, MFA… Cochez
   « Rester connecté ».
3. Dès que SharePoint vous ouvre le dossier, la fenêtre se ferme et l'outil est connecté
   (« SharePoint — connexion par le navigateur »).

L'outil interroge ensuite l'**API SharePoint** du site **avec votre identité** : liste des
`Dep<XX>/<commune>`, présence des `audit_*.xlsx` et copies de conflit, puis
téléchargement de chaque fichier audité. C'est la version du serveur, sans WebDAV, sans
synchronisation et sans Excel, et plusieurs fichiers sont lus à la fois.

- **Profil dédié** : Edge tourne sur un profil réservé à l'outil
  (`%LOCALAPPDATA%\AuditValidationFinale\navigateur`), jamais sur le vôtre.
- **Ce qui est conservé** : l'outil n'enregistre ni mot de passe ni cookie. La session
  reste dans ce profil, chiffrée par Windows.
- **Connexions suivantes** : au lancement de l'outil, ou au clic suivant sur « Se
  connecter », la connexion se refait **sans fenêtre** tant que la session SharePoint est
  valide.
- **Communication avec Edge** : elle passe par son protocole de débogage, ouvert
  uniquement en local (127.0.0.1).
- **Rapidité de la connexion** (mêmes corrections que dispatch_data_by_id, mesurées sur
  ce poste, en lecture seule) :
  - *Lanceur d'Edge détaché.* Le lanceur d'Edge rend la main aussitôt (code 0) et le
    navigateur tourne dans un autre processus. L'outil prenait cela pour un échec :
    fermeture des Edge du profil par PowerShell (3,3 s), relance, nouvel échec, et un Edge
    invisible laissé ouvert. Le navigateur est désormais suivi par son port de débogage :
    démarrage en 1,5 s.
  - *Edge de l'outil resté ouvert* (arrêt brutal) : il est fermé par son port de débogage
    en une fraction de seconde, sans PowerShell.
  - *Session expirée.* Quand la page reste sur la page d'identification de l'entreprise,
    la vérification sans fenêtre s'arrête au bout de 4 s au lieu de 15 s, et la fenêtre de
    connexion s'ouvre plus tôt.
  - *Pendant l'identification,* l'API n'est appelée que si le navigateur a un cookie de
    session SharePoint ou affiche une page SharePoint. Chaque essai dure 15 s au plus.
  - *Une fois connecté en direct,* le navigateur invisible se ferme en arrière-plan,
    au lieu de bloquer environ 4 s.
  - *En passant par le navigateur,* l'onglet SharePoint est mémorisé 30 s : chaque
    requête ne relit plus la liste des onglets.
- **Poste d'entreprise : passage par le navigateur.** Sur certains postes, Edge est
  connecté à SharePoint (souvent automatiquement), mais l'outil ne l'atteint pas
  directement : proxy à configuration automatique (PAC), inspection SSL, ou session liée
  au réseau du navigateur. Avant, l'outil restait bloqué sur « 🔑 identifiez-vous… ».
  Désormais :
  - la cause est dite dans le journal (« ⚠ SharePoint injoignable directement par
    l'outil : … ») ;
  - l'outil fait faire ses appels à l'API **par la page SharePoint ouverte dans Edge**,
    donc avec le même réseau, le même proxy et la même session que vous. Le journal
    indique « 🌐 … essai en passant par le navigateur », puis « ✅ … l'outil passe par
    le navigateur ».

  Edge reste alors ouvert, réduit (ou invisible si la session a été retrouvée sans
  fenêtre), tant que l'outil tourne : **ne fermez pas sa fenêtre**. Si vous la fermez,
  cliquez de nouveau sur « Se connecter ». Rien n'est contourné : c'est votre page
  SharePoint qui appelle l'API de son propre site.
- **`🔄 Reconnecter`** (le bouton prend ce nom une fois connecté) : si la session est
  toujours valide, elle est reprise aussitôt, sans navigateur. Sinon (session expirée,
  fenêtre du navigateur fermée), le navigateur gardé ouvert est d'abord fermé, puis la
  connexion est refaite. Si le profil de l'outil est encore tenu par un Edge resté
  ouvert, par exemple après un arrêt brutal de l'outil, cet Edge est fermé
  automatiquement. Seuls les Edge lancés sur le profil réservé à l'outil sont concernés,
  jamais vos propres fenêtres. Fini l'erreur « le navigateur s'est arrêté au démarrage ».
- `🚪 Oublier` efface la session et le profil, pour changer de compte par exemple. Il
  ferme aussi le navigateur gardé ouvert.
- **Session expirée pendant un audit** : les communes concernées sont signalées en
  erreur. Il suffit de cliquer de nouveau sur « Se connecter ».
- **« Téléchargement interdit depuis cet appareil »** : c'est l'**accès conditionnel** de
  l'organisation (code SharePoint `conditionalAccessPolicyEnforced`). Sur un poste
  **non géré**, ni joint ni enregistré dans l'annuaire de l'entreprise (`dsregcmd /status`
  → `AzureAdJoined : NO`, `WorkplaceJoined : NO`), SharePoint laisse lister les dossiers
  mais refuse le contenu des fichiers. L'outil le signale par un message unique et
  s'arrête dès le premier refus. Il ne **contourne pas** cette règle de sécurité. Solutions :
  - utiliser un poste de l'entreprise ;
  - faire enregistrer ce poste par le service informatique, ou autoriser cet usage ;
  - auditer une copie locale des fichiers.

**Mise à jour, avec la même connexion** : pas d'Excel ni d'autre identification.
L'option « Écrire via Excel » ne s'applique pas dans ce mode. Pour chaque commune :

1. la version serveur du fichier est téléchargée, avec son numéro de version (ETag) ;
2. les règles sont appliquées par le **moteur de complete_excel_files** (écriture
   openpyxl : conditions, retrait des filtres, reprise de la mise en forme, vraies
   dates) ;
3. le fichier est renvoyé **seulement s'il est encore à cette version** (`If-Match`).
   Si quelqu'un l'a enregistré entre-temps, l'outil repart de sa version : la
   modification du collègue est conservée et la vôtre appliquée par-dessus, jamais
   écrasée ;
4. le fichier est relu sur le serveur pour vérifier que les valeurs sont en place.
   Sinon les ID rejoignent « ID en attente ».

Un fichier extrait ou verrouillé (ouvert en co-édition) est signalé « verrouillé » :
rien n'est écrit et ses ID sont mis en attente. SharePoint garde l'historique des
versions : chaque mise à jour en crée une nouvelle, que l'on peut restaurer. La
**simulation** compte les modifications sur une copie téléchargée de la version serveur.

### Accès de repli (sans navigateur)

Si ni Edge ni Chrome ne sont installés, `🔗 Se connecter` cherche, dans l'ordre :

| Mode | Comment | Conditions |
|---|---|---|
| **Accès direct (WebDAV)** | Le lien devient un chemin réseau `\\hôte@SSL\DavWWWRoot\…`, comme « Afficher dans l'Explorateur de fichiers » de SharePoint. Détection des communes et lecture des fichiers se font **directement sur le serveur**, exactement comme pour un dossier local. | Service Windows **WebClient** démarré ; session Microsoft 365 ouverte sur le poste (se connecter une fois à SharePoint dans Edge en cochant « Rester connecté »). |
| **Via Excel, bibliothèque synchronisée** (1er repli) | Les communes sont listées depuis la bibliothèque **synchronisée par OneDrive**. Chaque `audit_*.xlsx` est ensuite **ouvert par son adresse SharePoint** dans l'instance Excel dédiée (lecture seule, compte Office), copié dans un dossier temporaire puis lu. Le contenu audité est donc celui du serveur. | Bibliothèque synchronisée sur le poste ; Excel installé. Plus lent : une ouverture Excel par commune. |
| **Via Excel, sans synchronisation** (2e repli) | Le dossier ne peut pas être parcouru : on renseigne les communes (`✏️`) ou les ID erreur (`🎯`), et « Détecter toutes les communes » est désactivé. Le fichier de chaque commune est ouvert à l'adresse `<lien>/Dep<XX>/<commune>/audit_<commune>.xlsx`. Une adresse vide donne « Fichier introuvable ». Les copies de conflit ne sont pas détectables dans ce mode. | Excel installé. |

**Erreur 224 « Accès refusé… sites approuvés »** (accès de repli) : Windows n'a pas de session
SharePoint pour l'accès direct. Depuis la fin d'Internet Explorer, Edge ne lui transmet
plus la connexion. L'outil passe alors à un repli et affiche la cause. Pour rétablir
l'accès direct, ouvrez le dossier dans SharePoint avec Edge puis cliquez sur « Afficher
dans l'Explorateur de fichiers ».

**Connexion Microsoft 365** : si Office demande de se connecter au compte professionnel
(fenêtre « Se connecter »), l'outil le détecte en quelques secondes. Une fenêtre Excel
**visible** s'ouvre alors : connectez-vous une fois, puis le traitement reprend, en audit
comme en mise à jour. Office mémorise la connexion pour les fois suivantes. Avant, une
instance Excel invisible restait bloquée sur cette fenêtre jusqu'au délai anti-blocage.

Le mode obtenu s'affiche sous le lien et figure dans le journal et dans tous les
rapports (« Source : SharePoint — … »). En mode Excel, l'adresse SharePoint de chaque
fichier est celle affichée dans le rapport. La connexion se refait automatiquement,
sans fenêtre, au lancement suivant.

**Mise à jour** : en source SharePoint, elle passe **toujours** par Excel (co-édition),
même si « Écrire via Excel » est décoché, et ne réécrit jamais directement un fichier
sur le serveur. Via une bibliothèque synchronisée, Excel est ouvert même si la copie
locale ne contient pas l'ID, puisqu'elle peut différer du serveur. Une mise à jour est
refusée si le rapport a été produit sur une autre source que celle choisie à l'étape 1.

**Limite** : en mode via Excel, la **simulation** compte les modifications sur la copie
locale synchronisée, pas sur le serveur.

## Listes longues : saisie, fichier, réactivité

`✏️ Renseigner…` (codes INSEE) et `🎯 ID erreur…` acceptent un texte collé de **n'importe
quelle longueur**, ou **📄 Charger un fichier…** :

| Fichier | Lecture |
|---|---|
| `.txt` | un code par ligne, ou séparés par espaces, virgules ou points-virgules |
| `.csv` | séparateur détecté (`;`, `,`, tabulation), encodage UTF-8 ou Windows |
| `.xlsx` / `.xlsm` | toutes les feuilles |

**Colonne cherchée** dans un CSV ou un classeur, par son en-tête : casse, espaces, accents
et `_` ignorés, dans les 20 premières lignes.
- Pour les communes : « INSEE », « Code INSEE », « Code commune », « Commune »…
- Pour les ID : « ID erreur », « ID_erreur », « Identifiant »…

Sans colonne reconnue, tout le fichier est lu : les codes sont extraits par le même motif
que la saisie. Un code INSEE devenu nombre dans Excel retrouve son zéro de tête
(`4006` → `04006`). Les valeurs chargées s'affichent dans la zone de saisie, avec leur
origine, avant validation. Les doublons sont retirés.

**L'interface ne se fige jamais.** Tout ce qui peut attendre le réseau se fait en
arrière-plan, avec le journal à jour :
- la connexion ;
- la détection des communes ;
- la vérification des communes ou des ID saisis ;
- le rechargement de la sélection après la connexion ou au lancement.

En connexion navigateur, comme dans dispatch_data_by_id :
- **jusqu'à 40 communes** à vérifier, leur dossier `Dep<XX>/<commune>` est interrogé
  directement (en parallèle), sans parcourir toute la racine ;
- **au-delà**, l'arborescence `Dep*/<commune>` est obtenue par un **scan unique** (une
  requête par `Dep<XX>`, en parallèle) et gardée en mémoire 10 minutes. Vérifier ensuite
  des centaines de codes collés ne coûte aucune requête.

« 🔍 Détecter » refait toujours le scan.

Mesuré sur un vrai SharePoint de 4 022 communes et 48 départements :

| Action | Durée | Avant |
|---|---|---|
| Scan des communes | 6,6 s | — |
| Vérification de 320 codes collés | 0,1 s | plus de 18 s d'interface figée |
| Vérification de 640 ID collés | moins de 0,1 s | — |

Le plus long blocage de l'interface mesuré est de 0,13 s.

## Audit de quelques ID erreur

`🎯 ID erreur…` (étape 2) audite seulement les ID erreur collés, au lieu des communes
entières. **`🆔 ID imm…`** fait de même avec des ID imm. Leur commune est donnée par leur
code INSEE, et deux formes sont reconnues, mélangeables dans une même saisie :

| Forme | Exemple | Code INSEE |
|---|---|---|
| `ID-<INSEE><numéro>` | `ID-58006000005V`, `ID-2B030000006D` | les **5 caractères après « ID- »** : `58006`, `2B030` |
| `IMB/<INSEE>/<…>` | `IMB/04112/X/04L6` | entre le **1er et le 2e « / »** : `04112` |

Les minuscules sont acceptées et un en-tête « ID imm » collé avec les valeurs est ignoré.

**Code INSEE lu dans le fichier importé.** Quand le fichier chargé (`📂`, .xlsx ou .csv)
a une colonne INSEE à côté de la colonne ID imm, la commune de chaque ID est prise
**sur sa ligne**, sans découper l'ID. Cela retrouve les ID dont le code ne correspond
pas à leur commune réelle, et accepte un ID de format inconnu dès que son INSEE est fourni.

- **En-têtes reconnus**, sans tenir compte de la casse, des accents, des espaces et des « _ » :
  - pour l'ID : « ID imm », « id_IMM », « Id immeuble », « ID imm (IPE) »… ;
  - pour l'INSEE : « INSEE », « Code INSEE », « code_insee », « Insee_Com », « CODGEO »,
    « Commune »…
  - L'en-tête peut se trouver sur n'importe quelle feuille, sous quelques lignes de titre.
- **Plusieurs colonnes candidates** : celle qui donne le plus de codes valides est retenue.
  Une colonne « Commune » contenant des noms est donc écartée.
- **Codes INSEE normalisés** : `4112` devient `04112` (zéro perdu par Excel), `2a004`
  devient `2A004`, et `13001.0` devient `13001`.
- **Repli** : une ligne sans INSEE garde le code tiré de son ID.
- **Écarts** : si l'INSEE du fichier diffère de celui de l'ID, le journal le signale
  (« code INSEE lu dans le fichier pour N ID imm, dont M différent(s) de celui de l'ID »).
- **Saisie** : les valeurs apparaissent sous la forme `ID <tab> INSEE`. On peut aussi coller
  directement deux colonnes d'Excel. Elles sont mémorisées telles quelles et retrouvées
  au lancement.
Un ID imm mal formé (`ID-58`, `IMB/0411/X/1`, `IMB/04112`) n'est pas ignoré en silence :
il est signalé à la saisie et listé dans `📝 ID non audités (.txt)` (« format non
reconnu »). Un ID imm absent du fichier de sa commune est signalé, car il peut se trouver
dans le fichier d'une autre commune. Le diagnostic (ID proche, longueur inhabituelle)
compare un ID `IMB/…` aux seuls `IMB/…` du fichier, et un `ID-…` aux seuls `ID-…`. Si le
fichier n'emploie que l'autre forme, c'est indiqué (« aucun ID imm au format… »). Dans les deux cas, seules les lignes saisies
sont auditées puis mises à jour, par leur ID imm. On les colle séparés par des espaces, des virgules ou des retours à la ligne :
`13001_2, 13001_15  2a004_1`.

- La commune, et donc le dossier `<racine>/Dep<XX>/<commune>`, est déduite du code INSEE
  en préfixe, comme dans complete_excel_files (`sna.services.identifiants`). Les communes
  concernées sont listées et sélectionnées.
- Seules les lignes de ces ID sont contrôlées, toutes leurs lignes en cas de doublon.
  Les indicateurs, le détail et les exports ne portent que sur elles.
- Un ID **absent de son fichier** est signalé : avertissement sur la commune, ligne
  « ID introuvable » dans les exports CSV et Excel, et liste dans le bilan.
- Sont aussi signalés : un ID dont la commune n'a pas de dossier, et un code INSEE saisi
  sans numéro (`13002`). Ils sont ignorés. Le message propose de les **exporter en .txt**.
- **Aucune limite** au nombre d'ID saisis ou chargés : seules la mémoire et la durée de
  l'audit comptent. Des dizaines de milliers d'ID passent sans problème.
- `📝 ID non audités (.txt)` (étape 3, et pied de la fenêtre du rapport) exporte **tous**
  les ID saisis qui n'ont pas été audités, une section par raison : commune sans dossier,
  code sans numéro, fichier de la commune illisible, ID absent du fichier de sa commune.
  Une ligne par ID : `ID <tab> commune <tab> précision <tab> fichier`. Le fichier se colle
  dans Excel, ou dans la saisie des ID pour relancer une recherche (les titres ne
  contiennent aucun ID).
- **Diagnostic des ID introuvables.** Pour chaque ID absent du fichier de sa commune, la
  précision (dans le .txt, les exports CSV/Excel et le résumé « 🔬 » du journal) dit pourquoi :
  - *trouvé dans le fichier d'une autre commune* (parmi les communes auditées), avec la ligne ;
  - *présent dans la colonne « ID erreur »* (ou « ID imm »), pas dans la bonne colonne ;
  - *ID imm proche dans le fichier* : un seul caractère diffère, donc faute de frappe probable ;
  - *longueur inhabituelle* : ID imm tronqué ou mal saisi ;
  - sinon *absent des N lignes du fichier*.

  Les deux tests « proche » et « longueur » ne portent que sur les ID imm : pour les ID
  erreur, `13001_9` et `13001_99` sont tous deux légitimes.
- Le **périmètre** (« 🎯 Audit limité à N ID erreur saisi(s) — K introuvable(s) ») figure
  sous la liste des communes, dans le journal, la fenêtre du rapport, le HTML et la
  synthèse Excel.
- La mise à jour ne touche que les ID saisis non valides. Le ré-audit qui la suit reste
  limité aux mêmes ID.
- Les ID saisis sont mémorisés d'un lancement à l'autre. `✖ Communes entières`,
  `🔍 Détecter toutes les communes` ou `✏️ Renseigner…` reviennent à l'audit des
  communes entières.

Cela fonctionne aussi en source SharePoint.

## Mettre à jour les ID saisis — et leurs PPT

À côté de `▶ Lancer l'audit`, `🛠️ Mettre à jour les N ID imm saisis` (ou `… ID erreur
saisis`) met à jour **directement** les ID renseignés par `🆔 ID imm…` ou `🎯 ID erreur…`
(communes sélectionnées), **sans audit préalable**. Le processus et les règles sont
ceux de `🛠️ Mettre à jour les ID non valides` (étape 4) :
- mêmes règles (`⚙️ Réglage des valeurs`, « Date audit » = date du jour) ;
- mêmes options : simulation, écriture via Excel, ré-audit ;
- même écriture ligne par ligne, en co-édition ou par l'API SharePoint ;
- mêmes refus expliqués et même liste « ID en attente ».

Les lignes visées dépendent du type d'ID saisi :
- **ID imm** : seule la ligne de chaque ID imm (colonne « ID imm ») ;
- **ID erreur** : **toutes** les lignes de chaque ID erreur (colonne « ID erreur »).

La confirmation le rappelle, et une ligne sous les boutons dit ce qui sera fait.

### PPT d'analyse (`🖼 Mettre à jour les PPT`)

Cochée, cette case met aussi à jour, après l'Excel, le PPT de chaque ID dont la ligne a
été mise à jour :

- **Quel PPT** : celui dont le nom se termine par `_<ID erreur>.pptx`
  (`cas_analyse_13001_5.pptx`). On le cherche dans le dossier de la commune
  `<racine>/Dep<XX>/<commune>`, sous-dossiers compris (`Analyse`…).
  - La casse est ignorée.
  - Il n'y a aucune approximation : `cas_analyse_13001_50.pptx`, `…_13001_05.pptx` et
    `… (1).pptx` ne sont pas le PPT de l'ID erreur 13001_5.
  - Pour un ID imm, l'ID erreur est lu dans le fichier audit, sur la même ligne.
  - Plusieurs ID imm du même ID erreur se partagent un seul PPT, traité une fois.
- **Quoi** : les deux champs de la diapositive d'analyse, remplis **comme `bp_app`**
  (`⚙️ Règles PPT`, onglet « Analyse & Lien Street View ») :
  - **Analyse** : le texte de la zone d'analyse est remplacé par la nouvelle valeur.
    Plusieurs lignes donnent plusieurs paragraphes, avec la mise en forme de la zone.
    La zone est trouvée sur la diapositive qui porte le libellé « Analyses: » :
    1. la zone qui contient exactement « Analyse » (template `bp_app` vierge) ;
    2. sinon la zone déjà écrite (hors libellés du template) ;
    3. sinon la zone vide juste avant « Lien Street View : » (PPT IA), puis
       « Rectangle 8 ».
  - **Lien Street View** : ce qui suit « Lien Street View : » est remplacé par le nouveau
    lien. Si le lien est un lien hypertexte (« Voir »), son adresse est aussi changée.
  - Seules les diapositives **de la présentation** sont remplies : les diapositives de
    template orphelines (`{{JUSTIFICATION}}`) de certains PPT IA restent intactes.
  - Par défaut, le lien vaut `{Lien Street View}` : la colonne du fichier audit. Comme
    `bp_app`, une cellule qui porte un lien hypertexte vaut **l'adresse du lien**, pas le
    texte affiché.
  - Un champ dont la valeur est **vide pour un ID** (cellule vide, colonne absente) n'est
    **pas modifié**, et c'est signalé au journal. Le texte `{Lien Street View}` n'est
    jamais écrit tel quel dans un PPT.
  - Facultatif (onglet « Autres remplacements ») : des remplacements libres, appliqués
    ensuite à chaque ligne de texte. Il y a trois façons de chercher :
    - `contient` : le texte trouvé est remplacé, le reste de la ligne est gardé
      (`IPE OK` → `IPE KO`) ;
    - `ligne commençant par` : toute la ligne est remplacée ;
    - `expression régulière` : `\1`, `\2`… reprennent les groupes.
- **Variables** des nouvelles valeurs, insérables d'un clic dans le dernier champ utilisé :
  - `{date}` : date du jour ;
  - `{commune}` ;
  - `{id_erreur}` ;
  - `{id_imm}` ;
  - `{<nom de colonne>}` : valeur de cette colonne du fichier audit, **après** la mise à
    jour de l'Excel (`{Remarque}`, `{Lien Street View}`, `{Audit}`, `{Adresse}`…). C'est
    la première ligne de l'ID erreur qui est lue.

  Une variable inconnue est signalée au journal.
- `🧪 Tester sur un PPT…` (dans la fenêtre des règles) montre, pour un PPT choisi, chaque
  champ et ligne **avant / après**, sans rien écrire.
- **Écriture** : seuls les textes concernés changent. Un remplacement fait dans un seul
  fragment de texte garde sa mise en forme. Sinon, la ligne prend la mise en forme de son
  premier fragment. Selon l'emplacement du PPT :
  - **Dossier local** : un PPT ouvert dans PowerPoint (fichier `~$`) est laissé intact,
    et la raison est donnée au journal.
  - **SharePoint, connexion par le navigateur** : le PPT est envoyé seulement si personne
    ne l'a enregistré entre-temps (sinon il est relu, puis renvoyé). Un PPT extrait ou
    ouvert est laissé intact.
  - **SharePoint, accès par adresse** : le dossier ne se parcourt pas, donc les PPT ne
    peuvent pas être trouvés.
- En **simulation**, les remplacements sont comptés et rien n'est écrit. Un champ déjà
  à jour ne change plus rien : un PPT déjà à jour est compté « sans texte à remplacer ».
  Une zone « Analyse » ou une ligne « Lien Street View : » introuvable est signalée au
  journal.

Les règles et la case sont conservées dans `config_audit_vf.json` (`regles_ppt`,
`maj_ppt`). La case cochée sans champ ni remplacement actif, ou avec un champ actif sans valeur,
est refusée, avec une explication.
Sans aucune règle Excel active, seuls les PPT sont mis à jour.

### Vérifier : `🧾 Lignes Excel (CSV)`

Ce bouton exporte, pour les ID saisis, **toutes les colonnes et toutes les valeurs** de
leurs lignes dans les fichiers audit, lues sur la source (version serveur pour
SharePoint).
- Le fichier est en CSV `;`, UTF-8, et s'ouvre directement dans Excel.
- Ses colonnes sont `Commune`, `Fichier audit`, `Ligne Excel`, `ID saisi` et `Statut`,
  puis toutes les colonnes de l'onglet « Audit ».
- Un ID absent ou un fichier illisible a sa propre ligne, avec la raison dans `Statut`.

Lancez-le avant puis après une mise à jour pour comparer les valeurs.

## Exporter les PPT des ID saisis (un PPT par département)

`📦 Exporter les N PPT` (étape 3) concatène les PPT d'analyse des ID saisis avec
`🎯 ID erreur…` (ou `🆔 ID imm…` : l'ID erreur est alors lu dans le fichier audit). On choisit un
dossier de destination, et un fichier est créé **par département** :

```
<dossier choisi>/Dep04/cas_analyse_04.pptx   ← les PPT de tous les ID erreur du 04, bout à bout
<dossier choisi>/Dep13/cas_analyse_13.pptx
```

- **PPT d'un ID erreur** : `cas_analyse_<ID erreur>.pptx`, cherché dans
  `<racine>/Dep<XX>/<INSEE>/Analyse`, puis dans les autres sous-dossiers de la commune.
  Celui de « Analyse », puis le nom exact, est préféré. S'il reste plusieurs PPT à égalité,
  aucun n'est pris et l'ID est signalé comme ambigu.
- **Ordre** : par commune, puis par numéro d'ID (`04112_2` avant `04112_10`). Chaque ID erreur
  forme une **section** du PPT, à son nom, ce qui permet de s'y retrouver dans PowerPoint.
- **Encart ajouté à chaque PPT** (sur sa 1re diapositive), à partir du fichier
  `audit_<insee>` de la commune, lu pendant que les dossiers sont parcourus :
  - les colonnes « Remarque », « Analyse nombre de Logement » et « Analyse log cible (si IPE
    OK, SNA OK, mettre vide) » de l'ID erreur, sous la forme « nom de la colonne: valeur »
    (exemple : `Remarque: 1 BAL visible`). Les en-têtes sont reconnus sans tenir compte de la
    casse, des accents ou des espaces. Si l'ID erreur a plusieurs lignes, leurs valeurs
    différentes sont jointes par « / » ;
  - **lien sharepoint ppt** : un clic ouvre le PPT de l'ID erreur sur SharePoint. L'adresse
    vient de la colonne « Lien vers le .ppt ». Si la colonne est vide, le lien est reconstruit
    (`…/audit_SNA/Dep<XX>/<insee>/Analyse/cas_analyse_<ID erreur>.pptx?web=1`) et le journal
    le signale ;
  - **lien sharepoint vers audit_<insee>** : un clic ouvre le fichier audit sur SharePoint
    (`https://<hôte>/:p:/r/<…>/audit_SNA/Dep<XX>/<insee>/audit_<insee>.xlsx?web=1`, même
    préfixe `:p:` que les liens de l'équipe).
  - Un lien de la colonne « Lien vers le .ppt » qui désigne le PPT d'un **autre** ID (cellule
    copiée d'une autre ligne) est écarté, et le lien est reconstruit.
  - Le dossier audit_SNA de SharePoint est d'abord tiré des liens de la colonne « Lien vers
    le .ppt ». Sinon c'est l'adresse de la connexion, sous toutes ses formes : lien direct,
    lien de partage `/:f:/r/…`, ou vue de bibliothèque `…/Forms/AllItems.aspx?id=…` (le dossier
    est alors lu dans `id=`). À défaut, c'est
    `https://globaltelko.sharepoint.com/sites/SwapAdresse/Documents partages/Etude Cible/audit_SNA`.
  - **Placement** : dans l'espace libre, sous les textes de gauche et au-dessus de l'image,
    ou sous l'image s'il n'y a pas la place. La taille du texte (9 à 6 points) est choisie
    pour que tout tienne. Le PPT d'origine n'est pas modifié : l'encart est ajouté pendant
    la concaténation.
- **Fidélité** : la concaténation se fait sans PowerPoint, directement dans le fichier.
  - Les diapositives gardent leur disposition, leurs images, leurs liens et leurs notes.
  - Le modèle commun n'est stocké qu'une fois, ainsi que les images identiques : 1 000 PPT
    de 2 Mo donnent un fichier d'environ 11 Mo.
  - Un PPT d'un autre modèle apporte son propre masque.
  - Les commentaires ne sont pas repris.
- **Lecture seule** : les PPT d'origine (local ou SharePoint) ne sont jamais modifiés.
- **Rapidité** : les dossiers des communes sont listés en parallèle, et jusqu'à 4
  départements sont traités en même temps. Dans chaque département, 8 PPT sont lus à la
  fois (4 par l'API SharePoint). Mesuré en local : 1 000 PPT réels en 1,8 s, et en 3 s avec
  l'encart (lecture du fichier audit comprise).
- Les fichiers d'un export précédent sont remplacés, **après confirmation**. Un département
  sans aucun PPT trouvé ne crée pas de dossier.
- Le journal liste les ID sans PPT exporté, regroupés par raison : PPT absent, ambigu,
  illisible, ou téléchargement interdit par l'organisation.

## Identifiant des lignes : l'ID imm

Un **ID erreur** peut couvrir plusieurs logements, donc plusieurs lignes : dans les fichiers
réels, 102 ID erreur sont répartis sur 304 lignes, et `38071_146` en couvre 5. Seule la
colonne **« ID imm »** est unique par ligne. L'outil l'utilise donc partout comme
identifiant :

- les ID **copiés** (boutons `📋`, double-clic, Ctrl+C) sont des ID imm ;
- la **mise à jour** cible les lignes par leur ID imm : seule la ligne non valide est
  réécrite, jamais un autre logement du même ID erreur déjà validé ;
- les comptes « ID » du rapport et la liste « Tous les ID imm non valides » portent sur
  les ID imm ;
- dans le détail et les exports, la colonne « ID imm » est placée **avant** « ID erreur ».

La colonne « ID imm » est **obligatoire** : sans elle, la commune passe en « Erreur de
lecture ». L'audit signale aussi ces cas :

| Cas | Effet |
|---|---|
| ID imm en double (erreur de saisie) | avertissement ; la mise à jour modifie chacune de ses lignes |
| ligne sans ID imm | ligne non valide (critère « ID imm renseigné »), jamais copiée ni mise à jour |
| ID imm au code d'une autre commune (ex. `ID-3803300000FS` dans le fichier de 38074) | avertissement : à saisir via sa commune réelle |

Les libellés des colonnes « ID imm » et « ID erreur » se règlent dans
`⚙️ Colonnes auditées`.

## Règle d'audit

Chaque **ligne** portant un ID erreur est contrôlée sur quatre critères :

| Colonne | Critère (par défaut) |
|---|---|
| `Audit` | égale à `OK` ou `KO` |
| `Date audit` | renseignée et lisible comme une date, **même saisie en texte** |
| `Auditeur` | renseignée |
| `Validation finale` | égale à `OK` |

Une ligne qui respecte les quatre critères est **validée**. Sinon elle est **non valide**,
avec un motif pour chaque critère non respecté (ex. `Validation finale « Validé » ≠ OK`,
`Date audit « à faire » n'est pas une date`).

- Les valeurs sont comparées sans tenir compte de la casse ni des espaces autour :
  `ok`, ` OK ` valent `OK`. Une cellule faite d'espaces est vide.
- **Dates acceptées** : les vraies dates Excel, et les textes `12/03/2026`, `12-03-2026`,
  `12.03.2026`, `12/03/26`, `2026-03-12` (éventuellement avec une heure), `12 mars 2026`,
  `1er mars 2026`, `12 sept. 2026`, ainsi qu'un numéro de série Excel. Une date
  impossible (`31/02/2026`) est refusée.
- **ID erreur** : un ID peut apparaître sur plusieurs lignes. Il est validé si toutes ses
  lignes le sont, et non valide dès qu'une de ses lignes ne l'est pas. C'est cet ID qui
  est copié et mis à jour (toutes ses lignes).
- Une ligne sans ID erreur est ignorée.

Les ID sont comparés sous forme normalisée (espaces retirés, majuscules), comme
dans complete_excel_files : un ID audité est toujours retrouvé par la mise à jour.

États d'une commune : **Complète** (toutes ses lignes validées), **À corriger**,
**Aucun ID erreur**, **Fichier introuvable** (pas d'`audit_*.xlsx`) et **Erreur de lecture**.
Une erreur de lecture vient d'un onglet « Audit » absent, d'un fichier illisible, ou d'une
colonne contrôlée absente : les cinq colonnes sont obligatoires. Une **copie de conflit**
OneDrive/SharePoint (deuxième `audit_*.xlsx`) est signalée dès l'audit, car la mise à
jour la refusera.

`⚙️ Colonnes auditées` règle les libellés des colonnes, les **valeurs acceptées** pour
Audit et Validation finale (ex. `OK, KO` ; `OK, Validé`), la ligne d'en-tête et la
colonne des ID erreur. La colonne ID et la ligne d'en-tête sont partagées avec les
règles de mise à jour.

## Rapport

Mêmes informations dans la popup et dans le HTML :

- indicateurs : communes (complètes / à corriger / en échec), ID erreur (non valides /
  validés), lignes validées et lignes non valides (avec pourcentages), barre de répartition ;
- **motifs de non-validité** : nombre de lignes par critère non respecté ;
- synthèse par département (HTML) ;
- tableau des communes : ID, lignes, validées, non valides, taux, état ; tri par
  colonne, recherche (commune ou ID erreur), filtre par état ;
- détail d'une commune : une ligne par ligne du fichier, avec ID erreur, n° de ligne,
  statut, Audit, Date audit, Auditeur, **Validation finale** et **motifs**.

**Colonnes du détail après une mise à jour** : le ré-audit qui suit une mise à jour
(de toutes les communes, d'une commune ou des ID saisis) lit en plus les colonnes
écrites par ses règles actives. Le détail des lignes (popup, exports HTML, Excel et
CSV) affiche alors **ces colonnes**, dans l'ordre des règles et avec les valeurs
relues pour chaque ID imm, à la place de Audit / Date audit / Auditeur / Validation
finale. Exemple : des règles qui écrivent « Analyse nombre de Logement » et « Remarque »
donnent les colonnes « Analyse nombre de Logement » et « Remarque ».
- La colonne d'une règle absente du fichier est signalée (⚠), sans faire échouer la
  lecture.
- « — » marque une valeur non lue, par exemple pour une commune qui n'a pas été
  ré-auditée.
- Un nouvel audit revient aux quatre colonnes contrôlées.
- Statut et motifs restent ceux des quatre critères.
- Il faut cocher « 🔁 Ré-auditer après mise à jour » (sans ré-audit, rien n'est relu).

**Afficher aussi les validées** : comme dans audit_ppts, le détail d'une commune ne
montre par défaut que ses lignes non valides. Cette case à cocher y ajoute les lignes
validées (✅, en vert). Elle est au-dessus du détail dans la popup, et dans la barre
d'outils des communes dans le HTML. La copie vise toujours les ID non valides, sauf la
copie des lignes sélectionnées dans le détail.

**Copie en un clic** (séparateur au choix : un par ligne, virgule,
point-virgule, espace) :

| Où | Quoi |
|---|---|
| HTML · bouton `📋 Copier (n)` d'une commune | ses ID non valides |
| HTML · clic sur un ID | cet ID |
| HTML · `📋 Copier les ID non valides affichés (n)` | ID non valides des communes **affichées** (filtre et recherche respectés) |
| HTML · section « Tous les ID imm non valides » · `📋 Copier tout` | tous les ID imm non valides du rapport |
| Popup · `📋 Copier les ID non valides (n)` | ID non valides de la commune sélectionnée |
| Popup · `📋 Copier les ID non valides affichés (n)` | ID non valides des communes affichées |
| Popup · double-clic / Ctrl+C dans le détail | ID des lignes sélectionnées (une fois chacun) |

Le HTML est un fichier unique sans dépendance externe, lisible sans JavaScript,
en thème clair ou sombre (selon le système, bouton `◐ Thème` pour basculer),
imprimable (détails dépliés, toutes les lignes).

### Exports Excel et CSV

| Format | Contenu |
|---|---|
| `📊 Excel` (.xlsx) | onglets **Synthèse** (indicateurs, critères, motifs, départements), **Communes**, **Lignes** (une par ligne auditée : ID imm, ID erreur, statut, 4 colonnes, motifs, fichier) et **ID imm non valides** (un ID imm par ligne, avec ses ID erreur, ses lignes fautives et ses motifs). En-têtes figés, filtres automatiques, statuts colorés. |
| `📑 CSV` | une ligne par ligne auditée (plus une par commune non auditée), mêmes colonnes que l'onglet « Lignes ». Séparateur `;` et UTF-8 avec BOM, comme audit_ppts : il s'ouvre directement dans Excel, accents compris. |

Les valeurs sont exportées telles que lues, sans réinterprétation.

**Codes INSEE.** Un code commune a toujours 5 caractères dans les exports.
- Un code de 4 chiffres, dont le zéro de tête s'est perdu (« 4142 »), est complété
  en « 04142 », et son département suit (Dep04).
- Dans les CSV (rapport et `🧾 Lignes Excel`), un code à zéro de tête est écrit
  `="04142"`. Excel l'affiche alors « 04142 », en texte, au lieu de le convertir en
  nombre 4142 à l'ouverture.
- La même protection s'applique à toute valeur numérique à zéro de tête, et aux nombres
  de plus de 15 chiffres, qu'Excel arrondirait.
- Les autres valeurs (`13001`, `2A004`, `04142_1`, `ID-…`) sont inchangées. Dans le
  classeur `.xlsx`, les codes sont écrits en texte.

## Mise à jour : le processus de complete_excel_files

La mise à jour appelle **tel quel** le moteur de complete_excel_files
(`sna.services.traitement.traiter_communes`), copié dans `sna/` (voir
[sna/PROVENANCE.md](sna/PROVENANCE.md)) :

- même recherche de fichier, même refus en cas de copie de conflit ;
- même repérage rapide, mêmes règles (conditions en ET + action), même retrait
  du filtre automatique et des lignes/colonnes masquées, même reprise de la
  mise en forme, dates écrites comme de vraies dates ;
- même écriture : openpyxl, ou **via Excel** (co-édition SharePoint, détection du
  classeur verrouillé par un collègue, relecture après enregistrement) ;
- mêmes ID en attente (`ids_en_attente.json`) pour les ID non appliqués.

La copie du moteur intègre les correctifs de complete_excel_files `50c8579`. Elle
y ajoute d'autres corrections, détaillées dans
[sna/PROVENANCE.md](sna/PROVENANCE.md) et à reporter dans complete_excel_files.

**Écriture via Excel sans blocage.** Une boîte de dialogue de fusion SharePoint
qu'aucun utilisateur ne peut valider ne gèle jamais l'outil. Si Excel ne donne
plus signe de vie pendant 90 s (180 s pour ouvrir un classeur), son processus
est tué, jamais celui de l'utilisateur. Une nouvelle instance est relancée et la
commune retentée. Le délai porte sur l'inactivité : une grosse commune qui
travaille normalement n'est jamais interrompue.

**Vérification fiable.** Chaque valeur est relue après l'enregistrement. L'ID
est retrouvé par sa valeur, ce qui résiste à un rechargement du classeur ou à
des lignes insérées par un collègue. Un ID non confirmé rejoint « ID en
attente ».

**Erreurs passagères retentées.** Une déconnexion d'Excel ou un classeur
rechargé pendant la fusion entraîne une nouvelle tentative.

**Doublons.** Toutes les lignes d'un ID en doublon sont mises à jour.

### Fichiers ouverts par d'autres : écriture ligne par ligne

La mise à jour n'écrit que les **cellules des lignes visées, repérées par leur ID imm**. Elle
ne remplace jamais le fichier entier quand quelqu'un l'a ouvert. La voie choisie dépend du
fichier :

| Situation | Ce que fait l'outil |
|---|---|
| Lien SharePoint, dossier OneDrive choisi par « Parcourir », ou option `🔐 Écrire via Excel` cochée | Excel ouvre chaque fichier par son adresse SharePoint et **rejoint la co-édition** des collègues. Il écrit les cellules, enregistre, puis relit les valeurs. |
| Fichier déjà ouvert **dans votre propre Excel** | Les cellules sont écrites **dans ce classeur ouvert**, qui est enregistré et reste ouvert (vos modifications en cours sont enregistrées avec). |
| Option décochée, connexion navigateur (API) | Envoi par l'API SharePoint. Si SharePoint refuse (fichier ouvert, verrou 423), Excel est **démarré à la demande** pour écrire ce fichier en co-édition. |
| Dossier local, option décochée | Réécriture directe, sauf si le fichier est ouvert : le fichier verrou `~$…` d'Excel donne le nom de la personne, et l'écriture passe alors par Excel. |
| Excel absent ou inutilisable | Repli expliqué au journal : le fichier ouvert n'est **pas** touché, et ses ID imm partent en « ID en attente ». |

Deux cas ne peuvent pas être forcés. Les débloquer revient à celui qui a le fichier :

- **classeur ouvert en mode exclusif** : un ancien Excel, un fichier sur un partage réseau,
  ou l'enregistrement automatique désactivé. Excel ne l'obtient qu'en lecture seule. Il doit
  être fermé, ou ouvert dans Excel Online ou Excel Microsoft 365 avec l'enregistrement
  automatique ;
- **fichier extrait (check-out)** dans SharePoint : personne ne peut le modifier avant qu'il
  soit réarchivé (check-in).

L'API Excel de Microsoft 365, qui écrirait des cellules sans Excel, n'est pas utilisable
avec la connexion du navigateur : elle exige une application déclarée par l'informatique.

**« Valeurs déjà en place », mais lignes non valides au ré-audit : version d'Excel non
envoyée.** Excel garde sa propre version d'un fichier SharePoint. Si l'envoi de cette version
vers SharePoint échoue, la version d'Excel et celle du serveur divergent. Un conflit d'envoi
en est la cause typique, quand quelqu'un a modifié le fichier entre-temps. Excel trouve alors
les valeurs déjà en place à chaque mise à jour et n'écrit rien. SharePoint, lui, ne les a
jamais reçues. Résultat : « 0 modification », et des lignes toujours non valides au
ré-audit, qui lit la version du serveur. C'était le cas de 30162, 13096, 30295, 30321 et
54329 le 09/12/2026.

Désormais, en connexion navigateur, chaque écriture Excel est **contrôlée sur la version du
serveur**. Après un enregistrement, l'outil attend jusqu'à 30 s que SharePoint la reçoive.
- **Le serveur a les valeurs** : le journal l'indique (« ✓ valeurs présentes dans la version
  SharePoint »).
- **Le serveur ne les a pas** : le journal explique la divergence, et les valeurs sont écrites
  **directement dans la version du serveur** par l'API SharePoint, puis vérifiées.
  - Si SharePoint refuse parce que le fichier est ouvert par quelqu'un, la raison indique
    aussi comment résoudre le conflit : ouvrir le fichier dans Excel sur ce poste et choisir
    la version du serveur (« Ignorer » / « Supprimer la version en cache »).
- **La version du serveur ne peut pas être relue** (téléchargement refusé) : le journal
  signale que l'écriture n'a pas pu être contrôlée.

**Lien SharePoint : ce qui diffère de « Parcourir ».** En mode « Parcourir » sur un dossier
OneDrive, si Excel ne peut pas ouvrir l'adresse SharePoint, il ouvre la copie synchronisée, et
OneDrive assure la co-édition. Avec un lien SharePoint, il n'y a pas de copie locale : la
co-édition exige qu'**Excel ouvre lui-même l'adresse SharePoint** avec le compte Office du
poste. Si Excel n'y parvient pas, l'outil se rabat sur l'API SharePoint, qui écrit les
fichiers fermés mais que SharePoint refuse pour un fichier ouvert. Le journal donne alors les
deux raisons : celle d'Excel, et le nom de la personne qui a le fichier ouvert.

**Nouveaux essais.** Un fichier refusé parce qu'il est ouvert (sauf s'il est extrait) est
retenté **3 fois, toutes les 60 s**. `■ Arrêter` interrompt l'attente. Ces valeurs se règlent
par les clés `reprises_verrou` (0 à 20) et `delai_reprise_s` (5 à 900) de `config_audit_vf.json`.

**`🩺 Diagnostic écriture`** (étape 4) essaie chaque voie d'écriture pour une commune, **sans
rien écrire**, et affiche le résultat au journal :

- le fichier : est-il extrait (check-out) ? est-il ouvert, et par qui ?
- l'API SharePoint : la session est-elle valide, le téléchargement autorisé sur ce poste ?
- Excel : ouvre-t-il le fichier (ou son adresse SharePoint) en lecture seule ?

Il se termine par une **conclusion** qui dit ce qui se passera pour un fichier ouvert.

**Pourquoi un ID imm n'est pas mis à jour.** En fin de mise à jour, le journal regroupe les
ID refusés par raison, avec un conseil pour chacune :

```
⛔ 12 ID imm non mis à jour — classeur verrouillé par Alice Martin (fichier ouvert) — …
   ↳ ID-1300100000025, ID-1300100000026, …
   💡 ID remis en attente : relancez la mise à jour une fois le fichier libéré
⛔ 1 ID imm non mis à jour — absent de la colonne « ID imm » du fichier
   ↳ ID-3807400000099
   💡 vérifiez l'ID imm : faute de frappe, ligne supprimée ou renumérotée, ou ligne rangée
      dans le fichier d'une autre commune
```

Après le ré-audit, le journal liste aussi les ID imm écrits **mais encore non valides**,
avec leurs motifs. Cela arrive quand une condition de règle n'est pas remplie, ou qu'une
autre colonne reste à corriger.

**Threads pour la rapidité.** L'audit lit plusieurs fichiers à la fois. La mise à
jour prépare plusieurs communes en parallèle : recherche du fichier, copies de
conflit et repérage rapide. En écriture openpyxl, elle les écrit aussi en
parallèle. Via Excel, une seule instance écrit les communes une à une pendant
que les suivantes se préparent. Le nombre de communes simultanées vaut 4 par
défaut ; il se règle par la clé `paralleles` de `config_audit_vf.json` (de 1 à
16). Le rapport et les résultats gardent l'ordre des communes.

**Rapidité des PPT.** Mesuré sur une copie de la commune 94078 : 1 064 ID imm, 1 027 PPT
de 2 Mo (2,1 Go).

| Étape | Durée | Avant |
|---|---|---|
| Mise à jour des 1 027 PPT | 4 à 12 s (selon le disque) | 42,5 s |
| PPT déjà à jour (rien à écrire) | 4 s | — |
| Journal et barre d'avancement pendant ce temps | 0,01 s d'affichage | 0,57 s, par à-coups |

- **Seules les diapositives modifiées sont recompressées** : images, thèmes, vidéos sont
  recopiés octet pour octet, sans être décompressés. C'était 80 % du temps.
- **Plusieurs PPT d'une même commune à la fois** : 8 en local, 4 par l'API SharePoint.
  Une commune de 1 000 PPT n'est plus traitée PPT après PPT.
- **Lignes de l'Excel indexées une fois par ID** : 1 000 ID ne font plus 1 000 parcours
  de toutes les lignes.
- **Avancement compté en ID**, et `■ Arrêter` pris en compte **entre deux PPT** : les PPT
  non commencés sont signalés « arrêt demandé ».
- **Par l'API SharePoint** : le jeton d'écriture est gardé pendant sa validité, et la
  version d'un fichier est lue dans la réponse du téléchargement. Il faut donc 3 requêtes
  par PPT au lieu de 5.
- **Journal** : les lignes arrivées ensemble sont écrites en une fois, et seul le dernier
  avancement est affiché.

**Arrêt.** `■ Arrêter` interrompt aussi la mise à jour entre deux communes. Une
commune commencée va à son terme, les suivantes ne sont pas touchées et ne
rejoignent pas « ID en attente ».

Seuls les ID imm **non valides** du rapport sont transmis : seules leurs lignes sont écrites.

**Valeurs par défaut** — celles de complete_excel_files :

| Règle | Action |
|---|---|
| R1 | `Audit` ← `OK` |
| R2 | `Date audit` ← date du jour |
| R3 | `Auditeur` ← `Validation en masse` |
| R4 | `Validation finale` ← `OK` |

`⚙️ Réglage des valeurs (règles)` ouvre **le constructeur de règles de
complete_excel_files** : changer les valeurs, ajouter des conditions (ex. ne
poser `Audit` que s'il est vide), désactiver une règle, recopier une colonne,
effacer… `↺ Valeurs par défaut` restaure les 4 règles.

Options :

- **Simulation** : compte les modifications sans rien écrire ;
- **📅 « Date audit » = date du jour** (activée par défaut) : la règle qui écrit
  `Date audit` prend la date du jour de la mise à jour. Dans complete_excel_files,
  la date par défaut est figée au jour où la configuration a été créée ;
- **🔐 Écrire via Excel** : activée si Excel et pywin32 sont présents ;
- **🔁 Ré-auditer après mise à jour** : les communes traitées sont relues et le
  rapport (fenêtre comprise) se met à jour.

Une confirmation récapitule les règles, le nombre d'ID et de communes, le mode
d'écriture et les communes qui seront refusées pour conflit.

**Règles qui n'écrivent pas les colonnes de validation.** Une ligne n'est validée que si
Audit, Date audit, Auditeur et Validation finale sont renseignés. Des règles qui n'écrivent
que d'autres colonnes (par exemple « Analyse nombre de Logement », « Remarque ») laissent
ces lignes non valides. Si leurs valeurs sont déjà dans le fichier, la mise à jour finit sur
**« 0 modification »**. C'était le cas de 94078 : 877 lignes sur 1 064 avaient les quatre
colonnes vides, et les trois règles configurées trouvaient déjà leurs valeurs partout.

Désormais, avant d'écrire, l'outil liste les colonnes de validation qu'aucune règle active
n'écrit. Il propose d'ajouter, **pour cette mise à jour seulement**, des règles qui ne
remplacent jamais une valeur déjà valide :

| Règle | Écrit | Seulement si |
|---|---|---|
| V1 | Audit ← OK | Audit n'est ni OK ni KO |
| V2 | Date audit ← date du jour | Date audit est vide |
| V3 | Auditeur ← Validation en masse | Auditeur est vide |
| V4 | Validation finale ← OK | Validation finale n'est pas OK |

- **Oui** : les règles sont ajoutées. Sur une copie de 94078, cela donne 3 508 cellules
  écrites, puis 1 064 lignes validées au ré-audit.
- **Non** : la mise à jour se fait sans elles, et le journal le signale.
- **Annuler** : rien n'est fait.

Une commune dont les lignes sont trouvées mais où aucune cellule ne change est expliquée au
journal : « 0 modification : … chaque règle y trouve déjà sa valeur ».

## Installation et lancement

```bash
py -3.14 -m venv .venv
.venv\Scripts\python -m pip install openpyxl pywin32 pytest
.venv\Scripts\python main.py
```

(ou `uv sync` puis `uv run main.py`). `pywin32` n'est utile que pour l'écriture via Excel.

## Structure

```
audit_validation_finale/
├── main.py                      # point d'entrée
├── avf/                         # l'outil d'audit
│   ├── chemins.py, config.py    #   config_audit_vf.json (distinct de complete_excel_files)
│   ├── models/                  #   ColonnesAudit (+ valeurs acceptées) · LigneAudit, Anomalie, IdErreurAudit,
│   │                            #   ReglesPpt (texte recherché → nouveau texte, variables)
│   │                            #   AuditCommune, RapportAudit · SourceAudit (local / SharePoint)
│   ├── services/                #   logique métier, sans Tkinter
│   │   ├── detection.py         #     communes : détection sous la racine, saisie, vérification
│   │   ├── sharepoint.py        #     connexion (navigateur, repli WebDAV / Excel), accès aux fichiers
│   │   ├── sharepoint_rest.py   #     API SharePoint : scan, téléchargement, écriture conditionnelle
│   │   ├── navigateur.py        #     Edge piloté (profil dédié, cookies de session en local)
│   │   ├── import_liste.py      #     communes / ID depuis un fichier txt, csv, xlsx
│   │   ├── lecture_audit.py     #     lecture XML en flux des colonnes (repli openpyxl)
│   │   ├── controle.py          #     4 critères d'une ligne validée, dates en texte
│   │   ├── audit.py             #     orchestration (threads) → RapportAudit
│   │   ├── mise_a_jour.py       #     pont vers le moteur sna (règles, date du jour, session Excel)
│   │   ├── ppt.py               #     PPT *_<ID erreur>.pptx : règles PPT, local ou API SharePoint
│   │   ├── export_ppt.py        #     export des PPT des ID saisis : Dep<XX>/cas_analyse_<XX>.pptx
│   │   ├── fusion_pptx.py       #     concaténation de .pptx (modèle, images, notes, sections)
│   │   ├── encart_pptx.py       #     encart des PPT exportés (valeurs de l'audit, liens SharePoint)
│   │   ├── lignes_excel.py      #     lignes complètes des ID (export CSV, variables des PPT)
│   │   └── export.py            #     écriture HTML / XLSX / CSV, ouverture
│   ├── views/                   #   rendu
│   │   ├── presentation.py      #     formats partagés (nombres, %, états)
│   │   ├── rapport_html.py      #     rapport HTML autonome
│   │   ├── rapport_tableur.py   #     classeur Excel (4 onglets) et CSV
│   │   └── ids_ignores.py       #     liste .txt des ID saisis non audités
│   └── ui/                      #   Tkinter
│       ├── application.py       #     fenêtre principale
│       ├── fenetre_rapport.py   #     popup du rapport
│       ├── dialogue_regles_ppt.py #   règles PPT : Analyse, Lien Street View, remplacements, test
│       └── composants.py        #     thème, cartes, boutons, dialogues
├── sna/                         # moteur de complete_excel_files (cf. PROVENANCE.md)
└── tests/                       # avf + tests d'origine du moteur (tests/moteur_sna)
```

## Tests

```bash
.venv\Scripts\python -m pytest
```

730 tests : détection, lecture (chemin rapide et repli openpyxl comparés),
critères de validité (dates en texte, casse, valeurs acceptées), audit par ligne et par
ID, rapport HTML (structure, échappement, données de copie par catégorie), exports
Excel et CSV, import de listes (txt, csv, xlsx), réactivité de l'interface avec de longues listes (liste réelle de 320 codes INSEE), identification par ID imm (ID erreur partagé par plusieurs logements, doublons, lignes sans ID imm, migration de configuration), audit limité à des ID erreur ou ID imm saisis, connexion SharePoint par le navigateur, audit et mise à jour par l'API (faux serveur SharePoint local : versions, verrous, modification concurrente), source SharePoint (formats de lien, WebDAV, bibliothèque synchronisée,
lecture de la version serveur, connexion lente ou refusée, mise à jour forcée via Excel),
configuration,
fichiers ouverts (verrou `~$`, co-édition Excel à la demande, refus 423 rattrapé, classeur ouvert dans votre Excel, dossier OneDrive, Excel refusant l'adresse SharePoint, nom de la personne qui a le fichier ouvert, nouveaux essais et arrêt, diagnostic en lecture seule, raisons par ID imm au journal), mise à jour de bout en bout (valeurs écrites cellule par cellule, simulation,
conflit, règles personnalisées, identité avec le moteur appelé directement),
écriture via une **vraie instance Excel** (ignorée sans Excel) — garde-fou anti-blocage, redémarrage, relecture par ID, appels concurrents —, traitement et audit en parallèle, arrêt, et interface
Tkinter pilotée (détection des communes → audit → popup → « Afficher aussi les validées » →
copie → mise à jour →
ré-audit → exports HTML / Excel / CSV), mise à jour des ID saisis et de leurs PPT (Analyse et Lien Street View comme bp_app, lien hypertexte, valeur vide, variables, fichier ouvert, API SharePoint avec modification concurrente), lignes Excel complètes en CSV.

## Points d'attention

- Comme dans complete_excel_files, l'écriture openpyxl réécrit tout le
  classeur : testez sur une copie, ou préférez l'écriture via Excel.
- Le rapport HTML est une photographie : relancer l'audit pour un état à jour.
- Les règles par défaut **écrasent** `Audit` et `Auditeur` des ID ciblés, même
  s'ils sont déjà renseignés (comportement de complete_excel_files). Un ID non valide
  pour une autre raison qu'Audit (ex. `Audit = KO` mais `Date audit` vide) verrait
  donc son `KO` remplacé par `OK`. Pour le préserver, ajouter une condition
  « `Audit` vide » à la règle R1 dans le constructeur de règles.
