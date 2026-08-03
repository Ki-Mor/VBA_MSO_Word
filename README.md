# Macros VBA pour Word — Outils de mise en forme et d'export

Collection de macros VBA destinées à Microsoft Word, principalement conçues pour accélérer la mise en forme de tableaux et de documents à contenu naturaliste / écologique (statuts de conservation, codes d'habitats EUNIS, listes rouges, etc.) ainsi que l'export en PDF.

## Sommaire

- [Prérequis](#prérequis)
- [Installation](#installation)
- [Macros disponibles](#macros-disponibles)
  - [ColEUNIS — Coloration des codes d'habitats EUNIS](#coleunis--coloration-des-codes-dhabitats-eunis)
  - [ColEnjeux — Coloration selon niveau d'enjeu](#colenjeux--coloration-selon-niveau-denjeu)
  - [ColHumid — Coloration des milieux humides](#colhumid--coloration-des-milieux-humides)
  - [ColListeRouge — Coloration selon statut UICN](#collisterouge--coloration-selon-statut-uicn)
  - [FormatLatin — Italique automatique des noms latins](#formatlatin--italique-automatique-des-noms-latins)
  - [FormatSelectedTable — Mise en forme standardisée d'un tableau](#formatselectedtable--mise-en-forme-standardisée-dun-tableau)
  - [ExportToPDF — Export PDF avec options](#exporttopdf--export-pdf-avec-options)
  - [NaviguerTabOuFig — Navigation entre tableaux et figures](#naviguertabouefig--navigation-entre-tableaux-et-figures)
  - [InsererSectionCarte — Insertion d'une section carte A3](#inserersectioncarte--insertion-dune-section-carte-a3)
  - [Dictionnaire personnalisé](#dictionnaire-personnalisé)
- [Structure du dépôt](#structure-du-dépôt)
- [Limitations connues](#limitations-connues)
- [Licence](#licence)

## Prérequis

- Microsoft Word (version bureau, Windows). Les macros utilisent l'objet `Application.FileDialog`, non disponible sur Word en ligne / Mac dans certains cas.
- Macros VBA activées (`Fichier > Options > Centre de gestion de la confidentialité > Paramètres des macros`).
- Un modèle global (`Normal.dotm`) ou un modèle de document dédié pour héberger ces macros si vous souhaitez qu'elles soient disponibles dans tous vos documents.

## Installation

1. Ouvrir Word, puis l'éditeur VBA (`Alt+F11`).
2. Dans l'arborescence du projet, faire un clic droit sur le projet cible (`Normal` pour un usage global, ou le document/modèle courant) → `Importer un fichier...`.
3. Importer chaque fichier `.bas` de ce dépôt un par un.
4. Pour la macro `ExportToPDF`, importer également le formulaire utilisateur : `frmExportPDF.frm` (le fichier `frmExportPDF.frx` associé doit rester dans le même dossier — il contient les données binaires du formulaire et est chargé automatiquement par Word/VBA).
5. Enregistrer le document/modèle au format `.docm` ou `.dotm` (macros activées).
6. (Optionnel) Assigner les macros à des raccourcis clavier ou à des boutons du ruban via `Fichier > Options > Personnaliser le ruban`.

## Macros disponibles

### ColEUNIS — Coloration des codes d'habitats EUNIS

**Fichier :** `ColEUNIS.bas` · **Sub :** `ColCellEUNIS`

Colore les cellules d'une colonne de tableau en fonction de la première lettre du code EUNIS qu'elles contiennent (A, B, C, D, E, F, G, H, I, J, X), avec une teinte éclaircie à 50 % pour rester lisible. Le code couleur utilisé est celui de l'ouvrage Gayet G., Baptist F., Maciejewski L., Poncet R., Bensettiti F., 2018. Guide de détermination des habitats terrestres et marins de la typologie EUNIS. Agence française pour la biodiversité, 187 p. + annexes (Guides et protocoles).

**Utilisation :** sélectionner une cellule de la colonne à traiter, puis lancer la macro. Elle traite toutes les cellules de la colonne entière.

### ColEnjeux — Coloration selon niveau d'enjeu

**Fichier :** `ColEnjeux.bas` · **Sub :** `ColEnjeux`

Analyse le texte de chaque cellule d'une colonne et applique une couleur de fond (et une couleur de police) selon le niveau d'enjeu détecté : *très fort / critique*, *fort*, *moyen*, *faible*, *très faible / nul*. La détection est insensible à la casse et aux accents (normalisation des caractères accentués avant comparaison). Les couleurs sont facilement modifiables.

**Utilisation :** sélectionner une cellule de la colonne à traiter, puis lancer la macro.

### ColHumid — Coloration des milieux humides

**Fichier :** `ColHumid.bas` · **Sub :** `ColHumid`

Colore en bleu clair (`#D2E8FF`) les cellules d'une colonne dont le texte contient la mention `H.` (indicateur d'habitat humide), insensible à la casse. La couleur est facilement modifiable.

**Utilisation :** sélectionner une cellule de la colonne à traiter, puis lancer la macro.

### ColListeRouge — Coloration selon statut UICN

**Fichier :** `ColListeRouge.bas` · **Sub :** `ColCellListeRouge`

Colore les cellules d'une colonne selon le code de statut de conservation UICN qu'elles contiennent : `CR` (En danger critique), `EN` (En danger), `VU` (Vulnérable), `NT` (Quasi menacé). Les autres valeurs sont ignorées. Les couleurs utilisées respectent la charte graphique de l'UICN.

**Utilisation :** sélectionner une cellule de la colonne à traiter, puis lancer la macro.

### FormatLatin — Italique automatique des noms latins

**Fichier :** `FormatLatin.bas` · **Sub :** `MettreTermesLatinsEnItalique`

Recherche dans la sélection les expressions entre parenthèses de la forme `(Genre espece)` (un mot commençant par une majuscule suivi d'un mot en minuscules) et les met automatiquement en italique — utile pour les noms scientifiques latins insérés entre parenthèses après un nom vernaculaire.

**Utilisation :** sélectionner le texte à traiter (ou tout le document), puis lancer la macro.

**Limite connue :** ne traite que les noms binomiaux entre parenthèses respectant strictement le motif `(Xxxxx xxxxx)` ; ne gère pas les trinômes, sous-espèces ou variantes typographiques.

### FormatSelectedTable — Mise en forme standardisée d'un tableau

**Fichier :** `FormatSelectedTable.bas` · **Sub :** `FormatSelectedTable`

Applique une mise en forme homogène au tableau sélectionné :
- Police Calibri 9 pt pour le corps, centrée verticalement et horizontalement ;
- Ligne d'en-tête en Calibri 10 pt gras, texte blanc sur fond turquoise (`#009999`), répétée automatiquement sur chaque page ;
- Bordures fines grises (`#D9D9D9`) ;
- Ajustement automatique du tableau à la largeur de la fenêtre.

Le fichier contient aussi une fonction utilitaire `HasMergedCells` (détection de cellules fusionnées), présente mais non appelée par la macro principale.

Il s'agit d'une des mise en forme classique utilisée dans mes rapports, il est encouragée de modifier les valeurs pour correspondre à chaque usage personnel.

**Utilisation :** sélectionner (ou placer le curseur dans) le tableau à mettre en forme, puis lancer la macro.

**Limite connue :** Il n'est pas recommandé d'utiliser cette macro sur de grands tableaux, le temps d'exécution est fortement rallongé et le risque d'un plantage augmente.


### ExportToPDF — Export PDF avec options

**Fichiers :** `ExportToPDF.bas`, `frmExportPDF.frm`, `frmExportPDF.frx` · **Sub :** `ExportToPDF_WithOption`

Exporte le document actif en PDF avec un contrôle simple à l'utilisateur :
1. Affiche une boîte de dialogue (`frmExportPDF`) proposant une case à cocher « ouvrir le PDF après export » (cochée par défaut) et des boutons OK/Annuler.
2. Ouvre une boîte de dialogue « Enregistrer sous » pour choisir l'emplacement du PDF.
3. Désactive l'affichage des marques de révision avant export (`ShowRevisions`, `PrintRevisions`, `TrackRevisions`).
4. Met à jour tous les champs du document (corps de texte, en-têtes/pieds de page, zones de texte) via la sous-routine `UpdateAllFields`, équivalent à un `Ctrl+A` puis `F9`.
5. Exporte le PDF avec signets générés à partir des titres (`wdExportCreateHeadingBookmarks`), tags de structure de document activés, propriétés du document incluses.

**Utilisation :** ouvrir le document à exporter, lancer la macro `ExportToPDF_WithOption`, cocher/décocher l'option souhaitée, valider, puis choisir l'emplacement du fichier PDF.

### NaviguerTabOuFig — Navigation entre tableaux et figures

**Fichier :** `NaviguerTabOuFig.bas` · **Module VBA :** `SwitchTabOrPic`

Ensemble de macros de navigation dans le document en se basant sur les légendes de style `Légende` commençant par `Tableau` ou `Figure` :

- `AllerAuTableauSuivant` / `AllerAuTableauPrecedent` — saute à la légende de tableau suivante/précédente.
- `AllerAFigureSuivant` / `AllerAFigurePrecedent` — saute à la légende de figure suivante/précédente.
- `AllerAuTableauSpecifique` / `AllerAFigureSpecifique` — affiche la liste de tous les tableaux (ou figures) du document et permet de naviguer directement vers celui choisi.

**Utilisation :** lancer la macro correspondante depuis n'importe quel emplacement du document ; la vue se centre automatiquement sur l'élément trouvé.

**Dépendance requise :** `AllerAuTableauSpecifique` et `AllerAFigureSpecifique` appellent un formulaire `UserFormListe` (avec une méthode `.Show` et `.GetChoix`) qui n'est pas inclus dans ce dépôt. Sans ce formulaire, seules les 4 macros de navigation simple (suivant/précédent) fonctionnent.

**Prérequis :** le style de paragraphe des légendes doit s'appeler exactement `Légende` (style Word par défaut lors de l'insertion via `Insertion > Légende`).

### InsererSectionCarte — Insertion d'une section carte A3

**Fichier :** `InsererSectionCarte.bas` · **Sub :** `InsererSectionCarte`

Insère, à l'emplacement du curseur, une section indépendante destinée à accueillir une carte en pleine page (format A3, mise en page 1 colonne, contenu centré), encadrée par deux sauts de section qui reviennent ensuite à la mise en page du rapport courant (2 colonnes). En-têtes, pieds de page et numérotation de page restent liés et continus avec le reste du document.

**Utilisation :** placer le curseur à l'endroit où insérer la carte, lancer la macro, puis coller/insérer l'image dans la section créée (le curseur y est automatiquement repositionné en fin d'exécution).

**Limite connue :** le nombre de colonnes du rapport (2) et de la section carte (1) est codé en dur dans la macro ; à adapter si votre mise en page de base diffère.

## Structure du dépôt

```
.
├── ColEUNIS.bas              # Coloration par code EUNIS (selon code couleur de Gayet et al. 2018)
├── ColEnjeux.bas             # Coloration par niveau d'enjeu
├── ColHumid.bas               # Coloration des milieux humides
├── ColListeRouge.bas          # Coloration par statut UICN (selon charte graphique de l'UICN)
├── FormatLatin.bas            # Italique des noms latins
├── FormatSelectedTable.bas     # Mise en forme de tableau
├── ExportToPDF.bas             # Export PDF (logique)
├── frmExportPDF.frm            # Formulaire (code) associé à l'export PDF
├── frmExportPDF.frx            # Formulaire (ressources binaires, ne pas modifier manuellement)
├── NaviguerTabOuFig.bas         # Navigation entre tableaux et figures
├── InsererSectionCarte.bas      # Insertion d'une section carte A3
├── taxonomy.dic                 # Dictionnaire personnalisé de termes taxonomiques
└── README.md
```

> ⚠️ `frmExportPDF.frx` est un fichier binaire généré par VBA (positions des contrôles, etc.). Il doit toujours accompagner `frmExportPDF.frm` lors de l'import/export, sous le même nom, dans le même dossier.

## Dictionnaire personnalisé

**Fichier :** `taxonomy.dic`

Dictionnaire personnalisé pour le correcteur orthographique de Word, compilé à partir de GBIF-backbone, Catalogue of Life, ICTV, LPSN, MycoBank, Zoobank et World Flora Online. Permet d'éviter que les noms scientifiques (genres, espèces) soient signalés comme fautes par Word.

Source : [taxonomy_dictionary de kbagge](https://github.com/kbagge/taxonomy_dictionary) (licence GNU GPLv3, incluse dans le fichier).

**Installation :** `Fichier > Options > Vérification > Dictionnaires personnels > Ajouter`, puis sélectionner `taxonomy.dic`.

## Limitations connues

- Ces macros ont été écrites pour du contenu en français et supposent un encodage spécifique ; certains caractères accentués présents dans le code source d'origine peuvent apparaître mal encodés selon l'éditeur utilisé pour ouvrir les `.bas`. Cela n'affecte pas l'exécution dans l'éditeur VBA de Word.
- Les macros de coloration (`Col*`) opèrent sur la colonne entière contenant la cellule sélectionnée, et non uniquement sur la sélection elle-même.
- `ExportToPDF` dépend de `Application.FileDialog(msoFileDialogSaveAs)`, disponible uniquement sur les versions bureau de Word (Windows/Mac), pas sur Word Online.
- `NaviguerTabOuFig` (macros `*Specifique`) dépend d'un formulaire `UserFormListe` non fourni dans ce dépôt.
- `InsererSectionCarte` suppose une mise en page de rapport en 2 colonnes ; le nombre de colonnes est à adapter en dur dans le code si nécessaire.
- `taxonomy.dic` est distribué sous licence GNU GPLv3, indépendamment de la licence choisie pour les macros de ce dépôt ; conservez la mention de licence en tête du fichier.

## Licence

*GPL*
