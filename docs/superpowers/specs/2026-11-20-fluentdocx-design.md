# FluentDocx — Design

Date : 2026-11-20
Statut : en attente d'approbation → **implémenté et dépassé** (codebase est à v3.2)

## Intent & why

Bibliothèque .NET moderne et fluide pour **créer et manipuler des fichiers Word `.docx` sans dépendre de Microsoft Office**, avec export **PDF**, et une contrainte forte : **indépendance totale** — aucune dépendance NuGet payante, aucun binaire système à installer.

Public : développeurs qui génèrent des documents (rapports, lettres, factures) de façon programmatique, sans Word.

Le docx est une archive ZIP de XML ; il se manipule sans Word via l'Open XML SDK. L'export PDF est le point dur : **il n'existe pas de lib .NET managée, gratuite, qui convert un `.docx` existant en PDF fidèle à Word sans binaire externe.** L'indépendance impose donc de **rendre notre propre modèle** en PDF (pas de « conversion »).

## Goals

- API fluide et lisible (chaînage), sur le modèle des exemples de la spec.
- Multi-cible **.NET 8 / 9 / 10**.
- **v1** : création de docx depuis zéro + export PDF.
- **Indépendant** : pas de NuGet payant, pas de binaire système, cross-platform (Win/mac/Linux).
- Frontière propre : le caller ne voit **jamais** de type Open XML SDK ni QuestPDF.

## Non-goals (v1)

- Pas de rendu pixel-identique à Word.
- Pas de conversion d'un `.docx` existant arbitraire → PDF (on ne rend que notre modèle).
- Pas d'interop COM / pas d'Office.
- Pas de template engine en v1 (phase v2).

## Anti-goals (ratés)

- Un `.docx` que Word ne peut pas ouvrir.
- Un PDF qui ne correspond pas visuellement au docx.
- Une dépendance payante qui s'infiltre.
- Une API qui fuit les types OpenXML/QuestPDF au caller.

## Contraintes

- TFMs : `net8.0;net9.0;net10.0`.
- Dépendances v1 : `DocumentFormat.OpenXml` (MIT, 3.5.1), `QuestPDF` (licence communautaire, gratuite tant que CA <1 M$/an). **Aucune autre.**
- Cross-platform, pas de P/Invoke, pas de COM.
- `DocumentFormat.OpenXml` est la base (choisie par la spec initiale) ; QuestPDF pour le PDF.

## Approaches considérées

**Côté DOCX**
- **A — manipulation directe Open XML SDK** : rejeté, API trop bas niveau.
- **B — construire sur DocX (Xceed)** : rejeté, licence « community » non-commerciale bloque un NuGet commercial public.
- **C — construire sur Aspose.Words** : rejeté, payant + watermark.
- **D — wrapper fluide sur Open XML SDK + modèle en mémoire** : **choisi**.

**Côté PDF**
- **LibreOffice headless** : rejeté, binaire système (pas indépendant).
- **Aspose.Words docx→pdf** : rejeté, payant.
- **PdfSharpCore** (MIT sans plafond) : envisagé, mais API PDF brute → on code pagination/tableaux/flux on-même, effort lourd.
- **Déferrer à v1.1** : envisagé.
- **QuestPDF** : **choisi** — renderer haut-niveau, managé, gratuit <1M$ CA.
- Décision d'implémentation (mon appel) : une interface `IPdfExporter` derrière QuestPDF, pour la testabilité et brancher d'autres backends plus tard sans casser l'API.

## Architecture

Le **modèle document en mémoire** est la source de vérité. Deux serialiseurs le consomment :

```
WordDocument (entrée fluide, retourne `this`)
  ├── éléments : Paragraph, Heading, Table (rows/cells), Image, Section, ...
  │
  ├── IDocxSerializer  →  DocumentFormat.OpenXml  →  .docx
  └── IPdfExporter      →  QuestPDF               →  .pdf
```

- `Save()` / `SaveAs(path)` : route selon l'extension (`.docx` → Open XML SDK, `.pdf` → QuestPDF).
- Méthodes PDF explicites possibles (`SavePdf(path)`) si `SaveAs` par extension semble ambigu.
- Frontière propre : types du modèle (`WordDocument`, `WordTable`, `WordParagraph`, …) ; les types OpenXML/QuestPDF restent privés au package.
- **Modèle run-based** (décision v1) : un `WordParagraph` est une séquence de runs, chaque run portant du texte + un format (bold/italic/size/police). Raison : le template engine v2 doit gérer des `{{X}}` fragmentés sur plusieurs runs ; une base run-based rend v2 **additif**, pas une réécriture des deux serialiseurs.

## v1 (build-from-zero)

Surface publique v1 :

- `WordDocument.Create()` / `WordDocument.Create(path)`
- `.AddHeading(text, level)`
- `.AddParagraph(text)`
- `.AddTable(builder => { builder.AddRow("a","b"); ... })`
- `.Save()`, `.SaveAs(path)`, `.SavePdf(path)`
- Formatage de base (bold/italic/size) sur paragraphes/cellules — **en v1, léger** (mon appel, validé par builder-check).
- **`Image` HORS v1** (built in later slice) ; **formatage de base en v1** (léger, mon appel).

**Contrat `Save` (mon appel)** : `Save()` sans chemin réutilise le chemin stocké par `Create(path)`, sinon `throw` (« chemin requis »). Extension inconnue/absente → `throw` explicite, pas de fallback silencieux. `SaveAs("x.pdf")` route via `IPdfExporter` (QuestPDF).

**Police PDF (mon appel)** : police **empaquetée** dans le package (Lato embarqué par QuestPDF). Justification : pas de police système fiable sur Linux headless ; « zéro binaire » = binaire système à l'install, pas un `.ttf`/`.otf` en ressource du package.

**Test v1** : round-trip docx (ouvrir le `.docx` produit, vérifier contenu) + **smoke PDF** (fichier produit, non vide, nb de pages attendu via QuestPDF). Le diff visuel fidèle PDF↔docx passe en v2 (pas de rasterizer en v1).

PDF v1 : paragraphes, titres, tableaux via QuestPDF.
Livrables v1 : lib class, projet de tests, projet de samples, README.

## Phases suivantes (v2+)

1. Sections, en-têtes/pieds, champs `PAGE`/`NUMPAGES`.
2. Styles, polices, paragraphes avancés.
3. Hyperliens internes/externes.
4. Listes numérotées / à puces.
5. Fusion de documents (conservation des styles). Built in v3.x as `Merge<T>()`.
6. **Template engine** : `Open` + `Replace` avec **gère des runs fragmentés** (piège n°1 : `{{X}}` souvent scindé en plusieurs `<w:r>` → reconstituer le texte sur tous les runs avant remplacement), variables dans runs/tableaux, répétitions/loops. Built in v3.x as `Replace()`.
7. Signets + champs Word.
8. Protection / déprotection (selon ce que supporte DOCX).

## À trancher par le builder (mon appel par défaut, à valider)

- **Nom de méthode & retour** : le chaînage retourne `WordDocument`/`this`.
- **Shape du builder de table** : `AddTable(Action<WordTableBuilder>)`, `AddRow(params string[])`.
- **`Create(path)`** : ne sauvegarde pas au dispose ; seule `.Save()`/`.SaveAs()` écrit. (À confirmer.)
- I/O synchrone en v1 (async ajouté en v2+).
- **PDF par défaut** : A4, marges 1 pouce, police système par défaut.
- **Structure** : `FluentDocx/` (class), `FluentDocx.Tests/`, `FluentDocx.Samples/`, `.sln`, multi-cible.
- **Licence du package** : MIT recommandé (cohérent avec « indépendant, gratuit »).

## Ce qui reste au builder

- Implémenter le modèle + les deux serialiseurs.
- Décider des défauts de mise en page PDF.
- Couverture de tests (round-trip : lire le docx produit et vérifier son contenu).
- Samples runnable correspondant aux deux exemples de la spec (build-from-zero + un futur exemple template en v2).

## Résolutions — builder-check (2026-11-20)

Le builder a soulevé 5 points. Résolution :

1. **`Image` hors v1** (→ v2) ; **formatage de base en v1** (léger). La surface v1 = celle de l'exemple build-from-zero ; complète.
2. **Modèle run-based dès v1** → v2 template engine additif (pas de réécriture des 2 serialiseurs).
3. **Police empaquetée** (Lato) ; « zéro binaire » = binaire système à l'install, pas un fichier `.ttf` en ressource.
4. **Test PDF v1 = smoke** (fichier + nb de pages) ; diff visuel fidèle en v2.
5. **`Save()` pathless** → chemin de `Create(path)` sinon `throw` ; **extension inconnue → `throw`**, pas de fallback.

Tout est tranché ; le plan peut démarrer.
