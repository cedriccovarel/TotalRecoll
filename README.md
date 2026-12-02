# TotalRecoll

Recolle le tableau « Tous contrats » (Salesforce) avec les données techniques d’ExtracTerre pour produire le tableau d’opérations de l’Observatoire (1 ligne = 1 bâtiment).

- Entrées : « Tous contrats » (.xlsx, colonnes « Numéro du contrat » et « Opération: Code interne ») ; une ou plusieurs sources ExtracTerre (session .json ou export Multi-projets .xlsx, feuille « Données par bâtiment »).
- Clés : numéro de contrat (format 0000xxxx) et/ou numéro d’opération (OPE-XXXXXX). Sans colonne contrat, le numéro est lu en tête du nom de l’opération ou du dossier (« 00004701 - 26 - … »). Un contrat et une OPE qui désignent deux opérations différentes sont signalés en conflit, jamais fusionnés.
- Colonnes administratives : Salesforce fait foi. Colonnes techniques : ExtracTerre, sauf option « garder la valeur de Tous contrats » ; chaque écart est listé (onglet « Écarts » de l’export).
- Contrôle : taux de recollement, lignes à contrôler (conflits, opérations absentes de Tous contrats, découpage en bâtiments à vérifier), écarts tranchés un par un (choix gardés dans ce navigateur), carte des bâtiments géolocalisés par ExtracTerre (fond IGN), correspondance des colonnes, fiche détaillée par ligne.
- Envoi à l’Observatoire : ouvrir TotalRecoll depuis l’Observatoire (fenêtre Données › Complément TotalRecoll), faire le recollement, puis « Envoyer à l’Observatoire ». Seules les valeurs écrites par ExtracTerre partent, d’onglet à onglet (même origine) ; l’Observatoire remplit les cellules vides (ou bouche-trous « NC », « - »…) de son Sheet OPERATIONS, corrige les codes postaux / INSEE / coordonnées / années illisibles, ajoute à l’opération les bâtiments que le Sheet n’a pas, et répond par un bilan (cellules remplies, écarts, opérations absentes, bâtiments ajoutés, valeurs corrigées). Rien n’est stocké ni envoyé à un serveur.
- Export : copie pour Google Sheets (coller en A1) ou .xlsx (OPERATIONS, Écarts, À contrôler ; Google Sheets → Fichier → Importer).
- Les lignes de pied d’un rapport Salesforce (« Total », ligne de décompte, « Informations confidentielles… », « Copyright… ») sont écartées avant le recollement : elles ne partent ni dans l’export ni dans la publication ; leur nombre est indiqué dans la barre d’export.
- Tout est traité dans le navigateur ; aucun fichier client n’est envoyé ni versionné.

`fields.js` est généré depuis `js/config.js` d’ExtracTerre (FIELD_DEFS, familles techniques).

DH (ExtracTerre ≥ 2.11) : « DH projet » reçoit le plus défavorable de DH ZT / DH ZNT ; un DH sans type de zone (exports plus anciens) est reporté en DH ZNT, ou en DH ZT si le bâtiment n’a que des logements traversants. Les colonnes DH ZT, DH ZNT, ITE, ITI, Brasseur d’air et Climatisation active sont ajoutées en fin de tableau quand OPERATIONS ne les a pas.

Tests : `node test_recoll.mjs` (données fictives).

## Confort d’été

Onglet **Confort d’été** : par bâtiment, DH des zones traversantes et non traversantes, système constructif, brasseur d’air (Oui / Non), bâtiment climatisé (Oui / Non), exportable en CSV. Valeurs lues dans les colonnes recollées (Tous contrats + ExtracTerre) ; rien n’est ajouté à l’export OPERATIONS.

- Système constructif : « Ossature bois » (dont CLT, bois massif) ; « Béton ou brique + isolation extérieure » si ITE ; « Béton ou brique + isolation intérieure ou isolation répartie » si ITI, monomur ou béton cellulaire.
- Une structure ou une isolation absente, mixte (ITE et ITI) ou hors catégories reste vide ; la raison est dans « À vérifier ».

## ANRU (NPNRU)

Colonnes **ANRU** (Oui / Non) et **Quartier ANRU** ajoutées avant « Recollement », et onglet **ANRU** : carte des bâtiments situés dans un quartier du NPNRU, filtrée par les mentions de l’opération (« Opération: Mentions », cases à cocher).

- Quartiers : les 480 quartiers du NPNRU, 216 d’intérêt national (arrêté du 29 avril 2015) et 264 d’intérêt régional (arrêté du 15 janvier 2019), liste ANCT / ANRU publiée sur data.gouv.fr (COG 2022), avec les périmètres des quartiers prioritaires 2015 (ANCT, data.gouv.fr). Licence Ouverte 2.0. Fichier `data/npnru.json` (contours simplifiés à environ 2 m).
- Bâtiment géolocalisé par ExtracTerre (Latitude / Longitude) : Oui s’il est dans un périmètre ou à 10 m au plus de son bord (distance indiquée dans « Quartier ANRU »), Non sinon.
- Carte (fond IGN sans filtre) : quartiers d’intérêt national en rouille, d’intérêt régional en bleu pointillé ; chaque bâtiment prend la couleur de son quartier.
- « Exporter en CSV » : les bâtiments affichés (mentions cochées), toutes colonnes, séparateur « ; », UTF-8 avec BOM (Excel).
- Sans coordonnées : Non si la commune (code postal + ville) n’a aucun quartier NPNRU ; vide (« à vérifier ») si elle en a un.
- Périmètre strict : la bande de 300 m autour des quartiers n’est pas prise en compte.

## Vérification des « Oui » (onglet Recherches)

Bouton **✔ Vérifier les « Oui »** : chaque réponse Oui / Partiel d'un critère de la grille choisie (sélection de l'onglet
Recherches) est montrée avec son **exigence** et sa **vérification** (document, page, ligne lue et contexte, pour contrôler à la
main dans la source). Deux affichages : **Tableau** (boutons Accepter / Rejeter) ou **Cartes** à glisser (droite = Oui,
gauche = Non, vers le haut = Partiel, vers le bas = Sans objet ; clavier → ← ↑ ↓ ; Retour arrière = annuler). Filtres par critère et par statut (à vérifier, acceptés, rejetés).
Un « Non » compte comme indice contraire (non conforme à l'exigence) ; « Sans objet » (la phrase n'a pas de lien avec l'exigence)
compte comme nul (ni trouvé, ni contraire), noté à part pour corriger les règles ; une réponse « Partiel » est gardée comme partielle (comme dans ExtracTerre, elle
ne compte pas comme trouvée pour le thème) : statistiques, thèmes (recalculés) et CSV. Une décision donnée à une phrase pour une exigence vaut partout où la même phrase est la preuve de cette exigence (toutes
opérations ; la décision propre à une carte l'emporte). Un Oui donné une fois dans une opération vaut pour les cartes en attente de la même opération qui portent sur le même
critère ou montrent la même phrase (ex. 44.2 des fenêtres et du hall) : elles ne sont plus redemandées. Les décisions sont gardées dans le
navigateur (bouton « Tout effacer » pour recommencer ; celles prises avant les règles du 18/11 — Non = contraire, Sans objet = nul —
ont été effacées) et s'exportent / s'importent en fichier JSON (sauvegarde, partage). Le contexte des preuves vient des sessions
exportées par ExtracTerre 3.0.4 ou plus récent.

## D’où vient ce chiffre ? (page `controle/`, ex-« Contrôle des chiffres »)

Retrace un chiffre présenté jusqu’à sa source : quand on demande « ce chiffre, il vient d’où ? », la page donne la source datée, les filtres et le périmètre, marche par marche, avec les dossiers écartés à chaque étape (ex. : export du 02/12/2026 à 09:12 → Région = Bourgogne-Franche-Comté : 98 → − 10 « Annulé » → − 1 « Abandonné » = 87 opérations, dont 70 avec code interne et 17 comptées par n° de contrat).

- Cascade (`controle/trace-core.js`) : source (tableau compilé TotalRecoll ou export Salesforce, date lue dans le nom du fichier, lignes de pied de rapport comptées) → filtres de l’Observatoire relus dans la ligne de périmètre d’Obslide (« Filtres Observatoire : Région, Département, Référentiel, Année de création / de certification, Maître d’ouvrage, Groupe MOA, Avancement » ; Profil, Zonage, analyse croisée et recherche signalés « non rejouables ») → filtres de la slide → une marche par statut de contrat écarté (règle de l’Observatoire : statut du contrat le plus récent) → dossiers créés après la dernière date observée. Résultat : opérations, contrats, logements, avec / sans code interne, empreinte comparée à celle de la slide (= même liste de dossiers qu’à l’export).
- Chaque chiffre de la slide est rattaché à la marche qui le produit (opérations, contrats ou logements) ; le verdict vrai / faux ci-dessous reste en complément.
- Question rapide (sans présentation) : région, département, référentiel, année, MOA, groupe, date limite, et le chiffre opposé (« 98 ») : la page dit à quoi il correspond (ex. « Région = … : 98 opérations, avant l’exclusion des contrats annulés / abandonnés »), sinon qu’il ne correspond à aucune marche.
- Export .xlsx : Source, Cascades, Dossiers écartés (et Chiffres / Synthèse pour une présentation). Tests : `node test_trace.mjs`.

- Entrées : de préférence le tableau compilé de TotalRecoll (bouton « Contrôler une présentation » de la barre d’export : Tous contrats + ExtracTerre, mêmes valeurs et même niveau de fiabilité que « Publier dans l’Observatoire », transmis d’onglet à onglet par un canal BroadcastChannel du même site, rien n’est enregistré ; un nouveau clic met à jour la page de contrôle et recontrôle la présentation) ; sinon « Tous contrats » (.xlsx, .xls Salesforce, .csv / .tsv) déposé dans la page ; la présentation, lue par un pont Apps Script (`controle/Code_Controle_Slides.gs`, manifeste `controle/appsscript.json`, lecture seule des présentations, clé `TR_SLIDES_KEY`, site autorisé `TR_ALLOWED_ORIGINS`). Le code et la procédure d’installation sont affichés dans la page (« Procédure et code du script »).
- Périmètre : Obslide (≥ V29.35) imprime en bas de chaque slide reliée aux données la ligne « Périmètre · Source · données du · dernière date observée · Année (création) · Référentiel · Mentions · Maître d’ouvrage · Statut · N opérations · panel EMPREINTE ». Le contrôle ne garde que les opérations créées jusqu’à la dernière date observée, applique les filtres et compare l’empreinte (même calcul qu’Obslide) : panel identique, ou modifié (dossiers mis à jour depuis l’export → chiffres « à confirmer »). Sans ligne, le périmètre est déduit des textes de la slide (référentiel, nature, année).
- Recalcul indépendant d’Obslide : opérations = code interne, sinon n° de contrat ; mentions = « Opération: Mentions » + colonnes « Mention … » à Oui ; performances = « Opération: Performance » + colonnes « Niveau … ». Chaque chiffre est relié à son libellé (même ligne, sous-ligne, en-tête, année) et recalculé : opérations, logements, bâtiments, contrats, surface, clients, parts (panel, champ renseigné, occurrences), taux d’annulation (statut du contrat), moyennes et médianes techniques.
- Verdicts : Vrai (une définition retrouve le chiffre à l’arrondi affiché) ; Faux (libellé reconnu, au moins 2 autres chiffres de la même colonne suivent une même définition, celui-ci s’en écarte : la bonne valeur est donnée) ; À confirmer (panel modifié, ou définition non reconnue à moins de 25 %) ; Non déduit (légendes, rangs, évolutions, zéros sans définition principale). Export .xlsx (Synthèse, Chiffres).
- Tests : `node test_controle.mjs` (données fictives).
