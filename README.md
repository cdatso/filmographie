# filmographie

La filmographie de Christo Datso, publiée sous `https://www.cdatso.be/filmographie/`.

## D'où vient la page

`index.html`, à la racine de ce dépôt, est générée par `outils/generer-page.py` depuis un classeur
Excel tenu à la main (feuille « Films DB »). Le classeur n'est pas dans ce dépôt et n'y entre
jamais : il porte des colonnes personnelles qui ne sont pas publiées.

Le générateur lit dix-sept colonnes : titre, titre original, catégorie, nom de famille du
réalisateur, réalisateur, muet, noir et blanc, durée, année, genres, pays, « série : saison », « série : épisode », nombre
de DVD, production, interprètes principaux, fiche. Il lit aussi, à part, la colonne des grands réalisateurs et quatre colonnes de
visionnage (date de dernière vision, « in LIB », canal de première vision, canal de dernière vision). Il retire les doublons
stricts, regroupe les saisons et les épisodes sous le titre de leur série, et écrit une page
autoportante : tableau lisible sans JavaScript, tri et filtres par un script écrit dans la page,
aucune ressource externe.

La page montre la société de production (colonne « Production ») et les interprètes principaux
(colonne « Avec »), chacun avec son filtre ; le titre est un lien vers la fiche du film (Wikipédia,
Wikidata, AlloCiné ou IMDb seulement), ouvert dans un nouvel onglet. Une série montre les valeurs
de sa ligne générique ; sans ligne générique, elle montre la valeur unique de ses lignes
(production, interprètes, fiche, genres, réalisateur).

En tête de page, le panneau « Grands réalisateurs » liste, par ordre alphabétique du nom de famille,
les réalisateurs qui ont au moins deux lignes cochées dans la colonne du même nom du classeur, avec leur
nombre de lignes cochées ; un clic sur un nom filtre la colonne Réalisateur du tableau. Seuls les noms
et ces nombres sont publiés.

Après la catégorie, le tableau montre trois colonnes de visionnage : la date de dernière vision (jj/mm/aaaa), le lieu de
la bibliothèque (« In LIB ») et le canal, celui de la dernière vision quand il est renseigné, sinon celui de la
première. Chacune se trie (cellules vides en dernier ; la date en commençant par la plus récente) et se filtre. Une série
montre les valeurs de sa ligne générique, sinon la valeur unique de ses lignes ; sa date est la plus récente de ses lignes. Un
petit tableau, en tête de page, donne les cinq canaux les plus fréquents : une entrée compte pour une vue.

Quand le tableau est plus large que la fenêtre, une barre de défilement horizontale placée au-dessus
du tableau (collée en haut de la fenêtre) double celle du bas.

Pour une série, les nombres de saisons et d'épisodes se lisent dans les colonnes « série : saison » et
« série : épisode » de ses lignes ; les titres ne servent qu'à défaut (nombres écrits, codes « S1 E1 »,
intervalles « épisodes 1-6 », parties datées). Le nombre de DVD s'affiche à la suite. Un film, un documentaire ou un court-métrage dont le nombre de DVD est renseigné le porte aussi, en petit sous son titre (« 2 DVD »). À défaut, le nombre cité entre parenthèses à la fin du titre original est utilisé et la mention n'est pas affichée. Une série
documentaire montre aussi, sous son titre, la liste repliable de ses épisodes, parties ou
chapitres. Une cellule de genres, de production, d'interprètes ou de fiche sur fond coloré (valeur
pas encore relue) n'est pas publiée : la page affiche « — », ou un titre sans lien.

## Régénérer la page

Sur une copie du classeur, jamais sur l'original :

    python -B -I outils/generer-page.py --classeur <copie.xlsx> --sortie index.html
    python -B -I outils/verifier-page.py --classeur <copie.xlsx> --page index.html

`verifier-page.py` sort en code 0 seulement si tout passe : aucune valeur des colonnes non
publiées dans la page (colonnes désignées par l'empreinte de leur nom, jamais nommées dans ce
dépôt), aucune valeur d'une cellule colorée (genres, production, interprètes, fiche), un détail
de série égal à son nombre d'épisodes (ou à sa liste de chapitres), comptes cohérents, aucune
ressource externe, aucun lien hors du site et des domaines de fiche admis, aucun chemin local, aucun titre affiché qui porte encore une mention « DVD », aucune entrée de série sans réalisateur, sans genres ni production à la fois, une liste des grands réalisateurs identique à celle du classeur, la barre de défilement du haut, des colonnes de visionnage dont les valeurs existent au classeur et un tableau des canaux conforme à la
colonne Canal de la page. La page n'est jamais éditée à la
main.

Prérequis : Python 3 et `openpyxl`.

## Le reste du dépôt

`donnees/` et `supabase/` sont les traces d'un premier prototype (une table Supabase et ses
exports CSV). Ils sont gardés tels quels pour une version future, dynamique, de la page. La page
actuelle ne les lit pas.

Ce dépôt ne contient aucune donnée de compte, aucun chemin de compte, aucune clé.
