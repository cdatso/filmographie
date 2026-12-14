# filmographie

La filmographie de Christo Datso, publiée sous `https://www.cdatso.be/filmographie/`.

## D'où vient la page

`index.html`, à la racine de ce dépôt, est générée par `outils/generer-page.py` depuis un classeur
Excel tenu à la main (feuille « Films DB »). Le classeur n'est pas dans ce dépôt et n'y entre
jamais : il porte des colonnes personnelles qui ne sont pas publiées.

Le générateur ne lit que quatorze colonnes : titre, titre original, catégorie, nom de famille du
réalisateur, réalisateur, muet, noir et blanc, durée, année, genres, pays, saison, épisode, nombre
de DVD. Il retire les doublons
stricts, regroupe les saisons et les épisodes sous le titre de leur série, et écrit une page
autoportante : tableau lisible sans JavaScript, tri et filtres par un script écrit dans la page,
aucune ressource externe.

Pour une série, les nombres de saisons et d'épisodes se lisent dans les colonnes « saison » et
« épisode » de ses lignes ; les titres ne servent qu'à défaut (nombres écrits, codes « S1 E1 »,
intervalles « épisodes 1-6 », parties datées). Le nombre de DVD s'affiche à la suite. Une série
documentaire montre aussi, sous son titre, la liste repliable de ses épisodes, parties ou
chapitres. Une cellule de genres sur fond coloré (valeur pas encore relue) n'est pas publiée : la
page affiche « — ».

## Régénérer la page

Sur une copie du classeur, jamais sur l'original :

    python -B -I outils/generer-page.py --classeur <copie.xlsx> --sortie index.html
    python -B -I outils/verifier-page.py --classeur <copie.xlsx> --page index.html

`verifier-page.py` sort en code 0 seulement si tout passe : aucune valeur des colonnes non
publiées dans la page (colonnes désignées par l'empreinte de leur nom, jamais nommées dans ce
dépôt), aucun genre d'une cellule colorée, un détail de série égal à son nombre d'épisodes (ou à sa liste de chapitres),
comptes cohérents, aucune ressource externe, aucun chemin local. La page n'est jamais éditée à la
main.

Prérequis : Python 3 et `openpyxl`.

## Le reste du dépôt

`donnees/` et `supabase/` sont les traces d'un premier prototype (une table Supabase et ses
exports CSV). Ils sont gardés tels quels pour une version future, dynamique, de la page. La page
actuelle ne les lit pas.

Ce dépôt ne contient aucune donnée de compte, aucun chemin de compte, aucune clé.
