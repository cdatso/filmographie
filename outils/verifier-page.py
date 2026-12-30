#!/usr/bin/env python
"""
verifier-page.py -- controle de la page statique de la filmographie.

Interpreteur declare : Python 3.12 (python.exe, PATH). Bibliotheque standard
et openpyxl seuls -- aucune installation.

Code 0 seulement si TOUT passe ; code 1 sinon, chaque echec nomme.

(a) fuite : aucune valeur distincte de six caracteres ou plus des colonnes
    surveillees de la feuille "Films DB" (designees par l'empreinte SHA-256
    de leur nom d'en-tete : aucun nom n'est ecrit ici ; une colonne surveillee
    absente est une erreur), absente des colonnes publiees, n'apparait
    dans la page ; aucun nom de colonne non publiee (lus a l'execution dans la
    ligne d'en-tete) n'y apparait non plus. Une valeur ou un nom deja present,
    meme en partie, dans une colonne publiee n'est pas surveille : il est
    public par ailleurs ;
(b) comptes : le nombre de lignes du corps du tableau egale N, et
    F + D + C + S = N (nombres relus dans la page) ;
(c) forme : pas de BOM, pas de retour chariot, aucun script ni feuille de
    style ni import externe, aucune URL autre que l'adresse du site ;
(d) identifiants : ni identifiant interne, ni chemin local dans la page ;
(e) genres : une cellule de "genres SC" sur fond colore (valeur douteuse,
    non relue) n'est affichee sur aucune ligne de la page qui lui correspond
    (meme titre, meme annee) ;
(f) series documentaires : le detail repliable compte autant d'elements que
    le nombre d'episodes affiche ; seule exception, un detail qui reprend
    exactement la liste de chapitres d'une cellule "episode" marquee (detail) ;
(g) production, interpretes, fiche : la valeur d'une cellule sur fond colore
    (douteuse, non relue) n'est affichee ni sur la ligne de la page qui lui
    correspond (meme titre, meme annee), ni nulle part dans la page si aucune
    cellule publiee (non coloree) ne porte cette valeur ; une fiche coloree
    n'est le lien d'aucun titre.
(l) visionnage : chaque ligne du corps porte trois cellules de plus (derniere vision, in LIB, canal) dont les valeurs
    existent au classeur (date, in LIB, canal de last time ou, a defaut, de premiere vision) ; pour un film, un
    documentaire ou un court-metrage, ce sont celles d'une ligne du classeur de meme titre et de meme annee (celles de
    la ligne si elle est seule) ; le tableau des vues par canal donne les cinq canaux les plus frequents de la colonne
    Canal de la page, avec leurs nombres.
Les liens de titre sont admis en (c) seulement vers les domaines de
DOMAINES_FICHE, en https.

Usage :
  python -B -I verifier-page.py --classeur <copie.xlsx> --page <index.html>
"""

import argparse
import hashlib
import html
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import openpyxl

FEUILLE = "Films DB"
LIGNES_ENTETE_MAX = 5
# Colonnes surveillees, designees par leur NOM en ligne d'en-tete -- mais ce fichier est public :
# chaque nom y figure par son empreinte SHA-256 (UTF-8), jamais en clair. A l'execution, la colonne
# est celle dont le nom a cette empreinte ; une empreinte sans colonne, ou deux colonnes pour une
# empreinte, est une ERREUR (code non nul). Les trois colonnes que la page montre desormais
# (production, interpretes, fiche) sont sorties de la liste et rejoignent COLONNES_PUBLIEES ; il en va de meme, sur la
# demande de publication du proprietaire du site (15/12/2026), des deux colonnes de canal (index_vues).
COLONNES_SURVEILLEES = (
    "8be51913d5f5bdb44f03a45801b83ad94d5ad4612507c0e56d0e60f921d29094",
    "f24309c4817f65ca524051c328543ce063dbb04c7911f5c013d818dfba983771",
    "66ea03a2c74367408d15858062a7debe9619abcfbc2caa1f9da62736c86c3642",
)
C_GENRES = "genres"
LONGUEUR_MIN = 6
C_GRANDS = "Grands r\u00e9alisateurs"
MIN_GRANDS = 2
URL_ADMISE = "https://www.cdatso.be/"
DOMAINES_FICHE = ("fr.wikipedia.org", "en.wikipedia.org", "www.wikidata.org",
                  "www.allocine.fr", "www.imdb.com")
C_PROD, C_AVEC, C_FICHE = "Prod. / Distrib.", "r\u00f4les principaux", "fiche"
# Colonnes de visionnage, publiees : date de derniere vision, in LIB, canal de premiere vision (reperee par son prefixe),
# canal de last time.
C_DATE, C_INLIB, C_CANAL_1, C_CANAL_L = "date (dernier visionage)", "in LIB ?", "canal (1", "canal (last time)"
NB_CANAUX = 5

# Les colonnes publiees (memes noms que le generateur).
COLONNES_PUBLIEES = (
    "TITRES", "titre original", "Cat\u00e9gories", "NOM", "r\u00e9alisateur",
    "Muet", "N/B", "dur\u00e9e (min.)", "ann\u00e9e", "genres",
    "Pays d'origine", "s\u00e9rie : saison", "s\u00e9rie : \u00e9pisode", "nbre de DVDs",
    C_PROD, C_AVEC, C_FICHE,
)
# Colonnes dont une cellule coloree n'est jamais publiee : sa valeur ne compte pas comme publique.
COLORABLES = ("genres", C_PROD, C_AVEC, C_FICHE)


def index_vues(entete):
    """Indices des colonnes de visionnage : date, in LIB, canal de premiere vision, canal de last time."""
    trouves = []
    for nom in (C_DATE, C_INLIB, C_CANAL_L):
        if entete.count(nom) != 1:
            raise SystemExit(f"ERREUR: colonne de visionnage absente ou en double : {nom!r}")
        trouves.append(entete.index(nom))
    premiers = [k for k, n in enumerate(entete) if n.startswith(C_CANAL_1)]
    if len(premiers) != 1:
        raise SystemExit("ERREUR: colonne du canal de premiere vision absente ou en double")
    return [trouves[0], trouves[1], premiers[0], trouves[2]]


def url_admise(url):
    if url == URL_ADMISE:
        return True
    m = re.match(r"https://([^/\s\"'<>]+)/", url)
    return bool(m) and m.group(1).lower() in DOMAINES_FICHE
RE_CHAPITRES = re.compile(r"\(d[\u00e9e]tail\)\s*:?\s*", re.I)

# Motifs interdits en (d), composes a l'execution pour que leur forme
# litterale n'apparaisse pas elle-meme dans les fichiers publies.
ANTISLASH = chr(92)
MOTIFS_INTERDITS = (
    "BKL" + "-",
    "C:" + ANTISLASH,
    ANTISLASH + "Users" + ANTISLASH,
)


# Aucune mention DVD n'est toleree dans un titre ni dans un titre original affiche.
EXCEPTIONS_DVD = ()


def texte(valeur):
    if valeur is None:
        return ""
    return str(valeur).strip()


def lire_classeur(chemin):
    classeur = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuille = classeur[FEUILLE]
        entete, ligne_entete = None, 0
        premieres = feuille.iter_rows(max_row=LIGNES_ENTETE_MAX, values_only=True)
        for numero, valeurs in enumerate(premieres, start=1):
            noms = [texte(v) for v in valeurs]
            if "TITRES" in noms:
                entete, ligne_entete = noms, numero
                break
        if entete is None:
            raise SystemExit("ERREUR: ligne d'en-tete introuvable")
        publiees = []
        for nom in COLONNES_PUBLIEES:
            if nom not in entete:
                raise SystemExit(f"ERREUR: colonne publiee absente : {nom!r}")
            publiees.append(entete.index(nom))
        publiees += index_vues(entete)
        noms_non_publies = [n for i, n in enumerate(entete)
                            if n and i not in publiees and n != C_GRANDS]
        empreintes = [hashlib.sha256(n.encode("utf-8")).hexdigest() for n in entete]
        rang = {}
        for k, e in enumerate(COLONNES_SURVEILLEES, start=1):
            if empreintes.count(e) != 1:
                raise SystemExit(f"ERREUR: colonne surveillee n{k} absente ou en double ({empreintes.count(e)})")
            rang[e] = empreintes.index(e)
        ig = entete.index(C_GENRES)
        it, ia = entete.index("TITRES"), entete.index("ann\u00e9e")
        valeurs_publiees = set()
        surveillees = {c: set() for c in COLONNES_SURVEILLEES}
        colorees = []
        enrichies_colorees = []
        sures_par_ligne = set()
        chapitres = []
        i_ep = entete.index("s\u00e9rie : \u00e9pisode")
        i_col = {entete.index(n): n for n in COLORABLES}
        for rangee in feuille.iter_rows(min_row=ligne_entete + 1):
            valeurs = [c.value for c in rangee]
            cel = texte(valeurs[i_ep]) if i_ep < len(valeurs) else ""
            marque = RE_CHAPITRES.search(cel)
            if marque:
                chapitres.append([x.strip() for x in cel[marque.end():].splitlines() if x.strip()])
            for i in publiees:
                if i < len(valeurs):
                    if i in i_col and texte(valeurs[i]) and est_coloree(rangee[i]):
                        if i_col[i] != C_GENRES:
                            enrichies_colorees.append((texte(valeurs[it]), texte(valeurs[ia]),
                                                       i_col[i], texte(valeurs[i])))
                        continue
                    valeurs_publiees.add(texte(valeurs[i]))
                    if i in i_col and texte(valeurs[i]):
                        # meme titre, meme annee, meme valeur sur une ligne NON coloree : la page peut l'afficher
                        sures_par_ligne.add((texte(valeurs[it]), texte(valeurs[ia]), texte(valeurs[i])))
            for c in COLONNES_SURVEILLEES:
                i = rang[c]
                if i < len(valeurs):
                    v = texte(valeurs[i])
                    if len(v) >= LONGUEUR_MIN:
                        surveillees[c].add(v)
            if ig < len(rangee) and texte(valeurs[ig]) and est_coloree(rangee[ig]):
                colorees.append((texte(valeurs[it]), texte(valeurs[ia]), texte(valeurs[ig])))
    finally:
        classeur.close()
    # Une valeur qui figure deja, meme en partie, dans une colonne publiee
    # (un nom de distributeur dans un titre, par exemple) n'est pas une fuite.
    valeurs_publiees.discard("")
    for c in surveillees:
        surveillees[c] = {v for v in surveillees[c]
                          if not any(v in p for p in valeurs_publiees)}
    # Meme regle pour les noms de colonnes non publiees.
    noms_exclus = [n for n in noms_non_publies
                   if any(n in p for p in valeurs_publiees)]
    noms_non_publies = [n for n in noms_non_publies if n not in noms_exclus]
    return (entete, noms_non_publies, noms_exclus, surveillees, colorees, chapitres,
            enrichies_colorees, valeurs_publiees, sures_par_ligne)


def est_coloree(cellule):
    f = getattr(cellule, "fill", None)
    if f is None or not getattr(f, "fill_type", None):
        return False
    rgb = getattr(getattr(f, "fgColor", None), "rgb", None)
    return isinstance(rgb, str) and rgb not in ("00000000", "FFFFFFFF")


def lignes_de_page(page):
    """(titre, annee, genres affiches) de chaque ligne du corps du tableau."""
    sortie = []
    for tr in re.findall(r"<tr data-i=.*?</tr>", page, re.S):
        tds = re.findall(r"<td>(.*?)</td>", tr, re.S)
        if len(tds) >= 5:
            # Le titre peut etre un lien : on n'en garde que le texte.
            titre = html.unescape(re.sub(r"<[^>]+>", "", re.split(r"<br>|<details", tds[1])[0]))
            sortie.append((titre, html.unescape(tds[2]), html.unescape(tds[4]), tr))
    return sortie


def normaliser_alpha(t):
    """Meme cle de tri que le generateur : sans accents ni ligatures, minuscules, tout ce qui n'est pas lettre ou chiffre en espace."""
    t = (t or "").replace(chr(339), "oe").replace(chr(338), "Oe").replace(chr(230), "ae").replace(chr(198), "Ae")
    t = "".join(c for c in unicodedata.normalize("NFD", t) if not unicodedata.combining(c)).lower()
    return re.sub(r"[^0-9a-z]+", " ", t).strip()


def compter_grands(classeur):
    """[(realisateur, nombre de lignes cochees)] des realisateurs qui ont au moins MIN_GRANDS lignes cochees, par ordre
    alphabetique du nom de famille (colonne NOM, le plus courant parmi leurs lignes) puis du nom complet (lecture seule)."""
    wb = openpyxl.load_workbook(classeur, read_only=True, data_only=True)
    try:
        lignes = list(wb[FEUILLE].iter_rows(values_only=True))
    finally:
        wb.close()
    for k, valeurs in enumerate(lignes[:LIGNES_ENTETE_MAX]):
        noms = [texte(v) for v in valeurs]
        if "TITRES" in noms:
            entete, debut = noms, k + 1
            break
    else:
        raise SystemExit("ERREUR: ligne d'en-tete introuvable")
    i_t, i_r, i_g = entete.index("TITRES"), entete.index("r\u00e9alisateur"), entete.index(C_GRANDS)
    i_n = entete.index("NOM")
    comptes, familles = {}, {}
    for valeurs in lignes[debut:]:
        if len(valeurs) > max(i_t, i_r, i_g, i_n) and texte(valeurs[i_t]) and texte(valeurs[i_g]).upper() == "Y" and texte(valeurs[i_r]):
            nom = texte(valeurs[i_r])
            comptes[nom] = comptes.get(nom, 0) + 1
            if texte(valeurs[i_n]):
                vus = familles.setdefault(nom, {})
                vus[texte(valeurs[i_n])] = vus.get(texte(valeurs[i_n]), 0) + 1

    def famille(nom):
        vus = familles.get(nom)
        return max(vus.items(), key=lambda x: (x[1], x[0]))[0] if vus else nom

    liste = [(nom, c) for nom, c in comptes.items() if c >= MIN_GRANDS]
    liste.sort(key=lambda x: (normaliser_alpha(famille(x[0])), normaliser_alpha(x[0])))
    return liste


def lire_vues(classeur):
    """Valeurs du classeur pour (l) : dates (jj/mm/aaaa), in LIB et canaux (ecritures du classeur) ; et, par (titre, annee),
    le nombre de lignes puis les valeurs de ces lignes (dates, in LIB, canaux normalises)."""
    wb = openpyxl.load_workbook(classeur, read_only=True, data_only=True)
    try:
        lignes = list(wb[FEUILLE].iter_rows(values_only=True))
    finally:
        wb.close()
    for k, valeurs in enumerate(lignes[:LIGNES_ENTETE_MAX]):
        noms = [texte(v) for v in valeurs]
        if "TITRES" in noms:
            entete, debut = noms, k + 1
            break
    else:
        raise SystemExit("ERREUR: ligne d'en-tete introuvable")
    i_d, i_l, i_1, i_2 = index_vues(entete)
    i_t, i_a = entete.index("TITRES"), entete.index("ann\u00e9e")
    dates, libs, canaux, par_ligne = set(), set(), set(), {}
    for valeurs in lignes[debut:]:
        if len(valeurs) <= max(i_t, i_a) or not texte(valeurs[i_t]):
            continue
        def v(i):
            return valeurs[i] if i < len(valeurs) else None
        brut = v(i_d)
        d = brut.strftime("%d/%m/%Y") if hasattr(brut, "strftime") else texte(brut)
        lib, c1, c2 = texte(v(i_l)), texte(v(i_1)), texte(v(i_2))
        c = c2 or c1
        for ensemble, valeur in ((dates, d), (libs, lib), (canaux, c1), (canaux, c2)):
            if valeur:
                ensemble.add(valeur)
        cle = (texte(valeurs[i_t]), texte(valeurs[i_a]))
        n, ds, ls, cs = par_ligne.setdefault(cle, [0, set(), set(), set()])
        par_ligne[cle][0] += 1
        for ensemble, valeur in ((ds, d), (ls, lib), (cs, normaliser_alpha(c))):
            if valeur:
                ensemble.add(valeur)
    return dates, libs, canaux, par_ligne


def controler(classeur, chemin_page):
    echecs = []
    octets = Path(chemin_page).read_bytes()
    page = octets.decode("utf-8")

    # (a) fuite
    (entete, noms_non_publies, noms_exclus, surveillees, colorees, chapitres,
     enrichies_colorees, valeurs_publiees, sures_par_ligne) = lire_classeur(classeur)
    print(f"(a) noms de colonnes non publiees deja presents dans une colonne "
          f"publiee, donc non surveilles : {len(noms_exclus)}")
    for k, c in enumerate(COLONNES_SURVEILLEES, start=1):
        trouvees = sorted(v for v in surveillees[c]
                          if v in page or html.escape(v) in page)
        print(f"(a) colonne surveillee n{k} : {len(surveillees[c])} valeurs surveillees, "
              f"{len(trouvees)} trouvees dans la page")
        for v in trouvees:
            echecs.append(f"(a) fuite de la colonne surveillee n{k} : {v!r}")
    # (e) genres colores : la ligne de la page qui correspond (titre, annee) n'affiche pas ces genres
    rangs = lignes_de_page(page)
    fuites_g = 0
    for titre, annee, genres in colorees:
        for t, a, g, _ in rangs:
            if t == titre and a == (annee or "\u2014") and g != "\u2014":
                fuites_g += 1
                echecs.append(f"(e) genres d'une cellule coloree affiches sur la ligne de {titre!r}")
    print(f"(e) cellules de genres colorees : {len(colorees)} ; lignes de la page qui les affichent : {fuites_g}")
    # (g) production, interpretes, fiche colores : ni sur leur ligne, ni nulle part s'ils ne sont publics ailleurs
    fuites_l, fuites_p = 0, 0
    for titre, annee, nom, v in enrichies_colorees:
        formes = (v, html.escape(v))
        if (titre, annee, v) in sures_par_ligne:
            continue
        for t, a, _, tr in rangs:
            # la cellule de SA colonne : Production (7e), Avec (8e), ou le lien du titre pour une fiche
            tds = re.findall(r"<td>(.*?)</td>", tr, re.S)
            if nom == C_FICHE:
                zone = " ".join(re.findall(r'<a href="([^"]*)"', tds[1] if len(tds) > 1 else ""))
            else:
                k = 6 if nom == C_PROD else 7
                zone = tds[k] if len(tds) > k else ""
            if t == titre and a == (annee or "\u2014") and any(f in zone for f in formes):
                fuites_l += 1
                echecs.append(f"(g) valeur coloree de {nom!r} affichee sur la ligne de {titre!r}")
        publique = any(v in p for p in valeurs_publiees)
        if not publique and any(f in page for f in formes):
            fuites_p += 1
            echecs.append(f"(g) valeur coloree de {nom!r}, publique nulle part, presente dans la page")
    print(f"(g) cellules colorees de production, interpretes, fiche : {len(enrichies_colorees)} ; "
          f"affichees sur leur ligne : {fuites_l} ; presentes ailleurs sans etre publiques : {fuites_p}")
    # (f) detail des series documentaires : autant d'elements que d'episodes comptes
    ecarts_d = 0
    nb_det = 0
    for titre, _, _, tr in rangs:
        m = re.search(r'<details class="detail">.*?<ol>(.*?)</ol>', tr, re.S)
        if not m:
            continue
        nb_det += 1
        n_li = len(re.findall(r"<li>", m.group(1)))
        e = re.search(r'<span class="info">[^<]*?(\d+) \u00e9pisode', tr)
        textes = [html.unescape(x) for x in re.findall(r"<li>(.*?)</li>", m.group(1), re.S)]
        if e and int(e.group(1)) != n_li and textes not in chapitres:
            ecarts_d += 1
            echecs.append(f"(f) {titre!r} : detail de {n_li} elements pour {e.group(1)} episodes")
    print(f"(f) details de series : {nb_det} ; en desaccord avec le nombre d'episodes : {ecarts_d}")
    noms_trouves = [n for n in noms_non_publies
                    if n in page or html.escape(n) in page]
    print(f"(a) noms de colonnes non publiees : {len(noms_non_publies)}, "
          f"{len(noms_trouves)} trouves dans la page")
    for n in noms_trouves:
        echecs.append(f"(a) nom de colonne non publiee dans la page : {n!r}")

    # (b) comptes
    corps = re.search(r"<tbody>(.*?)</tbody>", page, re.S)
    nb_lignes = len(re.findall(r"<tr[\s>]", corps.group(1))) if corps else -1
    m = re.search(r'<p class="stats" id="stats">(\d+) entr\u00e9es, dont (\d+) films, '
                  r"(\d+) documentaires, (\d+) courts-m\u00e9trages, (\d+) s\u00e9ries</p>",
                  page)
    if not m:
        echecs.append("(b) statistiques d'en-tete introuvables")
    else:
        n, f, d, c, s = (int(x) for x in m.groups())
        print(f"(b) N = {n} ; F = {f} ; D = {d} ; C = {c} ; S = {s} ; "
              f"lignes du corps = {nb_lignes}")
        if f + d + c + s != n:
            echecs.append(f"(b) F + D + C + S = {f + d + c + s}, N = {n}")
        if nb_lignes != n:
            echecs.append(f"(b) {nb_lignes} lignes du corps, N = {n}")

    # (c) forme
    if octets.startswith(b"\xef\xbb\xbf"):
        echecs.append("(c) BOM present")
    if b"\r" in octets:
        echecs.append("(c) retour chariot present")
    for motif in ("<script src", "<link", "@import"):
        if motif in page.lower():
            echecs.append(f"(c) motif interdit : {motif!r}")
    nb_liens = 0
    for url in re.finditer(r"(?i)\b(?:https?:|ftp:)?//[^\s\"'<>]*", page):
        if not url_admise(url.group(0)):
            echecs.append(f"(c) URL non admise : {url.group(0)!r}")
        elif url.group(0) != URL_ADMISE:
            nb_liens += 1
    for a_ in re.findall(r"<a [^>]*>", page):
        if "href=\"https://www.cdatso.be/\"" in a_ or a_ == "<a href=\"/\">":
            continue
        if not re.fullmatch(r'<a href="https://[^"]+" target="_blank" rel="noopener">', a_):
            echecs.append(f"(c) lien de forme non admise : {a_!r}")
    print(f"(c) forme controlee ; liens de titre vers les domaines admis : {nb_liens}")

    # (d) identifiants
    for motif in MOTIFS_INTERDITS:
        if motif in page:
            echecs.append(f"(d) motif interdit dans la page : {motif!r}")
    print("(d) identifiants controles")

    # (h) titres : plus aucune mention DVD dans un titre ni dans un titre original affiche, hors EXCEPTIONS_DVD
    reste = []
    for tr in re.findall(r"<tr data-i=.*?</tr>", page, re.S):
        tds = re.findall(r"<td>(.*?)</td>", tr, re.S)
        if len(tds) < 2:
            continue
        titre = html.unescape(re.sub(r"<[^>]+>", "", re.split(r"<br>|<details", tds[1])[0]))
        origs = [html.unescape(x) for x in re.findall(r'<i class="orig">(.*?)</i>', tds[1], re.S)]
        for affiche in [titre] + origs:
            if re.search(r"\bDVD", affiche, re.I) and affiche not in EXCEPTIONS_DVD:
                reste.append(affiche)
                echecs.append(f"(h) mention DVD laissee dans un titre : {affiche!r}")
    print(f"(h) titres et titres originaux affiches portant DVD, hors {len(EXCEPTIONS_DVD)} exceptions : {len(reste)}")

    # (i) series : une entree de serie ne s'affiche jamais sans realisateur, sans genres et sans production a la fois
    tiret = chr(8212)
    serie, mini = "S" + chr(233) + "rie", "Mini-s" + chr(233) + "rie"
    vides = []
    for tr in re.findall(r"<tr data-i=.*?</tr>", page, re.S):
        tds = re.findall(r"<td>(.*?)</td>", tr, re.S)
        if len(tds) < 9:
            continue
        categorie = html.unescape(re.sub(r"<[^>]+>", "", tds[8])).strip()
        if (categorie.startswith(serie) or categorie.startswith(mini)) and all(tds[i] == tiret for i in (0, 4, 6)):
            titre = html.unescape(re.sub(r"<[^>]+>", "", re.split(r"<br>|<details", tds[1])[0]))
            vides.append(titre)
            echecs.append(f"(i) entree de serie sans realisateur, genres ni production : {titre!r}")
    print(f"(i) entrees de series sans realisateur, genres ni production : {len(vides)}")

    # (j) grands realisateurs : la liste de la page est exactement celle que le classeur donne, dans l'ordre alphabetique du nom de famille
    attendus = compter_grands(classeur)
    lues = [(html.unescape(nom), int(n)) for nom, n in re.findall(
        r'<li><button type="button" class="gr" data-nom="([^"]*)"><span>[^<]*</span> <span class="n">(\d+)</span></button></li>', page)]
    ecarts_j = []
    if dict(lues) != dict(attendus) or len(lues) != len(attendus):
        ecarts_j.append("la liste de la page differe de celle du classeur")
    elif lues != attendus:
        ecarts_j.append("la liste de la page n'est pas dans l'ordre alphabetique du nom de famille")
    for e_ in ecarts_j:
        echecs.append(f"(j) grands realisateurs : {e_}")
    print(f"(j) grands realisateurs : {len(lues)} sur la page, {len(attendus)} attendus, ecarts : {len(ecarts_j)}")

    # (k) tableau : la barre de defilement horizontale du haut est dans la page, juste avant l'enveloppe du tableau
    barre = '<div class="defil-haut" id="defil-haut" hidden aria-hidden="true" tabindex="-1"><div></div></div>\n<div class="table-wrap">' in page
    if not barre:
        echecs.append("(k) barre de defilement horizontale du haut absente")
    print(f"(k) barre de defilement horizontale du haut : {'presente' if barre else 'ABSENTE'}")

    # (l) visionnage : trois cellules de plus par ligne, valeurs du classeur, tableau des vues par canal
    dates_cl, libs_cl, canaux_cl, par_ligne = lire_vues(classeur)
    tiret_l = chr(8212)
    mal_formees, ecarts_l, compte_canal = 0, [], {}
    n_date = n_lib = n_canal = 0
    for tr in re.findall(r"<tr data-i=.*?</tr>", page, re.S):
        tds = re.findall(r"<td>(.*?)</td>", tr, re.S)
        if len(tds) != 12:
            mal_formees += 1
            continue
        titre = html.unescape(re.sub(r"<[^>]+>", "", re.split(r"<br>|<details", tds[1])[0]))
        annee = html.unescape(tds[2])
        categorie = html.unescape(re.sub(r"<[^>]+>", "", tds[8])).strip()
        cellules = [html.unescape(x) for x in tds[9:12]]
        d, lib, can = ("" if x == tiret_l else x for x in cellules)
        attr = {k: html.unescape(m.group(1)) if (m := re.search(r' data-' + k + '="([^"]*)"', tr)) else None
                for k in ("dt", "l", "k")}
        iso = ""
        if d:
            try:
                iso = datetime.strptime(d, "%d/%m/%Y").date().isoformat()
            except ValueError:
                ecarts_l.append(f"date mal formee {d!r} sur la ligne de {titre!r}")
        if (attr["dt"], attr["l"], attr["k"]) != (iso, lib, can):
            ecarts_l.append(f"attributs de tri ou de filtre incoherents avec les cellules sur la ligne de {titre!r}")
        if d and d not in dates_cl:
            ecarts_l.append(f"date {d!r} absente du classeur (ligne de {titre!r})")
        if lib and lib not in libs_cl:
            ecarts_l.append(f"in LIB {lib!r} absent du classeur (ligne de {titre!r})")
        if can and can not in canaux_cl:
            ecarts_l.append(f"canal {can!r} absent du classeur (ligne de {titre!r})")
        n_date, n_lib, n_canal = n_date + bool(d), n_lib + bool(lib), n_canal + bool(can)
        if can:
            compte_canal[can] = compte_canal.get(can, 0) + 1
        if not (categorie.startswith(serie) or categorie.startswith(mini)):
            cle = (titre, annee if annee != tiret_l else "")
            if cle not in par_ligne:
                ecarts_l.append(f"aucune ligne du classeur pour {titre!r}")
                continue
            n, ds, ls, cs = par_ligne[cle]
            for nom_c, valeur, permises in (("date", d, ds), ("in LIB", lib, ls), ("canal", normaliser_alpha(can), cs)):
                if valeur and valeur not in permises:
                    ecarts_l.append(f"{nom_c} {valeur!r} sans rapport avec la ligne du classeur de {titre!r}")
                if not valeur and n == 1 and permises:
                    ecarts_l.append(f"{nom_c} de {titre!r} present au classeur et absent de la page")
    if mal_formees:
        ecarts_l.append(f"{mal_formees} lignes du corps n'ont pas les trois cellules de visionnage (douze cellules attendues)")
    bloc = re.search(r'<table class="vues" id="vues">(.*?)</table>', page, re.S)
    lues_v = []
    if not bloc:
        ecarts_l.append("tableau des vues par canal absent")
    else:
        lues_v = [(html.unescape(c), int(k)) for c, k in re.findall(r'<tr><td>(.*?)</td><td class="n">(\d+)</td></tr>', bloc.group(1))]
    attendues_v = sorted(compte_canal.items(), key=lambda x: (-x[1], normaliser_alpha(x[0]), x[0]))[:NB_CANAUX]
    if bloc and lues_v != attendues_v:
        ecarts_l.append(f"tableau des vues par canal {lues_v} different de la colonne Canal de la page {attendues_v}")
    for e_ in ecarts_l[:20]:
        echecs.append(f"(l) visionnage : {e_}")
    if len(ecarts_l) > 20:
        echecs.append(f"(l) visionnage : {len(ecarts_l) - 20} autres ecarts")
    print(f"(l) visionnage : dates affichees {n_date}, in LIB {n_lib}, canaux {n_canal} ; tableau des canaux : "
          f"{', '.join(f'{c} {k}' for c, k in lues_v)} ; ecarts : {len(ecarts_l)}")

    return echecs


def main():
    parseur = argparse.ArgumentParser(description="Controle la page statique de la filmographie.")
    parseur.add_argument("--classeur", required=True, help="copie du classeur (.xlsx)")
    parseur.add_argument("--page", required=True, help="index.html a controler")
    args = parseur.parse_args()
    echecs = controler(args.classeur, args.page)
    if echecs:
        print(f"=== ECHEC : {len(echecs)} controle(s) en echec ===")
        for e in echecs:
            print(e)
        sys.exit(1)
    print("=== SUCCES : tous les controles passent ===")


if __name__ == "__main__":
    main()
