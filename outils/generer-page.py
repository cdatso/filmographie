#!/usr/bin/env python
"""
generer-page.py -- page statique de la filmographie, depuis le classeur.

Interpreteur declare : Python 3.12 (python.exe, PATH). Bibliotheque standard
et openpyxl seuls -- aucune installation.

Lit la feuille "Films DB" d'une COPIE du classeur (en-tete cherche dans les
cinq premieres lignes : la ligne qui porte "TITRES"), en lecture seule, et ecrit
un index.html autoportant : tableau HTML lisible sans JavaScript, tri et filtres
par un script ecrit dans la page, aucune ressource externe.

Seules dix-sept colonnes sont lues, reperees par leur nom (COLONNES
ci-dessous), plus, lues a part (hors COLONNES), la colonne des grands realisateurs et les quatre colonnes de
visionnage (date de derniere vision, in LIB, canal de premiere vision, canal de last time). Aucune autre colonne
n'est lue.

Production, interpretes et fiche : une cellule sur fond colore (valeur
douteuse, non relue) n'est jamais publiee (la page affiche un tiret, ou un
titre sans lien) ; le rapport compte ces cellules. Le titre devient un lien
vers la fiche (nouvel onglet) seulement si l'adresse est en https et que son
domaine est l'un de DOMAINES_FICHE. Une serie affiche les valeurs de sa
ligne generique.

Pour les series, les colonnes "saison" et "episode" font foi ; les titres ne
servent que si elles ne donnent rien (desaccords listes au rapport) :
  saison : "saison N" (partie ignoree), "saison unique" (= 1) sur les lignes,
    "N saisons" sur la ligne generique ; les numeros distincts se comptent ;
  episode : "N ep." sur la ligne generique, sinon la somme des lignes
    ("N ep." = N, "episodes a-b" = b-a+1, un titre = 1, vide = 0) ; deux lignes
    de meme saison et de meme intervalle dans le titre comptent une fois.

Fail-closed : le script n'annonce que ce qu'il a compte ; il sort en code non
nul des qu'un controle echoue (colonne absente, categorie inconnue, comptes
incoherents) et n'ecrit jamais une page partielle (ecriture dans un fichier
temporaire, puis remplacement atomique).

Usage :
  python -B -I generer-page.py --classeur <copie.xlsx> --sortie <index.html>
"""

import argparse
import html
import os
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import openpyxl

FEUILLE = "Films DB"
LIGNES_ENTETE_MAX = 5

# Les quatorze colonnes lues, par leur nom exact dans la ligne d'en-tete.
C_TITRE = "TITRES"
C_ORIGINAL = "titre original"
C_CATEGORIE = "Cat\u00e9gories"
C_NOM = "NOM"
C_REALISATEUR = "r\u00e9alisateur"
C_MUET = "Muet"
C_NB = "N/B"
C_DUREE = "dur\u00e9e (min.)"
C_ANNEE = "ann\u00e9e"
C_GENRES = "genres"
C_PAYS = "Pays d'origine"
C_SAISON = "s\u00e9rie : saison"
C_EPISODE = "s\u00e9rie : \u00e9pisode"
C_DVD = "nbre de DVDs"
C_PROD = "Prod. / Distrib."
C_AVEC = "r\u00f4les principaux"
C_FICHE = "fiche"
# Colonne lue a part (hors COLONNES) : elle ne fait pas partie des dix-sept colonnes du formulaire de saisie.
C_GRANDS = "Grands r\u00e9alisateurs"
MIN_GRANDS = 2
# Colonnes de visionnage, lues a part (hors COLONNES) : date de derniere vision, in LIB, canal de premiere vision
# (reperee par son prefixe : une seule colonne doit le porter) et canal de last time.
C_DATE = "date (dernier visionage)"
C_INLIB = "in LIB ?"
C_CANAL_1 = "canal (1"
C_CANAL_L = "canal (last time)"
NB_CANAUX = 5
COLONNES = (C_TITRE, C_ORIGINAL, C_CATEGORIE, C_NOM, C_REALISATEUR, C_MUET,
            C_NB, C_DUREE, C_ANNEE, C_GENRES, C_PAYS, C_SAISON, C_EPISODE,
            C_DVD, C_PROD, C_AVEC, C_FICHE)
# Les seuls domaines vers lesquels un titre peut pointer.
DOMAINES_FICHE = ("fr.wikipedia.org", "en.wikipedia.org", "www.wikidata.org",
                  "www.allocine.fr", "www.imdb.com")

# Categories (R-4 et R-6).
SERIE = "S\u00e9rie"
SERIE_DOC = "S\u00e9rie documentaire"
MINI_SERIE = "Mini-s\u00e9rie"
DOC_TV = "S\u00e9rie documentaire TV"
GENERIQUES = {SERIE, SERIE_DOC}
DETAILS = {"S\u00e9rie (saison)", "S\u00e9rie (\u00e9pisode)",
           "S\u00e9rie documentaire TV", MINI_SERIE}
FAMILLE_FILMS = {"Film", "Long-m\u00e9trage d'animation", "T\u00e9l\u00e9film",
                 "Film DTV (direct-to-video)", "Moyen-m\u00e9trage",
                 "Th\u00e9\u00e2tre film\u00e9"}
FAMILLE_DOCS = {"Documentaire", "Documentaire TV", "Documentaire musical", "Emission TV"}
FAMILLE_COURTS = {"Court-m\u00e9trage", "Court-m\u00e9trage documentaire",
                  "Court-m\u00e9trage d'animation"}

TIRET = "\u2014"
TIRET_ANNEES = "\u2013"
# "a" et "an" : articles anglais (decision du 06/12/2026). Le "A" accentue
# des titres francais est une preposition : apres retrait des accents il
# devient "a" ; il n'est retire que s'il etait ecrit sans accent.
ARTICLES = {"le", "la", "les", "un", "une", "the", "a", "an"}


class Arret(Exception):
    """Controle en echec : code non nul, aucune page ecrite."""


# ---------------------------------------------------------------- normalisation

def sans_accents(texte):
    texte = texte.replace("\u0153", "oe").replace("\u0152", "Oe")
    texte = texte.replace("\u00e6", "ae").replace("\u00c6", "Ae")
    decompose = unicodedata.normalize("NFD", texte)
    return "".join(c for c in decompose if not unicodedata.combining(c))


def normaliser(texte):
    """R-3 : minuscules, accents retires, toute suite de caracteres autres que
    lettres et chiffres remplacee par une espace."""
    texte = sans_accents(texte or "").lower()
    texte = re.sub(r"[^0-9a-z]+", " ", texte)
    return texte.strip()


def mots(texte):
    n = normaliser(texte)
    return n.split() if n else []


def cle_recherche(texte):
    """Texte de filtre : minuscules, sans accents (la page applique la meme
    transformation a la saisie)."""
    return sans_accents(texte or "").lower()


def cle_titre(titre):
    """R-8 : titre sans l'article initial, accents ignores."""
    # L'article se lit AVANT le retrait des accents, pour que la preposition
    # francaise "A" accentuee ne soit pas prise pour l'article anglais "a".
    t = (titre or "").lower().strip()
    t = re.sub(r"^l['\u2019]\s*", "", t)
    m = re.match(r"^(\w+)\s+(.*)$", t)
    if m and m.group(1) in ARTICLES:
        t = m.group(2)
    t = sans_accents(t)
    return re.sub(r"[^0-9a-z]+", " ", t).strip()


def texte(valeur):
    if valeur is None:
        return ""
    return str(valeur).strip()


def premiere_annee(valeur):
    """R-7 : une annee double se trie et se filtre sur sa premiere annee."""
    if valeur is None:
        return None
    if isinstance(valeur, int):
        return valeur
    m = re.search(r"\d{4}", str(valeur))
    return int(m.group(0)) if m else None


def toutes_annees(valeur):
    """Toutes les annees d'une cellule ("1967-1968") ; sert aux series."""
    return [int(a) for a in re.findall(r"(?<!\d)(?:18|19|20)\d{2}(?!\d)", texte(valeur))]


def nombre_entier(valeur):
    m = re.fullmatch(r"(\d+)(?:\.0)?", texte(valeur))
    return int(m.group(1)) if m else None


# ---------------------------------------------------------------- lecture

def est_coloree(cellule):
    """Vrai si la cellule porte un fond plein colore (autre que blanc ou sans couleur)."""
    f = getattr(cellule, "fill", None)
    if f is None or not getattr(f, "fill_type", None):
        return False
    rgb = getattr(getattr(f, "fgColor", None), "rgb", None)
    return isinstance(rgb, str) and rgb not in ("00000000", "FFFFFFFF")


def fiche_admise(adresse):
    """L'adresse d'une fiche : https, domaine de DOMAINES_FICHE, aucun caractere d'espacement ni guillemet."""
    m = re.match(r"https://([^/\s\"'<>]+)/[^\s\"<>]*$", adresse or "")
    return bool(m) and m.group(1).lower() in DOMAINES_FICHE


def lire_date(valeur, numero):
    """Date d'une cellule de visionnage : une vraie date (heure ignoree) ; None si la cellule est vide ; toute autre forme arrete."""
    if valeur is None or texte(valeur) == "":
        return None
    if isinstance(valeur, datetime):
        return valeur.date()
    if isinstance(valeur, date):
        return valeur
    raise Arret(f"date de visionnage illisible a la ligne {numero}")


def lire_classeur(chemin):
    classeur = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    try:
        if FEUILLE not in classeur.sheetnames:
            raise Arret(f"feuille absente : {FEUILLE!r}")
        feuille = classeur[FEUILLE]
        entete, ligne_entete = None, 0
        premieres = feuille.iter_rows(max_row=LIGNES_ENTETE_MAX, values_only=True)
        for numero, valeurs in enumerate(premieres, start=1):
            noms = [texte(v) for v in valeurs]
            if C_TITRE in noms:
                entete, ligne_entete = noms, numero
                break
        if entete is None:
            raise Arret("ligne d'en-tete introuvable")
        index = {}
        for nom in COLONNES:
            if nom not in entete:
                raise Arret(f"colonne attendue absente : {nom!r}")
            index[nom] = entete.index(nom)
        if C_GRANDS not in entete:
            raise Arret(f"colonne attendue absente : {C_GRANDS!r}")
        i_grands = entete.index(C_GRANDS)
        i_vues = {}
        for cle, nom in (("date", C_DATE), ("inlib", C_INLIB), ("canallast", C_CANAL_L)):
            if entete.count(nom) != 1:
                raise Arret(f"colonne attendue absente ou en double : {nom!r}")
            i_vues[cle] = entete.index(nom)
        premiers = [k for k, nom in enumerate(entete) if nom.startswith(C_CANAL_1)]
        if len(premiers) != 1:
            raise Arret(f"colonne du canal de premiere vision absente ou en double : {len(premiers)}")
        i_vues["canal1"] = premiers[0]
        enregistrements = []
        cellules = feuille.iter_rows(min_row=ligne_entete + 1)
        for numero, rangee in enumerate(cellules, start=ligne_entete + 1):
            valeurs = [c.value for c in rangee]
            def lire(nom):
                i = index[nom]
                return valeurs[i] if i < len(valeurs) else None
            titre = texte(lire(C_TITRE))
            if not titre:
                continue
            duree = lire(C_DUREE)
            # Une cellule de genres sur fond colore (valeur douteuse, non relue) n'est jamais publiee.
            ig = index[C_GENRES]
            genres_colores = ig < len(rangee) and est_coloree(rangee[ig])
            # Meme regle pour la production, les interpretes et la fiche.
            enrichi, colores = {}, {}
            for cle, nom in (("prod", C_PROD), ("avec", C_AVEC), ("fiche", C_FICHE)):
                i = index[nom]
                coloree = i < len(rangee) and est_coloree(rangee[i]) and bool(texte(lire(nom)))
                colores[cle] = coloree
                enrichi[cle] = "" if coloree else texte(lire(nom))
            fiche_refusee = bool(enrichi["fiche"]) and not fiche_admise(enrichi["fiche"])
            if fiche_refusee:
                enrichi["fiche"] = ""
            def vue(cle):
                i = i_vues[cle]
                return valeurs[i] if i < len(valeurs) else None
            canal1, canal_dernier = texte(vue("canal1")), texte(vue("canallast"))
            enregistrements.append({
                "ligne": numero,
                "vue": lire_date(vue("date"), numero),
                "inlib": texte(vue("inlib")),
                "canal1": canal1,
                "canallast": canal_dernier,
                # Canal combine : celui de la derniere vision quand il y en a un, sinon celui de la premiere.
                "canal": canal_dernier or canal1,
                "grand": texte(valeurs[i_grands] if i_grands < len(valeurs) else None).upper() == "Y",
                "titre": titre,
                "original": texte(lire(C_ORIGINAL)),
                "categorie": texte(lire(C_CATEGORIE)),
                "nom": texte(lire(C_NOM)),
                "realisateur": texte(lire(C_REALISATEUR)),
                "muet": texte(lire(C_MUET)).upper() == "Y",
                "nb": texte(lire(C_NB)).upper() == "Y",
                "duree": texte(duree),
                "annee": texte(lire(C_ANNEE)),
                "annee1": premiere_annee(lire(C_ANNEE)),
                "genres": "" if genres_colores else texte(lire(C_GENRES)),
                "genres_colores": genres_colores,
                "pays": texte(lire(C_PAYS)),
                "annees": toutes_annees(lire(C_ANNEE)),
                "saison": texte(lire(C_SAISON)),
                "episode": texte(lire(C_EPISODE)),
                "dvd": texte(lire(C_DVD)),
                "prod": enrichi["prod"],
                "avec": enrichi["avec"],
                "fiche": enrichi["fiche"],
                "colores": colores,
                "fiche_refusee": fiche_refusee,
            })
    finally:
        classeur.close()
    if not enregistrements:
        raise Arret("aucune ligne de donnees")
    return enregistrements


# ---------------------------------------------------------------- R-3 doublons

def retirer_doublons(enregistrements):
    vus = {}
    gardes, retires = [], []
    for e in enregistrements:
        if e["categorie"] in GENERIQUES or e["categorie"] in DETAILS:
            gardes.append(e)
            continue
        cle = (normaliser(e["titre"]), e["annee"], normaliser(e["realisateur"]),
               e["categorie"])
        if cle in vus:
            retires.append((e, vus[cle]))
        else:
            vus[cle] = e
            gardes.append(e)
    return gardes, retires


# ---------------------------------------------------------------- R-4 series

def prefixe_commun(a, b):
    n = 0
    for x, y in zip(a, b):
        if x != y:
            break
        n += 1
    return n


def titre_de_groupe(premiere, k):
    """Plus long debut commun en mots entiers : mots affiches tels qu'ecrits
    dans la premiere ligne du groupe, ponctuation finale retiree."""
    jetons = premiere["titre"].split()
    pris, compte = [], 0
    for jeton in jetons:
        if compte >= k:
            break
        pris.append(jeton)
        compte += len(mots(jeton))
    resultat = " ".join(pris)
    return re.sub(r"[\s\W_]+$", "", resultat) or premiere["titre"]


def regrouper_series(enregistrements):
    generiques = [e for e in enregistrements if e["categorie"] in GENERIQUES]
    details = [e for e in enregistrements if e["categorie"] in DETAILS]
    autres = [e for e in enregistrements
              if e["categorie"] not in GENERIQUES and e["categorie"] not in DETAILS]
    rattaches = {id(g): [] for g in generiques}
    mots_generiques = [(g, mots(g["titre"])) for g in generiques]
    non_rattaches = []
    for d in details:
        # Une mini-serie a toujours sa propre entree : ni rattachee a une ligne generique, ni groupee.
        if d["categorie"] == MINI_SERIE:
            non_rattaches.append(d)
            continue
        md = mots(d["titre"])
        meilleur, meilleur_n = None, 0
        for g, mg in mots_generiques:
            n = prefixe_commun(md, mg)
            if n > meilleur_n and (n == len(mg) or n >= 3):
                meilleur, meilleur_n = g, n
        if meilleur is None:
            non_rattaches.append(d)
        else:
            rattaches[id(meilleur)].append(d)
    series = []
    for g in generiques:
        series.append({"titre": g["titre"], "base": g, "lignes": rattaches[id(g)],
                       "categorie": g["categorie"], "groupe": False})
    groupes = {}
    ordre = []
    for d in non_rattaches:
        # Cle unique pour une mini-serie (un numero de ligne n'est jamais un mot de titre).
        cle = (MINI_SERIE, d["ligne"]) if d["categorie"] == MINI_SERIE else tuple(mots(d["titre"])[:2])
        if cle not in groupes:
            groupes[cle] = []
            ordre.append(cle)
        groupes[cle].append(d)
    for cle in ordre:
        membres = groupes[cle]
        listes = [mots(m["titre"]) for m in membres]
        k = len(listes[0])
        for autre in listes[1:]:
            k = min(k, prefixe_commun(listes[0], autre))
        categorie = MINI_SERIE if any(m["categorie"] == MINI_SERIE for m in membres) else SERIE
        # Un groupe dont toutes les lignes sont des series documentaires TV est une serie documentaire (detail replie).
        if categorie == SERIE and all(m["categorie"] == DOC_TV for m in membres):
            categorie = SERIE_DOC
        # Le titre d'une mini-serie est celui du classeur, parentheses finales comprises.
        titre_groupe = membres[0]["titre"] if categorie == MINI_SERIE else titre_de_groupe(membres[0], k)
        # Une ligne dont le titre egale celui du groupe, rangee dans une categorie de detail, est la ligne d'ensemble du groupe.
        ensemble = [m for m in membres if normaliser(m["titre"]) == normaliser(titre_groupe)]
        base = ensemble[0] if len(ensemble) == 1 and len(membres) > 1 else None
        series.append({"titre": titre_groupe, "base": base,
                       "lignes": [m for m in membres if m is not base], "categorie": categorie, "groupe": True})
    nb_rattachees = sum(len(s["lignes"]) for s in series if not s["groupe"])
    return autres, series, nb_rattachees, non_rattaches


# ---------------------------------------------------------------- R-5

MOTIFS_SAISON = (
    re.compile(r"saison\s*(\d+)"),
    re.compile(r"(\d+)\s*(?:ere|re|eme|e)\s+saison"),
    re.compile(r"(?<![a-z0-9])s\.?\s?(\d+)(?![0-9])"),
)
MOTIF_N_SAISONS = re.compile(r"(\d+)\s+saisons\b")
MOTIF_N_EPISODES = re.compile(r"(\d+)\s+episodes\b")
MOTIF_N_EP = re.compile(r"\((\d+)\s*ep\.?\)")


def bas(titre):
    return sans_accents(titre).lower()


def numero_saison(titre):
    t = bas(titre)
    for motif in MOTIFS_SAISON:
        m = motif.search(t)
        if m:
            return int(m.group(1))
    return None


def episodes_ligne(titre):
    t = bas(titre)
    m = MOTIF_N_EPISODES.search(t) or MOTIF_N_EP.search(t)
    return int(m.group(1)) if m else None


MOTIF_CODE = re.compile(r"(?<![a-z0-9])s\.?\s?(\d+)\s*\.?\s*e(\d+)(?![0-9])")
MOTIF_INTERVALLE = re.compile(r"episodes?\s+(\d+)\s*-\s*(\d+)")
MOTIF_VOLUME = re.compile(r"(?<![0-9])(\d+)\s+episodes?\s+\d+\s*-\s*\d+")


def codes_episode(titre):
    """Codes d'episode "S1 E1", "S1.E14" : couples (saison, episode)."""
    return {(int(a), int(b)) for a, b in MOTIF_CODE.findall(bas(titre))}


def fins_intervalles(titre):
    return [int(b) for _, b in MOTIF_INTERVALLE.findall(bas(titre))]


def volumes(titre):
    return [int(v) for v in MOTIF_VOLUME.findall(bas(titre))]


def parties(titre):
    """Parties d'un titre : chacune finit par une periode entre parentheses (une annee a quatre chiffres)."""
    return [m.group(0).strip(" ,") for m in re.finditer(r"[^()]*?\([^()]*\d{4}[^()]*\)", titre)]


def reste_du_titre(titre_ligne, titre_serie):
    """Ce que le titre d'une ligne rattachee ajoute au titre de la serie (memes mots en tete retires)."""
    k = prefixe_commun(mots(titre_ligne), mots(titre_serie))
    jetons = titre_ligne.split()
    vus, i = 0, 0
    while i < len(jetons) and vus < k:
        vus += len(mots(jetons[i]))
        i += 1
    return re.sub(r"^[\s,.;:\-\u2013\u2014]+", "", " ".join(jetons[i:]))


RE_SAISON = re.compile(r"^saison\s+(unique|\d+)\b(.*)$")
RE_TOTAL_SAISONS = re.compile(r"^(\d+)\s+saisons?\b")
RE_NOMBRE = re.compile(r"^(\d+)\s*(?:ep\b\.?|episodes?\b)")
RE_PLAGE = re.compile(r"\b(?:episodes?|chapitres?)\s+(\d+)\s*-\s*(\d+)")
RE_PREFIXE_NOMBRE = re.compile(r"^\d+\s*(?:\u00e9p\b\.?|ep\b\.?|\u00e9pisodes?\b|episodes?\b)\s*", re.I)
RE_MARQUE_DETAIL = re.compile(r"^\(d[\u00e9e]tail\)\s*:?\s*", re.I)


def lire_saison(cellule):
    """(numero, partie) pour "saison N" ou "saison unique" ; None sinon."""
    m = RE_SAISON.match(bas(cellule))
    if not m:
        return None
    return (1 if m.group(1) == "unique" else int(m.group(1))), normaliser(m.group(2))


def saisons_colonne(base, lignes):
    if base:
        m = RE_TOTAL_SAISONS.match(bas(base["saison"]))
        if m:
            return int(m.group(1))
    lues = [lire_saison(l["saison"]) for l in ([base] if base else []) + lignes]
    numeros = {x[0] for x in lues if x}
    return len(numeros) if numeros else None


def episodes_colonne(base, lignes):
    if base:
        m = RE_NOMBRE.match(bas(base["episode"]))
        if m:
            return int(m.group(1))
    valeurs = {}
    for l in lignes:
        if not l["episode"]:
            continue
        saison = lire_saison(l["saison"])
        t = bas(l["episode"])
        plage = RE_PLAGE.search(t)
        nombre = RE_NOMBRE.match(t)
        if plage:
            a, b = int(plage.group(1)), int(plage.group(2))
            valeurs[("plage", saison, a, b)] = b - a + 1
        elif nombre:
            du_titre = RE_PLAGE.search(bas(l["titre"]))
            rang = du_titre.groups() if du_titre else l["ligne"]
            valeurs.setdefault(("nombre", saison, rang), int(nombre.group(1)))
        else:
            valeurs[("titre", normaliser(l["episode"]))] = 1
    return sum(valeurs.values()) if valeurs else None


def dvd_serie(base, lignes):
    if base and nombre_entier(base["dvd"]):
        return nombre_entier(base["dvd"])
    total = sum(nombre_entier(l["dvd"]) or 0 for l in lignes)
    return total or None


def detail_du_titre(ligne, titre_serie):
    reste = reste_du_titre(ligne["titre"], titre_serie)
    ps = parties(reste)
    if len(ps) >= 2:
        return [re.sub(r"^\d+\s+", "", ps[0])] + ps[1:]
    m = MOTIF_CODE.search(bas(reste))
    if m:
        code = reste[m.start():m.end()]
        propre = re.sub(r"^[\s\W_]+", "", reste[m.end():])
        return [propre or code.strip()]
    return [reste or ligne["titre"]]


def detail_de_colonne(cellule):
    """Elements lus dans la cellule "episode" ; liste vide si elle n'en porte pas."""
    if not cellule:
        return []
    m = RE_PREFIXE_NOMBRE.match(cellule)
    if m:
        reste = cellule[m.end():].strip()
        marque = RE_MARQUE_DETAIL.match(reste)
        if marque:
            return [x.strip() for x in reste[marque.end():].splitlines() if x.strip()]
        ps = parties(reste)
        if len(ps) >= 2:
            return ps
        return [reste] if reste else []
    reste = re.sub(r"^\d+\s*-\s*", "", cellule).strip()
    return [reste] if reste else []


def detail_serie(s):
    """Elements du detail d'une serie documentaire, dans l'ordre du classeur."""
    elements = []
    for l in s["lignes"]:
        lus = detail_de_colonne(l["episode"])
        # Titre "Nom N ..." (un volume d'un ensemble nomme) dont la cellule ne
        # porte que la fin : on garde le titre, qui nomme l'ensemble.
        reste = reste_du_titre(l["titre"], s["titre"])
        if (len(lus) == 1 and re.match(r"^[^\W\d_]+\s+\d+\s", reste)
                and normaliser(reste).endswith(normaliser(lus[0]))):
            lus = [reste]
        elements.extend(lus or detail_du_titre(l, s["titre"]))
    return elements


def decrire_serie(s):
    base = s["base"]
    lignes = s["lignes"]
    titre_gen = s["titre"]
    t = bas(titre_gen)
    saisons = None
    m = MOTIF_N_SAISONS.search(t)
    numeros = {}
    for ligne in lignes:
        n = numero_saison(ligne["titre"])
        if n is not None and n not in numeros:
            numeros[n] = ligne
    if m:
        saisons = int(m.group(1))
    elif numeros:
        saisons = len(numeros)
    episodes = None
    m = MOTIF_N_EPISODES.search(t)
    if m:
        episodes = int(m.group(1))
    elif numeros:
        valeurs = [episodes_ligne(l["titre"]) for l in numeros.values()]
        if all(v is not None for v in valeurs):
            episodes = sum(valeurs)
    # Regles ajoutees (lecture des titres des lignes rattachees ; aucun nombre ecrit en dur), dans cet
    # ordre, chacune seulement si les precedentes n'ont rien donne :
    #   episodes : codes distincts, puis intervalles, puis parties ; saisons : numeros de volume.
    regle_ep, regle_sa = ("titre ou lignes (regles du 06/12)" if episodes else ""), (
        "titre ou lignes (regles du 06/12)" if saisons else "")
    if episodes is None:
        codes = {c for l in lignes for c in codes_episode(l["titre"])}
        if codes:
            episodes, regle_ep = len(codes), "codes d'episode distincts"
    if episodes is None:
        fins = [b for l in lignes for b in fins_intervalles(l["titre"])]
        if fins:
            episodes, regle_ep = max(fins), "intervalles d'episodes (plus grand b)"
    if episodes is None and any(len(parties(l["titre"])) >= 2 for l in lignes):
        episodes, regle_ep = sum(max(1, len(parties(l["titre"]))) for l in lignes), "parties (periodes entre parentheses)"
    if saisons is None:
        vols = {v for l in lignes for v in volumes(l["titre"])}
        if vols:
            saisons, regle_sa = len(vols), "numeros de volume avant \"episodes a-b\""
    # Les colonnes d'abord ; ce que les titres disaient reste a defaut.
    desaccords = []
    for nom_nombre, lu, des_titres in (("saisons", saisons_colonne(base, lignes), saisons),
                                       ("episodes", episodes_colonne(base, lignes), episodes)):
        if lu is None:
            continue
        regle = regle_sa if nom_nombre == "saisons" else regle_ep
        if des_titres and des_titres != lu:
            desaccords.append((nom_nombre, lu, des_titres, regle))
        if nom_nombre == "saisons":
            saisons, regle_sa = lu, "colonne"
        else:
            episodes, regle_ep = lu, "colonne"
    toutes = ([base] if base else []) + lignes
    annees = [a for e in toutes for a in e["annees"]]
    if annees:
        a, b = min(annees), max(annees)
        annee = str(a) if a == b else f"{a}{TIRET_ANNEES}{b}"
        annee1 = a
    else:
        annee, annee1 = "", None

    def champ(nom):
        if base and base[nom]:
            return base[nom]
        valeurs = {l[nom] for l in lignes}
        if len(valeurs) == 1:
            return valeurs.pop()
        return ""

    premiere = base if base else lignes[0]
    dates = [e["vue"] for e in toutes if e["vue"]]
    return {
        "titre": titre_gen,
        "original": "",
        "saisons": saisons,
        "episodes": episodes,
        "categorie": s["categorie"],
        "nom": champ("nom"),
        "realisateur": champ("realisateur"),
        "muet": premiere["muet"],
        "nb": premiere["nb"],
        "duree": "",
        "annee": annee,
        "annee1": annee1,
        "genres": champ("genres"),
        "pays": champ("pays"),
        "serie": True,
        "nb_lignes": len(lignes),
        "regle_saisons": regle_sa,
        "regle_episodes": regle_ep,
        "desaccords": desaccords,
        "dvd": dvd_serie(base, lignes),
        # Production, interpretes et fiche : ceux de la ligne generique seulement.
        "prod": base["prod"] if base else champ("prod"),
        "avec": base["avec"] if base else champ("avec"),
        "fiche": base["fiche"] if base else champ("fiche"),
        # Visionnage : la date la plus recente des lignes ; in LIB et canal comme la production (ligne generique, sinon valeur unique).
        "vue": max(dates) if dates else None,
        "inlib": champ("inlib"),
        "canal": champ("canal"),
        "documentaire": s["categorie"] == SERIE_DOC,
        "detail": detail_serie(s) if s["categorie"] == SERIE_DOC and lignes else [],
    }


# ---------------------------------------------------------------- R-6

def famille(categorie, serie):
    if serie:
        return "S"
    if categorie in FAMILLE_FILMS:
        return "F"
    if categorie in FAMILLE_DOCS:
        return "D"
    if categorie in FAMILLE_COURTS:
        return "C"
    raise Arret(f"cat\u00e9gorie inconnue : {categorie!r}")


# ---------------------------------------------------------------- page

def grands_realisateurs(enregistrements):
    """(nom, nombre de lignes cochees) des realisateurs qui ont au moins MIN_GRANDS lignes cochees, par ordre alphabetique
    du nom de famille (colonne NOM, le plus courant parmi leurs lignes), puis du nom complet."""
    comptes, familles = {}, {}
    for e in enregistrements:
        if e["grand"] and e["realisateur"]:
            comptes[e["realisateur"]] = comptes.get(e["realisateur"], 0) + 1
            if e["nom"]:
                vus = familles.setdefault(e["realisateur"], {})
                vus[e["nom"]] = vus.get(e["nom"], 0) + 1

    def famille(nom):
        vus = familles.get(nom)
        return max(vus.items(), key=lambda x: (x[1], x[0]))[0] if vus else nom

    liste = [(nom, n) for nom, n in comptes.items() if n >= MIN_GRANDS]
    liste.sort(key=lambda x: (normaliser(famille(x[0])), normaliser(x[0])))
    return liste


def etiquettes(valeurs):
    """Pour chaque ecriture (cle normalisee : casse et accents ignores), la graphie la plus frequente du classeur."""
    comptes = {}
    for v in valeurs:
        if v and normaliser(v):
            c = comptes.setdefault(normaliser(v), {})
            c[v] = c.get(v, 0) + 1
    return {k: max(c.items(), key=lambda x: (x[1], x[0]))[0] for k, c in comptes.items()}


def vues_par_canal(entrees):
    """Les NB_CANAUX canaux les plus frequents de la colonne Canal de la page : [(canal, nombre d'entrees)], les egalites par ordre alphabetique."""
    comptes = {}
    for e in entrees:
        if e["canal"]:
            comptes[e["canal"]] = comptes.get(e["canal"], 0) + 1
    liste = sorted(comptes.items(), key=lambda x: (-x[1], normaliser(x[0]), x[0]))
    return liste[:NB_CANAUX]


def cle_defaut(e):
    nom = normaliser(e["nom"])
    return (nom == "", nom, e["annee1"] is None, e["annee1"] or 0, cle_titre(e["titre"]))


RE_MENTION_DVD = re.compile(r"\s*\(\s*(\d+)\s*DVDs?\s*\)\s*$", re.I)


def retirer_mention_dvd(original):
    """Titre original sans la mention (n DVD) finale, et le nombre qu'elle citait (None s'il n'y en a pas)."""
    m = RE_MENTION_DVD.search(original or "")
    if not m:
        return original, None
    return original[:m.start()].rstrip(), int(m.group(1))


def cellule(valeur):
    return html.escape(valeur) if valeur else TIRET


def ligne_html(e, i):
    titre = html.escape(e["titre"])
    original, n_dvd_titre = retirer_mention_dvd(e["original"])
    if e.get("fiche") and fiche_admise(e["fiche"]):
        titre = (f'<a href="{html.escape(e["fiche"])}" target="_blank" rel="noopener">'
                 f"{titre}</a>")
    if e.get("serie"):
        infos = []
        if e["saisons"]:
            infos.append(f"{e['saisons']} saison" + ("s" if e["saisons"] > 1 else ""))
        if e["episodes"]:
            infos.append(f"{e['episodes']} \u00e9pisode" + ("s" if e["episodes"] > 1 else ""))
        if e["dvd"]:
            infos.append(f"{e['dvd']} DVD")
        if infos:
            titre += f'<br><span class="info">{html.escape(", ".join(infos))}</span>'
        if e.get("detail"):
            items = "".join(f"<li>{html.escape(x)}</li>" for x in e["detail"])
            titre += f'<details class="detail"><summary>D\u00e9tail</summary><ol>{items}</ol></details>'
    elif original and normaliser(original) != normaliser(e["titre"]):
        titre += f'<br><i class="orig">{html.escape(original)}</i>'
    if not e.get("serie"):
        n_dvd = nombre_entier(e["dvd"]) or n_dvd_titre
        if n_dvd:
            titre += f'<br><span class="info">{n_dvd} DVD</span>'
    marques = []
    if e["muet"]:
        marques.append("muet")
    if e["nb"]:
        marques.append("nb")
    categorie = html.escape(e["categorie"])
    if marques:
        categorie += f' <span class="marque">({" / ".join(marques)})</span>'
    duree = TIRET if e.get("serie") else cellule(e["duree"])
    recherche_titre = cle_recherche(e["titre"] + " " + original)
    vue = e["vue"].strftime("%d/%m/%Y") if e.get("vue") else ""
    vue_iso = e["vue"].isoformat() if e.get("vue") else ""
    attributs = (
        f' data-i="{i}"'
        f' data-sn="{html.escape(normaliser(e["nom"]))}"'
        f' data-st="{html.escape(cle_titre(e["titre"]))}"'
        f' data-sc="{html.escape(normaliser(e["categorie"]))}"'
        f' data-y="{e["annee1"] if e["annee1"] is not None else ""}"'
        f' data-c="{html.escape(e["categorie"])}"'
        f' data-r="{html.escape(cle_recherche(e["realisateur"]))}"'
        f' data-t="{html.escape(recherche_titre)}"'
        f' data-g="{html.escape(cle_recherche(e["genres"]))}"'
        f' data-p="{html.escape(cle_recherche(e["pays"]))}"'
        f' data-pr="{html.escape(cle_recherche(e["prod"]))}"'
        f' data-av="{html.escape(cle_recherche(e["avec"]))}"'
        f' data-dv="{vue}"'
        f' data-dt="{vue_iso}"'
        f' data-l="{html.escape(e["inlib"])}"'
        f' data-ln="{html.escape(normaliser(e["inlib"]))}"'
        f' data-k="{html.escape(e["canal"])}"'
        f' data-kn="{html.escape(normaliser(e["canal"]))}"'
    )
    return (
        f"<tr{attributs}>"
        f"<td>{cellule(e['realisateur'])}</td>"
        f"<td>{titre}</td>"
        f"<td>{cellule(e['annee'])}</td>"
        f"<td>{duree}</td>"
        f"<td>{cellule(e['genres'])}</td>"
        f"<td>{cellule(e['pays'])}</td>"
        f"<td>{cellule(e['prod'])}</td>"
        f"<td>{cellule(e['avec'])}</td>"
        f"<td>{categorie}</td>"
        f"<td>{cellule(vue)}</td>"
        f"<td>{cellule(e['inlib'])}</td>"
        f"<td>{cellule(e['canal'])}</td>"
        "</tr>"
    )


CSS = """
:root { color-scheme: light dark; }
* { box-sizing: border-box; }
body {
  margin: 0;
  font-family: Georgia, "Times New Roman", serif;
  background: #faf8f4;
  color: #1a1a1a;
  padding: 2rem 1.5rem 3rem;
}
header { max-width: 72rem; margin: 0 auto 1.5rem; }
.mark {
  font-size: 0.78rem;
  letter-spacing: 0.32em;
  text-transform: uppercase;
  color: #7d6629;
  margin: 0 0 0.8rem;
}
.mark a { color: inherit; }
h1 { font-size: clamp(1.7rem, 4vw, 2.4rem); font-weight: 400; margin: 0; }
.stats { margin: 0.8rem 0 0; font-size: 1rem; }
main { max-width: 72rem; margin: 0 auto; }
.outils {
  display: flex; flex-wrap: wrap; gap: 0.6rem 1.2rem; align-items: center;
  margin: 0 0 0.8rem; font-family: system-ui, sans-serif; font-size: 0.85rem;
}
.outils button {
  font: inherit; padding: 0.3rem 0.8rem; border: 1px solid #b8993f;
  background: transparent; color: inherit; border-radius: 2px; cursor: pointer;
}
.table-wrap {
  overflow-x: auto;
  border: 1px solid #b8993f;
  border-radius: 2px;
}
.defil-haut { overflow-x: auto; overflow-y: hidden; position: sticky; top: 0; z-index: 3; height: 17px; margin: 0 0 2px; background: #faf8f4; }
.defil-haut > div { height: 1px; }
table { border-collapse: collapse; width: 100%; min-width: 56rem; }
caption {
  text-align: left;
  caption-side: top;
  padding: 0.9rem 1rem;
  font-size: 0.92rem;
  color: #555555;
  border-bottom: 1px solid #b8993f;
}
th, td { padding: 0.55rem 0.9rem; text-align: left; vertical-align: top; }
thead th {
  font-weight: 700;
  font-size: 0.85rem;
  letter-spacing: 0.02em;
}
thead tr.filtres th { border-bottom: 1px solid #b8993f; font-weight: 400; padding-top: 0; }
thead button.tri {
  font: inherit; font-weight: 700; padding: 0; border: 0; background: none;
  color: inherit; cursor: pointer; text-align: left;
}
thead button.tri::after { content: " \\2195"; color: #b8993f; }
th[aria-sort="ascending"] button.tri::after { content: " \\2191"; }
th[aria-sort="descending"] button.tri::after { content: " \\2193"; }
.filtres input, .filtres select {
  width: 100%; min-width: 4rem; font: inherit; font-size: 0.8rem;
  padding: 0.2rem 0.3rem; border: 1px solid #c9bb8f; border-radius: 2px;
  background: transparent; color: inherit;
}
.filtres .annees { display: flex; gap: 0.2rem; }
.filtres .annees input { min-width: 3.4rem; }
tbody tr + tr { border-top: 1px solid #e4ddcb; }
.marque, .info { color: #555555; font-size: 0.85rem; }
.orig { color: #555555; }
tbody a { color: inherit; text-decoration-color: #b8993f; }
footer {
  max-width: 72rem;
  margin: 2rem auto 0;
  font-family: system-ui, sans-serif;
  font-size: 0.75rem;
  color: #555555;
}
footer a { color: inherit; }
.entete { display: grid; grid-template-columns: minmax(0, 1fr) minmax(16rem, 24rem); gap: 1rem 2rem; align-items: start; }
.grands { border: 1px solid #b8993f; border-radius: 2px; padding: 0.6rem 0.8rem; font-family: system-ui, sans-serif; font-size: 0.8rem; }
.grands h2 { font-size: 0.85rem; font-weight: 700; letter-spacing: 0.02em; margin: 0 0 0.2rem; }
.grands .aide { margin: 0 0 0.4rem; color: #555555; }
.grands input { width: 100%; font: inherit; padding: 0.2rem 0.3rem; margin: 0 0 0.4rem; border: 1px solid #c9bb8f; border-radius: 2px; background: transparent; color: inherit; }
.grands ul { list-style: none; margin: 0; padding: 0; max-height: 11rem; overflow-y: auto; }
.grands li[hidden] { display: none; }
.grands button.gr { display: flex; justify-content: space-between; gap: 0.6rem; width: 100%; font: inherit; text-align: left; padding: 0.15rem 0.3rem; border: 0; background: none; color: inherit; cursor: pointer; }
.grands button.gr:hover, .grands button.gr[aria-pressed="true"] { background: #efe8d4; }
.grands button.gr[aria-pressed="true"] { font-weight: 700; }
.grands .n { color: #7d6629; }
table.vues { width: 17rem; max-width: 100%; min-width: 0; margin: 0.8rem 0 0; font-family: system-ui, sans-serif; font-size: 0.8rem; border: 1px solid #b8993f; border-radius: 2px; }
table.vues caption { padding: 0.35rem 0.6rem; font-size: 0.8rem; font-weight: 700; color: inherit; }
table.vues caption .info { font-weight: 400; }
table.vues th, table.vues td { padding: 0.15rem 0.6rem; }
table.vues .n { text-align: right; font-variant-numeric: tabular-nums; }
@media (max-width: 52rem) { .entete { grid-template-columns: minmax(0, 1fr); } }
@media (prefers-color-scheme: dark) {
  body { background: #14140f; color: #f0ede6; }
  .grands .aide { color: #b5b0a6; }
  .grands input { border-color: #5a5236; }
  .grands button.gr:hover, .grands button.gr[aria-pressed="true"] { background: #2a2a20; }
  .grands .n { color: #b8993f; }
  .defil-haut { background: #14140f; }
  .mark { color: #b8993f; }
  caption { color: #b5b0a6; }
  tbody tr + tr { border-top: 1px solid #2a2a20; }
  .marque, .info, .orig { color: #b5b0a6; }
  .filtres input, .filtres select { border-color: #5a5236; }
  .filtres select option { background: #14140f; }
  footer { color: #b5b0a6; }
}
""".strip()

SCRIPT = r"""
(function () {
  var corps = document.querySelector(".table-wrap tbody");
  var lignes = Array.prototype.slice.call(corps.rows);
  var total = lignes.length;
  var compteur = document.getElementById("compteur");
  var entetes = document.querySelectorAll("th[data-tri]");
  var etat = { col: "r", sens: 1 };

  function norm(s) {
    return s.replace(/\u0153/g, "oe").replace(/\u0152/g, "Oe")
      .replace(/\u00e6/g, "ae").replace(/\u00c6/g, "Ae")
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
  }
  function num(v) { return v === "" ? null : parseInt(v, 10); }
  function cles(tr, col) {
    var d = tr.dataset;
    if (col === "r") { return [d.sn, num(d.y), d.st]; }
    if (col === "t") { return [d.st]; }
    if (col === "a") { return [num(d.y)]; }
    if (col === "v") { return [d.dt, d.st]; }
    if (col === "l") { return [d.ln, d.st]; }
    if (col === "k") { return [d.kn, d.st]; }
    return [d.sc];
  }
  function comparer(a, b, sens) {
    for (var i = 0; i < a.length; i++) {
      var x = a[i], y = b[i];
      var vx = (x === "" || x === null), vy = (y === "" || y === null);
      if (vx && vy) { continue; }
      if (vx) { return 1; }
      if (vy) { return -1; }
      if (x < y) { return -sens; }
      if (x > y) { return sens; }
    }
    return 0;
  }
  function trier() {
    var col = etat.col, sens = etat.sens;
    lignes.sort(function (a, b) {
      var c = comparer(cles(a, col), cles(b, col), sens);
      return c !== 0 ? c : parseInt(a.dataset.i, 10) - parseInt(b.dataset.i, 10);
    });
    var f = document.createDocumentFragment();
    lignes.forEach(function (tr) { f.appendChild(tr); });
    corps.appendChild(f);
    entetes.forEach(function (th) {
      if (th.dataset.tri === col) {
        th.setAttribute("aria-sort", sens === 1 ? "ascending" : "descending");
      } else {
        th.setAttribute("aria-sort", "none");
      }
    });
  }
  entetes.forEach(function (th) {
    th.querySelector("button").addEventListener("click", function () {
      if (etat.col === th.dataset.tri) { etat.sens = -etat.sens; }
      else { etat.col = th.dataset.tri; etat.sens = th.dataset.tri === "v" ? -1 : 1; }
      trier();
    });
  });

  var champs = {
    r: document.getElementById("f-r"), t: document.getElementById("f-t"),
    g: document.getElementById("f-g"), p: document.getElementById("f-p"),
    pr: document.getElementById("f-pr"), av: document.getElementById("f-av"),
    dv: document.getElementById("f-dv")
  };
  var choixCat = document.getElementById("f-c");
  var choixLib = document.getElementById("f-l"), choixCan = document.getElementById("f-k");
  var de = document.getElementById("f-de"), a = document.getElementById("f-a");
  function filtrer() {
    var textes = {};
    Object.keys(champs).forEach(function (k) { textes[k] = norm(champs[k].value); });
    var cat = choixCat.value, lib = choixLib.value, can = choixCan.value;
    var min = de.value.trim() === "" ? null : parseInt(de.value, 10);
    var max = a.value.trim() === "" ? null : parseInt(a.value, 10);
    var vus = 0;
    lignes.forEach(function (tr) {
      var d = tr.dataset, ok = true;
      Object.keys(textes).forEach(function (k) {
        if (ok && textes[k] !== "" && d[k].indexOf(textes[k]) === -1) { ok = false; }
      });
      if (ok && cat !== "" && d.c !== cat) { ok = false; }
      if (ok && lib !== "" && d.l !== lib) { ok = false; }
      if (ok && can !== "" && d.k !== can) { ok = false; }
      var y = num(d.y);
      if (ok && min !== null && !isNaN(min) && (y === null || y < min)) { ok = false; }
      if (ok && max !== null && !isNaN(max) && (y === null || y > max)) { ok = false; }
      tr.hidden = !ok;
      if (ok) { vus++; }
    });
    compteur.textContent = vus + (vus < 2 ? " entr\u00e9e affich\u00e9e sur " : " entr\u00e9es affich\u00e9es sur ") + total;
  }
  Object.keys(champs).forEach(function (k) { champs[k].addEventListener("input", filtrer); });
  choixCat.addEventListener("change", filtrer);
  choixLib.addEventListener("change", filtrer);
  choixCan.addEventListener("change", filtrer);
  de.addEventListener("input", filtrer);
  a.addEventListener("input", filtrer);
  document.getElementById("effacer").addEventListener("click", function () {
    Object.keys(champs).forEach(function (k) { champs[k].value = ""; });
    choixCat.value = ""; de.value = ""; a.value = "";
    choixLib.value = ""; choixCan.value = "";
    filtrer();
  });
  var enveloppe = document.querySelector(".table-wrap");
  var barreHaut = document.getElementById("defil-haut");
  if (enveloppe && barreHaut) {
    var cale = barreHaut.firstElementChild;
    var ajusterBarre = function () {
      cale.style.width = enveloppe.scrollWidth + "px";
      barreHaut.hidden = enveloppe.scrollWidth <= enveloppe.clientWidth + 1;
      if (barreHaut.scrollLeft !== enveloppe.scrollLeft) { barreHaut.scrollLeft = enveloppe.scrollLeft; }
    };
    barreHaut.addEventListener("scroll", function () {
      if (enveloppe.scrollLeft !== barreHaut.scrollLeft) { enveloppe.scrollLeft = barreHaut.scrollLeft; }
    });
    enveloppe.addEventListener("scroll", function () {
      if (barreHaut.scrollLeft !== enveloppe.scrollLeft) { barreHaut.scrollLeft = enveloppe.scrollLeft; }
    });
    window.addEventListener("resize", ajusterBarre);
    if (window.ResizeObserver) { new ResizeObserver(ajusterBarre).observe(enveloppe.querySelector("table")); }
    ajusterBarre();
  }
  var panneau = document.querySelector(".grands");
  if (panneau) {
    var champGr = document.getElementById("f-gr");
    var boutonsGr = Array.prototype.slice.call(panneau.querySelectorAll("button.gr"));
    var marquerGr = function () {
      var v = norm(champs.r.value);
      boutonsGr.forEach(function (b) { b.setAttribute("aria-pressed", v !== "" && norm(b.dataset.nom) === v ? "true" : "false"); });
    };
    boutonsGr.forEach(function (b) {
      b.addEventListener("click", function () {
        champs.r.value = norm(champs.r.value) === norm(b.dataset.nom) ? "" : b.dataset.nom;
        filtrer();
        marquerGr();
        document.querySelector("main").scrollIntoView();
      });
    });
    champs.r.addEventListener("input", marquerGr);
    document.getElementById("effacer").addEventListener("click", marquerGr);
    champGr.hidden = false;
    champGr.addEventListener("input", function () {
      var t = norm(champGr.value);
      boutonsGr.forEach(function (b) { b.parentNode.hidden = t !== "" && norm(b.dataset.nom).indexOf(t) === -1; });
    });
  }
  document.querySelector(".outils").hidden = false;
  document.querySelector("tr.filtres").hidden = false;
  filtrer();
})();
""".strip()


def construire_page(entrees, comptes, horodatage, grands=(), vues=()):
    n = len(entrees)
    corps = "\n".join(ligne_html(e, i) for i, e in enumerate(entrees))
    f, d, c, s = comptes["F"], comptes["D"], comptes["C"], comptes["S"]
    stats = (f"{n} entr\u00e9es, dont {f} films, {d} documentaires, "
             f"{c} courts-m\u00e9trages, {s} s\u00e9ries")
    legende = f"g\u00e9n\u00e9r\u00e9 le {horodatage} depuis le classeur {TIRET} {n} entr\u00e9es"
    categories = sorted({e["categorie"] for e in entrees}, key=normaliser)
    options = "".join(f'<option value="{html.escape(x)}">{html.escape(x)}</option>'
                      for x in categories)
    options_l = "".join(f'<option value="{html.escape(x)}">{html.escape(x)}</option>'
                         for x in sorted({e["inlib"] for e in entrees if e["inlib"]}, key=normaliser))
    options_k = "".join(f'<option value="{html.escape(x)}">{html.escape(x)}</option>'
                         for x in sorted({e["canal"] for e in entrees if e["canal"]}, key=normaliser))
    vues_html = ""
    if vues:
        lignes_v = "".join(f'<tr><td>{html.escape(c)}</td><td class="n">{k}</td></tr>' for c, k in vues)
        vues_html = ('<table class="vues" id="vues"><caption>Vues par canal : les cinq premiers<br>'
                     '<span class="info">Une entr\u00e9e compte une vue, au canal de sa derni\u00e8re vision, sinon de la premi\u00e8re.</span></caption>'
                     '<tr><th scope="col">Canal</th><th scope="col" class="n">Vues</th></tr>' + lignes_v + '</table>')
    panneau = ""
    if grands:
        items = "".join(
            f'<li><button type="button" class="gr" data-nom="{html.escape(nom)}"><span>{html.escape(nom)}</span> '
            f'<span class="n">{n}</span></button></li>' for nom, n in grands)
        panneau = ('<aside class="grands" aria-label="Grands r\u00e9alisateurs"><h2>Grands r\u00e9alisateurs</h2>'
                   '<p class="aide">Par ordre alphab\u00e9tique du nom de famille ; nombre de films au classeur ; un clic sur un nom filtre le tableau.</p>'
                   '<input id="f-gr" type="search" placeholder="Filtrer les r\u00e9alisateurs" '
                   'aria-label="Filtrer la liste des grands r\u00e9alisateurs" hidden>'
                   f'<ul>{items}</ul></aside>')
    page = f"""<!doctype html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Filmographie</title>
<style>
{CSS}
</style>
</head>
<body>
<header class="entete">
<div>
<p class="mark"><a href="https://www.cdatso.be/">&larr; Christo Datso</a></p>
<h1>Filmographie</h1>
<p class="stats" id="stats">{html.escape(stats)}</p>
{vues_html}
</div>
{panneau}
</header>
<main>
<div class="outils" hidden>
<span id="compteur" aria-live="polite"></span>
<button type="button" id="effacer">Effacer les filtres</button>
</div>
<div class="defil-haut" id="defil-haut" hidden aria-hidden="true" tabindex="-1"><div></div></div>
<div class="table-wrap">
<table>
<caption>{html.escape(legende)}</caption>
<thead>
<tr>
<th scope="col" data-tri="r" aria-sort="ascending"><button type="button" class="tri">R\u00e9alisateur</button></th>
<th scope="col" data-tri="t" aria-sort="none"><button type="button" class="tri">Titre</button></th>
<th scope="col" data-tri="a" aria-sort="none"><button type="button" class="tri">Ann\u00e9e</button></th>
<th scope="col">Dur\u00e9e (min.)</th>
<th scope="col">Genres</th>
<th scope="col">Pays</th>
<th scope="col">Production</th>
<th scope="col">Avec</th>
<th scope="col" data-tri="c" aria-sort="none"><button type="button" class="tri">Cat\u00e9gorie</button></th>
<th scope="col" data-tri="v" aria-sort="none"><button type="button" class="tri">Derni\u00e8re vision</button></th>
<th scope="col" data-tri="l" aria-sort="none"><button type="button" class="tri">In LIB</button></th>
<th scope="col" data-tri="k" aria-sort="none"><button type="button" class="tri">Canal</button></th>
</tr>
<tr class="filtres" hidden>
<th><input id="f-r" type="search" aria-label="Filtrer par r\u00e9alisateur"></th>
<th><input id="f-t" type="search" aria-label="Filtrer par titre"></th>
<th><span class="annees"><input id="f-de" type="number" placeholder="de" aria-label="Ann\u00e9e minimale"><input id="f-a" type="number" placeholder="\u00e0" aria-label="Ann\u00e9e maximale"></span></th>
<th></th>
<th><input id="f-g" type="search" aria-label="Filtrer par genres"></th>
<th><input id="f-p" type="search" aria-label="Filtrer par pays"></th>
<th><input id="f-pr" type="search" aria-label="Filtrer par production"></th>
<th><input id="f-av" type="search" aria-label="Filtrer par interpr\u00e8tes"></th>
<th><select id="f-c" aria-label="Filtrer par cat\u00e9gorie"><option value="">Toutes</option>{options}</select></th>
<th><input id="f-dv" type="search" placeholder="jj/mm/aaaa" aria-label="Filtrer par date de derni\u00e8re vision"></th>
<th><select id="f-l" aria-label="Filtrer par In LIB"><option value="">Tous</option>{options_l}</select></th>
<th><select id="f-k" aria-label="Filtrer par canal"><option value="">Tous</option>{options_k}</select></th>
</tr>
</thead>
<tbody>
{corps}
</tbody>
</table>
</div>
</main>
<footer>
<p><a href="/">cdatso.be</a></p>
</footer>
<script>
{SCRIPT}
</script>
</body>
</html>
"""
    return page


# ---------------------------------------------------------------- principal

def generer(classeur, sortie):
    enregistrements = lire_classeur(classeur)
    lus = len(enregistrements)
    gardes, doublons = retirer_doublons(enregistrements)
    autres, series, nb_rattachees, non_rattaches = regrouper_series(gardes)

    entrees = []
    for e in autres:
        e = dict(e)
        e["serie"] = False
        entrees.append(e)
    for s in series:
        entrees.append(decrire_serie(s))
    entrees.sort(key=cle_defaut)

    comptes = {"F": 0, "D": 0, "C": 0, "S": 0}
    for e in entrees:
        comptes[famille(e["categorie"], e.get("serie", False))] += 1
    n = len(entrees)
    if sum(comptes.values()) != n:
        raise Arret("F + D + C + S differe de N")
    nb_details = sum(1 for e in gardes if e["categorie"] in DETAILS)
    if nb_rattachees + len(non_rattaches) != nb_details:
        raise Arret("lignes de detail mal comptees")
    if len(autres) + len(series) != n:
        raise Arret("entrees mal comptees")

    horodatage = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    grands = grands_realisateurs(enregistrements)
    # Une meme ecriture (casse, accents) n'est montree que sous sa graphie la plus frequente du classeur.
    graphies = etiquettes([e["canal1"] for e in enregistrements] + [e["canallast"] for e in enregistrements])
    graphies_lib = etiquettes([e["inlib"] for e in enregistrements])
    for e in entrees:
        e["canal"] = graphies.get(normaliser(e["canal"]), e["canal"])
        e["inlib"] = graphies_lib.get(normaliser(e["inlib"]), e["inlib"])
    vues = vues_par_canal(entrees)
    page = construire_page(entrees, comptes, horodatage, grands, vues)
    nb_tr = page.count("<tr data-i=")
    if nb_tr != n:
        raise Arret(f"{nb_tr} lignes de corps pour N = {n}")

    sortie = Path(sortie)
    temporaire = sortie.with_name(sortie.name + ".tmp")
    temporaire.write_bytes(page.encode("utf-8"))
    os.replace(temporaire, sortie)

    print("=== rapport generer-page.py (fail-closed) ===")
    print(f"lignes de donnees lues : {lus}")
    print(f"cellules de genres colorees (non publiees) : {sum(1 for e in enregistrements if e['genres_colores'])}")
    for cle, nom in (("prod", "production"), ("avec", "interpretes"), ("fiche", "fiche")):
        print(f"cellules {nom} colorees (non publiees) : {sum(1 for e in enregistrements if e['colores'][cle])} ; "
              f"publiees : {sum(1 for e in enregistrements if e[cle])}")
    print(f"fiches refusees (domaine non admis ou adresse mal formee) : "
          f"{sum(1 for e in enregistrements if e['fiche_refusee'])}")
    print(f"titres en lien dans la page : {page.count(' target=' + chr(34) + '_blank' + chr(34))}")
    print(f"doublons stricts retires : {len(doublons)}")
    print(f"visionnage (entrees de la page) : dates {sum(1 for e in entrees if e['vue'])}, "
          f"in LIB {sum(1 for e in entrees if e['inlib'])}, canal {sum(1 for e in entrees if e['canal'])}")
    print("vues par canal (cinq premiers) : " + ", ".join(f"{c} {k}" for c, k in vues))
    print(f"grands realisateurs affiches : {len(grands)} (au moins {MIN_GRANDS} lignes cochees) ; "
          f"lignes cochees : {sum(1 for e in enregistrements if e['grand'])}")
    for e, premiere in doublons:
        print(f"  ligne {e['ligne']} (doublon de la ligne {premiere['ligne']})")
    print(f"lignes de detail de series : {nb_details}, rattachees : {nb_rattachees}, "
          f"non rattachees : {len(non_rattaches)}")
    print(f"entrees de series : {len(series)} (lignes generiques "
          f"{sum(1 for s in series if not s['groupe'])}, groupes "
          f"{sum(1 for s in series if s['groupe'])})")
    vues = [e for e in entrees if e.get("serie")]
    ecarts = [(e["titre"], x) for e in vues for x in e["desaccords"]]
    print(f"desaccords colonne / titres : {len(ecarts)}")
    for titre, (nombre, lu, des_titres, regle) in ecarts:
        print(f"  {titre} : {nombre} colonne={lu}, titres={des_titres} ({regle})")
    ignorees = [e for e in enregistrements
                if e["saison"] and (e["categorie"] in GENERIQUES or e["categorie"] in DETAILS)
                and not lire_saison(e["saison"]) and not RE_TOTAL_SAISONS.match(bas(e["saison"]))]
    print(f"cellules 'saison' de forme ignoree : {len(ignorees)}")
    for e in ignorees:
        print(f"  ligne {e['ligne']} : {e['saison']!r}")
    print(f"N = {n} ; F = {comptes['F']} ; D = {comptes['D']} ; "
          f"C = {comptes['C']} ; S = {comptes['S']}")
    print(f"lignes de corps ecrites : {nb_tr}")
    print(f"horodatage de la legende : {horodatage}")
    print(f"fichier ecrit : {sortie} ({sortie.stat().st_size} octets)")


def main():
    parseur = argparse.ArgumentParser(description="Genere index.html depuis une copie du classeur.")
    parseur.add_argument("--classeur", required=True, help="copie du classeur (.xlsx)")
    parseur.add_argument("--sortie", required=True, help="index.html a ecrire")
    args = parseur.parse_args()
    try:
        generer(args.classeur, args.sortie)
    except Arret as exc:
        print(f"ERREUR: {exc} -- page NON ecrite", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
