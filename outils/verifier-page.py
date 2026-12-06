#!/usr/bin/env python
"""
verifier-page.py -- controle de la page statique de la filmographie.

Interpreteur declare : Python 3.12 (python.exe, PATH). Bibliotheque standard
et openpyxl seuls -- aucune installation.

Code 0 seulement si TOUT passe ; code 1 sinon, chaque echec nomme.

(a) fuite : aucune valeur distincte de six caracteres ou plus des colonnes
    13, 14, 15, 20, 21 et 22 de la feuille "Films DB" (reperees par leur
    numero, jamais nommees ici), absente des onze colonnes publiees,
    n'apparait dans la page ; aucun nom de colonne non publiee (lus a
    l'execution dans la ligne d'en-tete) n'y apparait non plus. Une valeur
    ou un nom deja present, meme en partie, dans une colonne publiee n'est
    pas surveille : il est public par ailleurs ;
(b) comptes : le nombre de lignes du corps du tableau egale N, et
    F + D + C + S = N (nombres relus dans la page) ;
(c) forme : pas de BOM, pas de retour chariot, aucun script ni feuille de
    style ni import externe, aucune URL autre que l'adresse du site ;
(d) identifiants : ni identifiant interne, ni chemin local dans la page.

Usage :
  python -B -I verifier-page.py --classeur <copie.xlsx> --page <index.html>
"""

import argparse
import html
import re
import sys
from pathlib import Path

import openpyxl

FEUILLE = "Films DB"
LIGNE_ENTETE = 3
COLONNES_SURVEILLEES = (13, 14, 15, 20, 21, 22)
LONGUEUR_MIN = 6
URL_ADMISE = "https://www.cdatso.be/"

# Les onze colonnes publiees (memes noms que le generateur).
COLONNES_PUBLIEES = (
    "TITRES", "titre original", "Cat\u00e9gories", "NOM", "r\u00e9alisateur",
    "Muet", "N/B", "dur\u00e9e (min.)", "ann\u00e9e", "genres SC",
    "Pays d'origine",
)

# Motifs interdits en (d), composes a l'execution pour que leur forme
# litterale n'apparaisse pas elle-meme dans les fichiers publies.
ANTISLASH = chr(92)
MOTIFS_INTERDITS = (
    "BKL" + "-",
    "C:" + ANTISLASH,
    ANTISLASH + "Users" + ANTISLASH,
)


def texte(valeur):
    if valeur is None:
        return ""
    return str(valeur).strip()


def lire_classeur(chemin):
    classeur = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    try:
        feuille = classeur[FEUILLE]
        lignes = feuille.iter_rows(values_only=True)
        entete = None
        for numero, valeurs in enumerate(lignes, start=1):
            if numero == LIGNE_ENTETE:
                entete = [texte(v) for v in valeurs]
                break
        publiees = []
        for nom in COLONNES_PUBLIEES:
            if nom not in entete:
                raise SystemExit(f"ERREUR: colonne publiee absente : {nom!r}")
            publiees.append(entete.index(nom))
        noms_non_publies = [n for i, n in enumerate(entete)
                            if n and i not in publiees]
        valeurs_publiees = set()
        surveillees = {c: set() for c in COLONNES_SURVEILLEES}
        for valeurs in lignes:
            valeurs = list(valeurs)
            for i in publiees:
                if i < len(valeurs):
                    valeurs_publiees.add(texte(valeurs[i]))
            for c in COLONNES_SURVEILLEES:
                if c - 1 < len(valeurs):
                    v = texte(valeurs[c - 1])
                    if len(v) >= LONGUEUR_MIN:
                        surveillees[c].add(v)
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
    return entete, noms_non_publies, noms_exclus, surveillees


def controler(classeur, chemin_page):
    echecs = []
    octets = Path(chemin_page).read_bytes()
    page = octets.decode("utf-8")

    # (a) fuite
    entete, noms_non_publies, noms_exclus, surveillees = lire_classeur(classeur)
    print(f"(a) noms de colonnes non publiees deja presents dans une colonne "
          f"publiee, donc non surveilles : {len(noms_exclus)}")
    for c in COLONNES_SURVEILLEES:
        nom = entete[c - 1] if c - 1 < len(entete) else ""
        trouvees = sorted(v for v in surveillees[c]
                          if v in page or html.escape(v) in page)
        print(f"(a) colonne {c} : {len(surveillees[c])} valeurs surveillees, "
              f"{len(trouvees)} trouvees dans la page")
        for v in trouvees:
            echecs.append(f"(a) fuite de la colonne {c} ({nom}) : {v!r}")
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
    for url in re.finditer(r"(?i)\b(?:https?:|ftp:)?//[^\s\"'<>]*", page):
        if url.group(0) != URL_ADMISE:
            echecs.append(f"(c) URL non admise : {url.group(0)!r}")
    print("(c) forme controlee")

    # (d) identifiants
    for motif in MOTIFS_INTERDITS:
        if motif in page:
            echecs.append(f"(d) motif interdit dans la page : {motif!r}")
    print("(d) identifiants controles")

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
