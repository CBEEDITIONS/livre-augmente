"""Construit les fichiers d'un livre augmente a partir de son dossier source.

Usage : python outils/construire_livre.py <nom-du-livre> <dossier-source> [liste-des-videos.txt]

Le dossier source contient les photos et le fichier correspondance.xlsx (une ligne
par photo : photo, video, titre, sous_titre, texte_fiche). Le script verifie le
fichier, calcule le fichier de reconnaissance targets.mind (dans l'ordre des lignes)
et ecrit livres/<nom-du-livre>/livre.json, lu par la page du scanner.

Si rien n'a change depuis la derniere construction, il ne fait rien.
En cas d'erreur dans le fichier, il s'arrete sans rien modifier.
"""
import base64
import hashlib
import json
import os
import re
import subprocess
import sys
import time

from openpyxl import load_workbook

RACINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTILS = os.path.join(RACINE, "outils")
FEUILLE = "Photos et videos"
COLONNES_OBLIGATOIRES = ["photo", "video", "titre"]
NOM_VALIDE = re.compile(r"^[a-z0-9][a-z0-9._-]*\.[a-z0-9]+$")
VERSION_FORMAT = "2"  # a changer pour forcer une reconstruction de tous les livres


def resume(texte):
    """Affiche un message, et le recopie dans le resume de la tache GitHub."""
    print(texte)
    chemin = os.environ.get("GITHUB_STEP_SUMMARY")
    if chemin:
        with open(chemin, "a", encoding="utf-8") as f:
            f.write(texte + "\n\n")


def lire_correspondance(source):
    chemin = os.path.join(source, "correspondance.xlsx")
    if not os.path.exists(chemin):
        return None, ["Fichier correspondance.xlsx introuvable dans le dossier des photos."]
    wb = load_workbook(chemin, data_only=True)
    if FEUILLE not in wb.sheetnames:
        return None, [f"La feuille « {FEUILLE} » est introuvable dans correspondance.xlsx."]
    ws = wb[FEUILLE]
    entetes = {}
    for cellule in ws[1]:
        if cellule.value:
            entetes[str(cellule.value).strip().lower()] = cellule.column - 1
    erreurs = [f"Colonne « {c} » manquante en ligne 1." for c in COLONNES_OBLIGATOIRES if c not in entetes]
    if erreurs:
        return None, erreurs

    def valeur(ligne, nom):
        i = entetes.get(nom)
        v = ligne[i] if i is not None and i < len(ligne) else None
        return "" if v is None else str(v).strip()

    lignes = []
    # Ligne 1 : noms des colonnes. Ligne 2 : aide. Les donnees commencent en ligne 3.
    for numero, ligne in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        if not any(v not in (None, "") for v in ligne):
            continue
        texte = valeur(ligne, "texte_fiche")
        if "EXEMPLE À REMPLACER" in texte.upper():
            print(f"Ligne {numero} ignoree : c'est la ligne d'exemple du modele.")
            continue
        lignes.append({
            "ligne": numero,
            "photo": valeur(ligne, "photo"),
            "video": valeur(ligne, "video"),
            "titre": valeur(ligne, "titre"),
            "sous_titre": valeur(ligne, "sous_titre"),
            "lignes": [t.strip() for t in texte.splitlines() if t.strip()],
        })
    return lignes, []


def verifier(lignes, source, videos_presentes):
    erreurs = []
    if not lignes:
        return ["Aucune photo dans correspondance.xlsx (les donnees commencent en ligne 3)."]
    vues = {}
    for l in lignes:
        n = l["ligne"]
        for champ in COLONNES_OBLIGATOIRES:
            if not l[champ]:
                erreurs.append(f"Ligne {n} : la colonne « {champ} » est vide.")
        for champ in ("photo", "video"):
            if l[champ] and not NOM_VALIDE.match(l[champ]):
                erreurs.append(
                    f"Ligne {n} : nom de fichier « {l[champ]} » non valide "
                    "(minuscules sans accent, chiffres et tirets, sans espace, avec extension)."
                )
        if l["photo"]:
            if l["photo"] in vues:
                erreurs.append(f"Ligne {n} : la photo « {l['photo']} » est deja utilisee en ligne {vues[l['photo']]}.")
            vues[l["photo"]] = n
            if not os.path.exists(os.path.join(source, l["photo"])):
                erreurs.append(f"Ligne {n} : la photo « {l['photo']} » est absente du dossier des photos.")
        if videos_presentes is not None and l["video"] and l["video"] not in videos_presentes:
            erreurs.append(f"Ligne {n} : la video « {l['video']} » est absente du dossier des videos.")
    return erreurs


def empreinte(lignes, source, url_videos):
    h = hashlib.sha256()
    h.update(VERSION_FORMAT.encode())
    h.update(url_videos.encode())
    for l in lignes:
        h.update(json.dumps({k: v for k, v in l.items() if k != "ligne"}, ensure_ascii=False, sort_keys=True).encode())
        with open(os.path.join(source, l["photo"]), "rb") as f:
            h.update(hashlib.sha256(f.read()).digest())
    return h.hexdigest()


def compiler(photos, source, sortie):
    """Calcule targets.mind avec le compilateur MindAR, dans un navigateur sans ecran."""
    from playwright.sync_api import sync_playwright

    # Les photos sont servies au navigateur depuis un lien place dans outils/.
    lien = os.path.join(OUTILS, "_source")
    if os.path.islink(lien):
        os.unlink(lien)
    os.symlink(os.path.abspath(source), lien)
    serveur = subprocess.Popen(
        [sys.executable, "-m", "http.server", "8770", "--bind", "127.0.0.1"],
        cwd=OUTILS, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    time.sleep(1.5)
    try:
        with sync_playwright() as p:
            # Navigateur fourni par Playwright (playwright install chromium), avec un
            # rendu WebGL logiciel : meme comportement sur toutes les machines.
            nav = p.chromium.launch(args=[
                "--use-gl=angle", "--use-angle=swiftshader", "--enable-unsafe-swiftshader",
                "--ignore-gpu-blocklist", "--enable-webgl",
            ])
            page = nav.new_page()
            page.on("pageerror", lambda e: print("Erreur dans la page de compilation :", e, flush=True))
            page.goto("http://127.0.0.1:8770/compiler.html")
            page.wait_for_function("window.pret === true", timeout=60000)
            print("Rendu WebGL :", page.evaluate("window.infoWebGL()"), flush=True)
            debut = time.time()
            limite = 300 + 240 * len(photos)  # secondes
            page.evaluate("(urls) => { window.lancer(urls); }", ["_source/" + n for n in photos])
            dernier = -1
            while True:
                etat = page.evaluate("({fini: window.fini, erreur: window.erreur, progression: window.progression})")
                if etat["erreur"]:
                    raise RuntimeError("Compilation impossible : " + etat["erreur"])
                if etat["fini"]:
                    break
                if time.time() - debut > limite:
                    raise RuntimeError(f"Compilation trop longue (plus de {limite} s), abandon.")
                avancement = int(etat["progression"] or 0)
                if avancement != dernier:
                    print(f"  compilation : {avancement} %", flush=True)
                    dernier = avancement
                time.sleep(5)
            donnees = page.evaluate("window.resultat")
            with open(sortie, "wb") as f:
                f.write(base64.b64decode(donnees))
            print(f"Fichier de reconnaissance calcule en {round(time.time() - debut)} s pour {len(photos)} photo(s).", flush=True)
            nav.close()
    finally:
        serveur.terminate()
        os.unlink(lien)


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    livre, source = sys.argv[1], sys.argv[2]
    videos_presentes = None
    if len(sys.argv) > 3 and os.path.exists(sys.argv[3]):
        with open(sys.argv[3], encoding="utf-8") as f:
            videos_presentes = {os.path.basename(x.strip()) for x in f if x.strip()}

    with open(os.path.join(OUTILS, "livres.json"), encoding="utf-8") as f:
        reglages = json.load(f)[livre]

    lignes, erreurs = lire_correspondance(source)
    if not erreurs:
        erreurs = verifier(lignes, source, videos_presentes)
    if erreurs:
        resume(f"### Livre « {livre} » : mise a jour refusee\n\n" + "\n".join("- " + e for e in erreurs)
               + "\n\nL'ancienne version reste en ligne.")
        sys.exit(1)

    dossier = os.path.join(RACINE, "livres", livre)
    os.makedirs(dossier, exist_ok=True)
    fichier_empreinte = os.path.join(dossier, "source.sha256")
    nouvelle = empreinte(lignes, source, reglages["url_videos"])
    if os.path.exists(fichier_empreinte) and open(fichier_empreinte).read().strip() == nouvelle:
        resume(f"### Livre « {livre} » : aucun changement, rien a faire.")
        return

    compiler([l["photo"] for l in lignes], source, os.path.join(dossier, "targets.mind"))
    with open(os.path.join(dossier, "livre.json"), "w", encoding="utf-8") as f:
        json.dump({
            "version": nouvelle[:12],
            "url_videos": reglages["url_videos"],
            "photos": [
                {"video": l["video"], "titre": l["titre"], "sous_titre": l["sous_titre"], "lignes": l["lignes"]}
                for l in lignes
            ],
        }, f, ensure_ascii=False, indent=2)
    with open(fichier_empreinte, "w") as f:
        f.write(nouvelle + "\n")
    resume(f"### Livre « {livre} » : mis a jour\n\n" + "\n".join(
        f"- {l['photo']} → {l['video']} ({l['titre']})" for l in lignes))


if __name__ == "__main__":
    main()
