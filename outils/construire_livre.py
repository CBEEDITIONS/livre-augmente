"""Construit les fichiers d'un livre augmente a partir de son dossier source.

Usage : python outils/construire_livre.py <nom-du-livre> <dossier-source> [liste-des-videos.txt]

Le dossier source contient les photos du livre. Chaque photo est associee a la video
qui porte le meme nom (merou.jpg -> merou.mp4). Le fichier correspondance.xlsx est
facultatif : il sert a donner un titre, un sous-titre et un texte de fiche a une photo,
ou a lui associer une video qui porte un autre nom.

Le script calcule le fichier de reconnaissance targets.mind (photos classees par nom)
et ecrit livres/<nom-du-livre>/livre.json, lu par la page du scanner.
Si rien n'a change depuis la derniere construction, il ne fait rien.
"""
import base64
import hashlib
import json
import os
import re
import subprocess
import sys
import time
import urllib.parse

from openpyxl import load_workbook

from vignettes import toutes as fabriquer_vignettes

RACINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTILS = os.path.join(RACINE, "outils")
FEUILLE = "Photos et videos"
EXT_PHOTOS = (".jpg", ".jpeg", ".png", ".webp")
EXT_VIDEOS = (".mp4", ".m4v", ".mov", ".webm")
VERSION_FORMAT = "3"  # a changer pour forcer une reconstruction de tous les livres


def resume(texte):
    """Affiche un message, et le recopie dans le resume de la tache GitHub."""
    print(texte, flush=True)
    chemin = os.environ.get("GITHUB_STEP_SUMMARY")
    if chemin:
        with open(chemin, "a", encoding="utf-8") as f:
            f.write(texte + "\n\n")


def radical(nom):
    """Nom de fichier sans extension, en minuscules : sert a rapprocher photo et video."""
    return os.path.splitext(nom)[0].strip().lower()


def lire_correspondance(source, avis):
    """Lit correspondance.xlsx s'il existe. Renvoie {radical de la photo: informations}."""
    chemin = os.path.join(source, "correspondance.xlsx")
    if not os.path.exists(chemin):
        return {}
    try:
        wb = load_workbook(chemin, data_only=True)
    except Exception as e:  # fichier abime ou ouvert pendant le depot
        avis.append(f"correspondance.xlsx illisible ({e}) : il est ignore.")
        return {}
    if FEUILLE not in wb.sheetnames:
        avis.append(f"correspondance.xlsx : feuille « {FEUILLE} » introuvable, le fichier est ignore.")
        return {}
    ws = wb[FEUILLE]
    entetes = {}
    for cellule in ws[1]:
        if cellule.value:
            entetes[str(cellule.value).strip().lower()] = cellule.column - 1
    if "photo" not in entetes:
        avis.append("correspondance.xlsx : colonne « photo » introuvable en ligne 1, le fichier est ignore.")
        return {}

    def valeur(ligne, nom):
        i = entetes.get(nom)
        v = ligne[i] if i is not None and i < len(ligne) else None
        return "" if v is None else str(v).strip()

    infos = {}
    # Ligne 1 : noms des colonnes. Ligne 2 : aide. Les donnees commencent en ligne 3.
    for numero, ligne in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        photo = valeur(ligne, "photo")
        texte = valeur(ligne, "texte_fiche")
        if not photo or "EXEMPLE À REMPLACER" in texte.upper():
            continue
        infos[radical(photo)] = {
            "ligne": numero,
            "photo": photo,
            "video": valeur(ligne, "video"),
            "titre": valeur(ligne, "titre"),
            "sous_titre": valeur(ligne, "sous_titre"),
            "lignes": [t.strip() for t in texte.splitlines() if t.strip()],
        }
    return infos


def assembler(source, videos_presentes, avis):
    """Associe chaque photo du dossier a sa video. Renvoie la liste des photos retenues."""
    infos = lire_correspondance(source, avis)
    fichiers = sorted(os.listdir(source), key=str.lower)
    photos = [f for f in fichiers if f.lower().endswith(EXT_PHOTOS)]
    autres = [f for f in fichiers if not f.lower().endswith(EXT_PHOTOS)
              and not f.lower().endswith(".xlsx") and not f.startswith(".")]
    if autres:
        avis.append("Fichiers ignores dans le dossier des photos (format non pris en charge) : " + ", ".join(autres))

    videos = {}  # radical -> nom reel de la video
    par_nom = {}
    for v in sorted(videos_presentes or [], key=str.lower):
        par_nom[v.lower()] = v
        if v.lower().endswith(EXT_VIDEOS):
            # A nom egal, le .mp4 est prefere (lu par tous les telephones).
            if radical(v) not in videos or v.lower().endswith(".mp4"):
                videos[radical(v)] = v

    retenues, vus = [], set()
    for photo in photos:
        r = radical(photo)
        if r in vus:
            avis.append(f"{photo} : une autre photo porte deja ce nom, elle est ignoree.")
            continue
        vus.add(r)
        info = infos.get(r, {})
        video = ""
        if info.get("video"):
            video = par_nom.get(info["video"].lower(), "")
            if not video:
                avis.append(f"{photo} : la video « {info['video']} » indiquee dans correspondance.xlsx "
                            "est absente du dossier des videos.")
        if not video:
            video = videos.get(r, "")
        if not video:
            avis.append(f"{photo} : aucune video du meme nom, la photo est ignoree.")
            continue
        if not video.lower().endswith(".mp4"):
            avis.append(f"{video} : format autre que .mp4, la lecture peut echouer sur certains telephones.")
        retenues.append({
            "photo": photo,
            "video": video,
            "titre": info.get("titre", ""),  # pas de titre affiche si le fichier Excel n'en donne pas
            "sous_titre": info.get("sous_titre", ""),
            "lignes": info.get("lignes", []),
        })
    for r, info in infos.items():
        if r not in vus:
            avis.append(f"correspondance.xlsx, ligne {info['ligne']} : la photo « {info['photo']} » "
                        "est absente du dossier des photos.")
    utilisees = {p["video"] for p in retenues}
    sans_photo = [v for v in videos.values() if v not in utilisees]
    if sans_photo:
        avis.append("Videos sans photo du meme nom (non utilisees) : " + ", ".join(sorted(sans_photo, key=str.lower)))
    return retenues


def rencontre_de(photo, passeport):
    """Rencontre du passeport correspondant a une photo : par son nom de fichier s'il est
    cite dans passeport.json, sinon par le numero de page (P5IMG2V2 = page 5)."""
    nom = radical(photo)
    for r in passeport:
        if nom in r.get("fichiers", []):
            return r["id"]
    m = re.match(r"p(\d+)img", nom)
    if m:
        for r in passeport:
            if r["page"] <= int(m.group(1)) <= r["page_fin"]:
                return r["id"]
    return ""


def lire_passeport(dossier):
    chemin = os.path.join(dossier, "passeport.json")
    if not os.path.exists(chemin):
        return []
    with open(chemin, encoding="utf-8") as f:
        return json.load(f)["rencontres"]


def ecrire_livre(dossier, version, url_videos, photos, passeport, vignettes=None):
    """Ecrit livre.json. Renvoie True si son contenu a change."""
    liste = []
    for p in photos:
        entree = {k: p[k] for k in ("video", "titre", "sous_titre", "lignes")}
        if passeport:
            entree["rencontre"] = rencontre_de(p["photo"], passeport)
        liste.append(entree)
    donnees = {"version": version, "url_videos": url_videos, "photos": liste}
    if vignettes:
        donnees["vignettes"] = vignettes
    contenu = json.dumps(donnees, ensure_ascii=False, indent=2)
    chemin = os.path.join(dossier, "livre.json")
    if os.path.exists(chemin):
        with open(chemin, encoding="utf-8") as f:
            if f.read() == contenu:
                return False
    with open(chemin, "w", encoding="utf-8") as f:
        f.write(contenu)
    return True


def empreinte(photos, source, url_videos):
    h = hashlib.sha256()
    h.update(VERSION_FORMAT.encode())
    h.update(url_videos.encode())
    for p in photos:
        h.update(json.dumps(p, ensure_ascii=False, sort_keys=True).encode())
        with open(os.path.join(source, p["photo"]), "rb") as f:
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
            page.evaluate("(urls) => { window.lancer(urls); }", ["_source/" + urllib.parse.quote(n) for n in photos])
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
    videos_presentes = []
    if len(sys.argv) > 3 and os.path.exists(sys.argv[3]):
        with open(sys.argv[3], encoding="utf-8") as f:
            videos_presentes = [os.path.basename(x.strip()) for x in f if x.strip()]

    with open(os.path.join(OUTILS, "livres.json"), encoding="utf-8") as f:
        reglages = json.load(f)[livre]

    avis = []
    photos = assembler(source, videos_presentes, avis)
    bloc_avis = ("\n\n**A verifier**\n\n" + "\n".join("- " + a for a in avis)) if avis else ""
    if not photos:
        resume(f"### Livre « {livre} » : mise a jour refusee\n\nAucune photo associee a une video."
               + bloc_avis + "\n\nL'ancienne version reste en ligne.")
        sys.exit(1)

    dossier = os.path.join(RACINE, "livres", livre)
    os.makedirs(dossier, exist_ok=True)
    passeport = lire_passeport(dossier)
    vignettes = {}
    if passeport:
        # Deposees ensuite sur l'hebergement (dossier public des videos), pas dans le depot.
        vignettes = fabriquer_vignettes(source, source.rstrip("/") + ".vignettes", passeport,
                                        lambda f: rencontre_de(f, passeport), radical, EXT_PHOTOS, avis)
        for p in photos:
            if not rencontre_de(p["photo"], passeport):
                avis.append(f"{p['photo']} : page non reconnue dans le nom, la photo ne donne pas de tampon.")
        bloc_avis = ("\n\n**A verifier**\n\n" + "\n".join("- " + a for a in avis)) if avis else ""
    fichier_empreinte = os.path.join(dossier, "source.sha256")
    nouvelle = empreinte(photos, source, reglages["url_videos"])
    if os.path.exists(fichier_empreinte) and open(fichier_empreinte).read().strip() == nouvelle:
        # Photos inchangees : pas de nouveau calcul, mais les tampons du passeport ont pu changer.
        change = ecrire_livre(dossier, nouvelle[:12], reglages["url_videos"], photos, passeport, vignettes)
        resume(f"### Livre « {livre} » : " + ("passeport mis a jour" if change else "aucun changement")
               + f" ({len(photos)} photo(s) en ligne)." + bloc_avis)
        return

    compiler([p["photo"] for p in photos], source, os.path.join(dossier, "targets.mind"))
    ecrire_livre(dossier, nouvelle[:12], reglages["url_videos"], photos, passeport, vignettes)
    with open(fichier_empreinte, "w") as f:
        f.write(nouvelle + "\n")
    resume(f"### Livre « {livre} » : mis a jour, {len(photos)} photo(s)\n\n" + "\n".join(
        f"- {p['photo']} → {p['video']} ({p['titre'] or 'sans titre'})" for p in photos) + bloc_avis)


if __name__ == "__main__":
    main()
