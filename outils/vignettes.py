"""Fabrique les vignettes rondes du passeport a partir des photos du livre.

Pour chaque rencontre de passeport.json, deux petites images carrees (240 pixels) :
<id>-couleur.jpg (rencontre faite) et <id>-gris.jpg (pas encore faite).
La photo et son cadrage peuvent etre choisis dans passeport.json :
    "vignette": {"photo": "corb", "cadre": [0.40, 0.42, 0.62]}
cadre = centre horizontal, centre vertical, cote du carre (en parts de la largeur).
Pour resserrer a partir du carre central (celui obtenu sans reglage), utiliser "zoom"
a la place de "cadre" : [x, y, cote], en parts de ce carre central.
Sans reglage : premiere photo du chapitre, recadree au centre.
"""
import hashlib
import os

COTE = 240
STYLE = "1"  # a changer pour refaire toutes les vignettes


def fabriquer(photo, cadre, zoom, sortie_couleur, sortie_gris):
    import cv2
    import numpy as np

    with open(photo, "rb") as f:
        im = cv2.imdecode(np.frombuffer(f.read(), np.uint8), cv2.IMREAD_COLOR)
    if im is None:
        raise ValueError("photo illisible")
    h, l = im.shape[:2]
    if cadre:
        cx, cy, c = cadre[0] * l, cadre[1] * h, int(cadre[2] * l)
    else:
        cx, cy, c = l / 2, h / 2, min(l, h)
    if zoom:
        carre = min(l, h)
        cx = (l - carre) / 2 + zoom[0] * carre
        cy = (h - carre) / 2 + zoom[1] * carre
        c = int(zoom[2] * carre)
    c = min(c, l, h)
    x = int(min(max(cx - c / 2, 0), l - c))
    y = int(min(max(cy - c / 2, 0), h - c))
    a = cv2.resize(im[y:y + c, x:x + c], (480, 480), interpolation=cv2.INTER_AREA)
    # Photo lissee, contraste etale et couleurs renforcees : l'animal reste reconnaissable en petit.
    for _ in range(3):
        a = cv2.bilateralFilter(a, 9, 32, 7)
    lab = cv2.cvtColor(a, cv2.COLOR_BGR2LAB)
    clair = lab[..., 0].astype(np.float32)
    bas, haut = np.percentile(clair, (1, 99))
    lab[..., 0] = np.clip((clair - bas) / max(haut - bas, 1) * 220 + 22, 0, 255)
    a = cv2.cvtColor(lab, cv2.COLOR_LAB2BGR)
    hsv = cv2.cvtColor(a, cv2.COLOR_BGR2HSV).astype(np.float32)
    hsv[..., 1] = np.clip(hsv[..., 1] * 1.5, 0, 255)
    a = cv2.cvtColor(hsv.astype(np.uint8), cv2.COLOR_HSV2BGR)
    a = cv2.resize(a, (COTE, COTE), interpolation=cv2.INTER_AREA)
    g = cv2.cvtColor(a, cv2.COLOR_BGR2GRAY).astype(np.float32)
    g = 105 + g * (238 - 105) / 255
    gris = np.clip(cv2.merge([g + 4, g, g - 6]), 0, 255).astype(np.uint8)
    for chemin, image in ((sortie_couleur, a), (sortie_gris, gris)):
        ok, donnees = cv2.imencode(".jpg", image, [cv2.IMWRITE_JPEG_QUALITY, 86])
        if not ok:
            raise ValueError("ecriture impossible")
        with open(chemin, "wb") as f:
            f.write(donnees.tobytes())


def toutes(source, sortie, rencontres, chapitre_de, radical, extensions, avis):
    """Fabrique les vignettes possibles. Renvoie {id de la rencontre: version}."""
    photos = sorted((f for f in os.listdir(source) if f.lower().endswith(extensions)), key=str.lower)
    par_nom = {radical(f): f for f in photos}
    versions = {}
    for r in rencontres:
        reglage = r.get("vignette", {})
        voulue = reglage.get("photo", "").lower()
        cadre, zoom = reglage.get("cadre"), reglage.get("zoom")
        photo = par_nom.get(voulue)
        if not photo:
            if voulue:
                avis.append(f"Passeport, {r['id']} : la photo « {voulue} » choisie pour la vignette est absente.")
            cadre = zoom = None
            photo = next((f for f in photos if chapitre_de(f) == r["id"]), None)
        if not photo:
            continue
        chemin = os.path.join(source, photo)
        try:
            os.makedirs(sortie, exist_ok=True)
            fabriquer(chemin, cadre, zoom, os.path.join(sortie, r["id"] + "-couleur.jpg"),
                      os.path.join(sortie, r["id"] + "-gris.jpg"))
        except Exception as e:
            avis.append(f"Passeport, {r['id']} : vignette impossible avec {photo} ({e}), le dessin reste affiche.")
            continue
        with open(chemin, "rb") as f:
            versions[r["id"]] = hashlib.sha256((STYLE + str(cadre) + (str(zoom) if zoom else "")).encode() + f.read()).hexdigest()[:8]
    return versions
