"""Liste les videos a convertir en .mp4.

Usage : python outils/videos_a_convertir.py <liste-des-videos.txt>

Affiche, une par ligne, les videos d'un autre format que .mp4 (.m4v, .mov, .webm)
qui n'ont pas encore de version .mp4 du meme nom dans le dossier.
"""
import os
import sys

AUTRES_FORMATS = (".m4v", ".mov", ".webm")

with open(sys.argv[1], encoding="utf-8") as f:
    noms = [os.path.basename(x.strip()) for x in f if x.strip()]
deja_mp4 = {os.path.splitext(n)[0].lower() for n in noms if n.lower().endswith(".mp4")}
for n in sorted(noms, key=str.lower):
    if n.lower().endswith(AUTRES_FORMATS) and os.path.splitext(n)[0].lower() not in deja_mp4:
        print(n)
