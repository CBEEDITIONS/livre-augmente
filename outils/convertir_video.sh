#!/usr/bin/env bash
# Convertit une video en .mp4 lisible par tous les telephones (image H.264, son AAC,
# lecture possible des le debut du telechargement).
# Usage : outils/convertir_video.sh <entree> <sortie.mp4>
set -euo pipefail
ENTREE="$1"; SORTIE="$2"
CODEC=$(ffprobe -v error -select_streams v:0 -show_entries stream=codec_name -of csv=p=0 "$ENTREE" | head -1)
FORMAT=$(ffprobe -v error -select_streams v:0 -show_entries stream=pix_fmt -of csv=p=0 "$ENTREE" | head -1)
if [ "$CODEC" = "h264" ] && [ "$FORMAT" = "yuv420p" ]; then
  IMAGE=(-c:v copy)                      # image deja compatible : recopiee sans perte
else
  IMAGE=(-c:v libx264 -preset medium -crf 21 -pix_fmt yuv420p)
fi
ffmpeg -v error -y -i "$ENTREE" -map 0:v:0 -map 0:a:0? "${IMAGE[@]}" -c:a aac -b:a 128k -movflags +faststart "$SORTIE"
