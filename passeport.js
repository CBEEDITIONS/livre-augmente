// Passeport du livre. Chaque photo reconnue donne le tampon de son chapitre.
// Les tampons restent dans le telephone (localStorage) : aucun compte, aucun envoi.
// La liste des rencontres est dans livres/<livre>/passeport.json ; la rencontre de
// chaque photo est dans livre.json (deduite du numero de page du nom de fichier).
function creerPasseport({ cle, definition, photos, surOuverture, surFermeture }) {
  const rencontres = definition.rencontres;
  const total = rencontres.length;
  const parId = {};
  rencontres.forEach((r) => { parId[r.id] = r; });
  const aScanner = new Set(photos.map((p) => p.rencontre).filter((id) => parId[id]));

  // --- Memoire du telephone ---
  let memoireSure = true;
  let etat = { faites: {}, prenom: "" };
  try {
    const lu = JSON.parse(localStorage.getItem(cle) || "null");
    if (lu && typeof lu === "object" && lu.faites && typeof lu.faites === "object") {
      etat = { faites: lu.faites, prenom: String(lu.prenom || "") };
    }
  } catch (e) { memoireSure = false; }
  function enregistrer() {
    try { localStorage.setItem(cle, JSON.stringify(etat)); } catch (e) { memoireSure = false; }
  }

  const estFaite = (id) => !!etat.faites[id];
  const nombre = () => rencontres.filter((r) => estFaite(r.id)).length;
  const gradePour = (n) => definition.grades.filter((g) => n >= g.a_partir_de).pop();
  const gradeSuivant = (n) => definition.grades.find((g) => g.a_partir_de > n);
  const pluriel = (n, mot) => n + " " + mot + (n > 1 ? "s" : "");

  // --- Petits outils d'affichage ---
  function el(nom, classe, texte) {
    const e = document.createElement(nom);
    if (classe) e.className = classe;
    if (texte !== undefined) e.textContent = texte;
    return e;
  }
  function bouton(classe, texte, action) {
    const b = el("button", classe, texte);
    b.type = "button";
    b.addEventListener("click", action);
    return b;
  }
  function svg(classe, boite, chemins) {
    const ns = "http://www.w3.org/2000/svg";
    const s = document.createElementNS(ns, "svg");
    s.setAttribute("class", classe);
    s.setAttribute("viewBox", boite);
    s.setAttribute("aria-hidden", "true");
    chemins.forEach((attributs) => {
      const p = document.createElementNS(ns, "path");
      Object.keys(attributs).forEach((k) => p.setAttribute(k, attributs[k]));
      s.appendChild(p);
    });
    return s;
  }
  function rond(r, fait) {
    const d = el("div", "rond" + (fait ? " fait" : ""));
    const image = r.vignette && (fait ? r.vignette.couleur : r.vignette.gris);
    const dessiner = () => {
      const chemins = [];
      if (r.dessin) chemins.push({ d: r.dessin, fill: "currentColor", "fill-rule": "evenodd" });
      if (r.traits) chemins.push({ d: r.traits, fill: "none", stroke: "currentColor", "stroke-width": r.epaisseur, "stroke-linecap": "round", "stroke-linejoin": "round" });
      return svg("dessin", "0 0 64 64", chemins);
    };
    if (image) {
      const i = el("img");
      i.alt = "";
      i.addEventListener("error", () => i.replaceWith(dessiner()));
      i.src = image;
      d.appendChild(i);
    } else {
      d.appendChild(dessiner());
    }
    return d;
  }
  function ajouterFiche(zone, photo) {
    if (photo && photo.lignes && photo.lignes.length) {
      const ul = el("ul");
      photo.lignes.forEach((t) => ul.appendChild(el("li", "", t)));
      zone.appendChild(ul);
    }
  }
  // Fiche d'une rencontre : celle du fichier Excel si une photo du chapitre en a une,
  // sinon celle de passeport.json.
  const ficheDe = (id, photo) => (photo && photo.titre ? photo : photos.find((p) => p.rencontre === id && p.titre))
    || parId[id].fiche || { titre: parId[id].nom, lignes: [] };

  // --- Bouton d'acces, toujours visible pendant le scan ---
  const acces = bouton("", "", () => ouvrir());
  acces.id = "ouvrir-passeport";
  document.body.appendChild(acces);
  acces.style.display = "block";
  function majAcces() { acces.textContent = "Mon passeport " + nombre() + "/" + total; }

  // --- Page « Mon passeport » ---
  const page = el("div");
  page.id = "passeport";
  document.body.appendChild(page);
  let ouvert = false;

  function dessinerPage() {
    const n = nombre();
    const suivant = gradeSuivant(n);
    page.textContent = "";

    const entete = el("div", "entete");
    const titre = el("div", "ligne");
    titre.append(el("h1", "", "Mon passeport"), bouton("scanner", "Scanner", fermer));
    const ligneEtat = el("div", "ligne etat");
    ligneEtat.append(el("span", "", gradePour(n).nom), el("span", "", pluriel(n, "rencontre") + " sur " + total));
    const jauge = el("div", "jauge");
    const niveau = el("div");
    niveau.style.width = (100 * n / total) + "%";
    jauge.appendChild(niveau);
    entete.append(titre, ligneEtat, jauge, el("div", "suite",
      suivant ? suivant.nom + " à " + suivant.a_partir_de + " rencontres" : "Passeport complet, bravo !"));

    const grille = el("div", "grille");
    rencontres.forEach((r) => {
      const fait = estFaite(r.id);
      const c = bouton("case", undefined, () => montrerDetail(r));
      const image = rond(r, fait);
      if (fait && etat.faites[r.id].video) image.appendChild(svg("etoile", "0 0 24 24", [{
        d: "M12 1.5l3.2 6.7 7.3 1-5.3 5.1 1.3 7.3L12 18l-6.5 3.6 1.3-7.3L1.5 9.2l7.3-1z",
        fill: "#F2B705", stroke: "#0C2D42", "stroke-width": "1.5" }]));
      c.append(image, el("strong", "", r.nom),
        el("span", "sous", fait ? "rencontré" : aScanner.has(r.id) ? "page " + r.page : "bientôt"));
      if (fait) c.setAttribute("aria-label", r.nom.replace(/\u00AD/g, "") + ", rencontré" + (etat.faites[r.id].video ? ", vidéo vue" : ""));
      grille.appendChild(c);
    });

    const bas = el("div", "bas");
    if (n === total) bas.appendChild(bouton("principal", "Voir mon diplôme", montrerDiplome));
    bas.appendChild(el("p", "", memoireSure
      ? "Votre passeport reste dans ce téléphone. Rien n'est envoyé."
      : "Ce navigateur ne garde pas les données (navigation privée ?) : le passeport sera perdu à la fermeture de la page."));
    if (n > 0) {
      let sur = false;
      const effacer = bouton("effacer", "Recommencer à zéro", () => {
        if (!sur) { sur = true; effacer.textContent = "Appuyez encore pour effacer tous les tampons"; return; }
        etat = { faites: {}, prenom: "" };
        enregistrer(); majAcces(); dessinerPage(); page.scrollTop = 0;
      });
      bas.appendChild(effacer);
    }
    page.append(entete, grille, bas);
  }

  function fermerDetail() { const d = document.getElementById("detail"); if (d) d.remove(); }
  function montrerDetail(r) {
    fermerDetail();
    const fait = estFaite(r.id);
    const fiche = ficheDe(r.id);
    const d = el("div");
    d.id = "detail";
    const tete = el("div", "tete");
    const noms = el("div");
    noms.appendChild(el("h2", "", fait ? fiche.titre : r.nom));
    if (fait && fiche.sous_titre) noms.appendChild(el("div", "latin", fiche.sous_titre));
    tete.append(rond(r, fait), noms);
    d.appendChild(tete);
    if (fait) {
      ajouterFiche(d, fiche);
      d.appendChild(el("p", "", etat.faites[r.id].video ? "Vidéo vue." : "Scannez encore sa photo pour voir la vidéo et gagner l'étoile."));
    } else if (aScanner.has(r.id)) {
      d.appendChild(el("p", "", "Pas encore rencontré. Cherchez sa photo à partir de la page " + r.page + " du livre."));
    } else {
      d.appendChild(el("p", "", "Cette rencontre se prépare. Ses photos, à partir de la page " + r.page + ", seront bientôt à scanner."));
    }
    d.appendChild(bouton("", "Fermer", fermerDetail));
    page.appendChild(d);
  }

  function montrerDiplome() {
    fermerDetail();
    const d = el("div");
    d.id = "diplome";
    const f = el("div", "feuille");
    const centre = el("div");
    centre.append(el("h1", "", gradePour(total).nom), el("p", "", "Diplôme remis à"));
    const prenom = el("input");
    prenom.type = "text"; prenom.maxLength = 24; prenom.placeholder = "Votre prénom"; prenom.value = etat.prenom;
    prenom.setAttribute("aria-label", "Votre prénom"); prenom.autocomplete = "off";
    prenom.addEventListener("input", () => { etat.prenom = prenom.value; enregistrer(); });
    centre.appendChild(prenom);
    f.append(el("strong", "", "Cap Béar Éditions"), centre, rond(rencontres[0], true),
      el("div", "", "pour ses " + total + " rencontres avec la faune et la flore sous-marines du livre."),
      el("div", "", "Gardez-le avec une capture d'écran."));
    d.append(f, bouton("bouton-clair", "Retour au passeport", () => d.remove()));
    page.appendChild(d);
  }

  function ouvrir() {
    ouvert = true;
    dessinerPage();
    page.style.display = "block";
    page.scrollTop = 0;
    surOuverture();
  }
  function fermer() {
    ouvert = false;
    page.style.display = "none";
    page.textContent = "";
    surFermeture();
  }

  // --- Tampon, pose des que la photo est reconnue ---
  function rencontrer(id) {
    const r = parId[id];
    if (!r) return null;
    const nouvelle = !estFaite(id);
    let message = "";
    if (nouvelle) {
      const avant = gradePour(nombre());
      etat.faites[id] = { le: new Date().toISOString().slice(0, 10), video: false };
      enregistrer(); majAcces();
      const n = nombre();
      const apres = gradePour(n);
      if (apres !== avant) message = n === total
        ? "Passeport complet ! Vous êtes " + apres.nom + ". Votre diplôme vous attend dans le passeport."
        : "Vous êtes " + apres.nom + " ! Encore " + pluriel(total - n, "rencontre") + " à faire dans le livre.";
    }
    return { rencontre: r, nouvelle, message };
  }
  function videoVue(id) {
    if (!estFaite(id) || etat.faites[id].video) return;
    etat.faites[id].video = true;
    enregistrer();
  }
  // Remplit le haut du panneau de rencontre : annonce, tampon, message de grade.
  function remplirPanneau(zone, resultat, photo) {
    zone.textContent = "";
    const r = resultat.rencontre;
    const fiche = ficheDe(r.id, photo);
    const tampon = el("div", resultat.nouvelle ? "nouveau" : "");
    tampon.id = "tampon";
    tampon.append(rond(r, true), el("span", "mention", "RENCONTRÉ"));
    const annonce = el("div", "", resultat.nouvelle ? "Nouvelle rencontre !" : "Vous vous connaissez déjà");
    annonce.id = "annonce";
    zone.append(tampon, annonce, el("h2", "", fiche.titre));
    if (fiche.sous_titre) zone.appendChild(el("p", "latin", fiche.sous_titre));
    ajouterFiche(zone, fiche);
    if (resultat.message) {
      const m = el("div", "", resultat.message);
      m.id = "felicitations";
      zone.appendChild(m);
    }
  }

  document.body.classList.add("avec-passeport");
  majAcces();
  return { rencontrer, videoVue, remplirPanneau, ouvrir, estOuvert: () => ouvert };
}
