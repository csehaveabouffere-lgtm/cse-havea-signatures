/*
 * Complément Outlook « Signature CSE HAVEA »
 * ------------------------------------------------------------------
 * Ajoute la signature officielle du CSE au moment où l'élu rédige
 * (nouveau message, réponse, transfert) dans :
 *   - Outlook sur le web,
 *   - le nouvel Outlook pour Windows,
 *   - l'application Outlook sur iPhone et Android.
 *
 * EN TEMPS NORMAL, VOUS NE MODIFIEZ QUE DEUX BLOCS :
 *   1. CONFIG : apparence commune (logo, couleurs, adresse postale)
 *   2. ELUS   : la liste des élus (nom, fonctions, téléphone)
 *
 * Après chaque modification : publiez sur GitHub, puis ouvrez
 * https://signatures.csehavea.com/addin/apercu.html pour vérifier.
 * ------------------------------------------------------------------
 */

/* =====================================================================
 * 1. RÉGLAGES COMMUNS À TOUTES LES SIGNATURES
 * ===================================================================== */
const CONFIG = {
  // Logo déjà hébergé sur votre GitHub Pages
  logoUrl: "https://signatures.csehavea.com/LogoMail.jpg",
  logoLargeur: 150, // en pixels

  // "lien"    : le logo est chargé depuis l'adresse ci-dessus (comme aujourd'hui)
  // "integre" : le logo est joint au message, il n'est donc pas bloqué chez
  //             le destinataire. À tester après la phase 1 (voir le guide).
  logoMode: "lien",

  nomOrganisation: "CSE HAVEA",
  // Une ligne par élément de la liste. [] pour ne pas afficher d'adresse.
  adressePostale: ["Parc d'activité Sud Loire", "85612 Montaigu Cedex - France"],

  police: "Arial,sans-serif",
  couleurNom: "#005052", // nom (14 px)
  couleurFonctions: "#005052", // fonctions (10 px)
  couleurTelephone: "#70999B", // téléphone (9 px), si renseigné
  couleurLien: "#397C91", // adresse mail (11 px, soulignée)
  couleurAdresse: "#70999B", // adresse postale (9 px)

  // Adresse d'envoi absente de la liste ELUS :
  //   false = aucune signature ajoutée
  //   true  = signature générique « CSE HAVEA » (sans nom ni téléphone)
  signatureGeneriqueSiInconnu: false,
};

/* =====================================================================
 * 2. LISTE DES ÉLUS
 * ---------------------------------------------------------------------
 * - La clé est l'adresse mail PRINCIPALE de l'élu, en minuscules.
 * - fonctions : de 0 à 3 lignes. [] si aucune. Les lignes vides sont ignorées.
 * - telephone : "" si l'élu ne veut pas afficher de numéro.
 * - Pensez à la virgule entre deux élus.
 * ===================================================================== */
const ELUS = {
  "pletellier@csehavea.com": {
    nom: "Philippe Letellier",
    fonctions: ["Secrétaire du CSE", "Délégué syndical CFDT"],
    telephone: "",
  },

  "ejorquera@csehavea.com": {
    nom: "Elodie Jorquera",
    fonctions: ["Commission ASC"],
    telephone: "+33 6 99 81 17 81",
  },

  "mblanloeil@csehavea.com": {
    nom: "Mélina Blanloeil",
    fonctions: ["Trésorière adjointe", "Commission ASC"],
    telephone: "+33 6 29 93 23 27",
  },

  "cmornet@csehavea.com": {
    nom: "Cécilia Mornet",
    fonctions: ["Trésorière du CSE", "Commission ASC"],
    telephone: "",
  },

  "kbrethome@csehavea.com": {
    nom: "Karine Brethome",
    fonctions: ["Commission SSCT"],
    telephone: "",
  },

  "mlebian@csehavea.com": {
    nom: "Muriel Le Bian",
    fonctions: ["Commission SSCT", "Déléguée syndicale CFDT"],
    telephone: "",
  },

  "lbartel@csehavea.com": {
    nom: "Laurent Bartel",
    fonctions: ["Commission SSCT"],
    telephone: "",
  },

  "cfoulonneau@csehavea.com": {
    nom: "Corinne Foulonneau",
    fonctions: ["Secrétaire adjointe du CSE", "Commission ASC"],
    telephone: "+33 2 51 09 07 18",
  },

  "vmouille@csehavea.com": {
    nom: "Véronique Mouille",
    fonctions: [],
    telephone: "",
  },

  "ahervouet@csehavea.com": {
    nom: "Alexandre Hervouet",
    fonctions: ["Commission ASC"],
    telephone: "+33 6 58 49 89 14",
  },

  "ndallet@csehavea.com": {
    nom: "Nelly Dallet",
    fonctions: ["Référente Harcèlement"],
    telephone: "+33 7 65 17 70 28",
  },

  "vegonneau@csehavea.com": {
    nom: "Vanessa Egonneau",
    fonctions: ["Commission SSCT"],
    telephone: "",
  },

  "hjardin@csehavea.com": {
    nom: "Hélène Jardin",
    fonctions: [],
    telephone: "",
  },

  // Modèle à copier pour chaque élu :
  // "adresse@csehavea.com": {
  //   nom: "Prénom Nom",
  //   fonctions: ["Fonction 1", "Fonction 2"],
  //   telephone: "06 00 00 00 00",
  // },
};

/* =====================================================================
 * NE PAS MODIFIER EN DESSOUS DE CETTE LIGNE (sauf pour changer la mise en page)
 * ===================================================================== */

function echapperHtml(texte) {
  return String(texte == null ? "" : texte)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function nonVide(texte) {
  return texte != null && String(texte).trim() !== "";
}

// "06 12 34 56 78" -> "+33612345678" (lien cliquable sur téléphone)
function numeroPourLien(numero) {
  let n = String(numero).replace(/[^\d+]/g, "");
  if (/^0\d{9}$/.test(n)) n = "+33" + n.slice(1);
  return n;
}

function trouverElu(adresse) {
  const cle = String(adresse || "").trim().toLowerCase();
  if (cle && Object.prototype.hasOwnProperty.call(ELUS, cle)) return ELUS[cle];
  if (CONFIG.signatureGeneriqueSiInconnu && cle) {
    return { nom: CONFIG.nomOrganisation, fonctions: [], telephone: "" };
  }
  return null;
}

// Construit le HTML de la signature, sur le modèle validé par le CSE.
// srcLogo = URL du logo, ou "cid:..." si le logo est intégré au message.
function construireSignature(adresse, elu, srcLogo) {
  const c = CONFIG;
  const fonctions = (elu.fonctions || []).filter(nonVide).slice(0, 3);
  const lignesAdresse = (Array.isArray(c.adressePostale) ? c.adressePostale : [c.adressePostale]).filter(nonVide);

  let texte =
    '<div style="font-size:14px;line-height:1.2;color:' + c.couleurNom + ';">' + echapperHtml(elu.nom) + "</div>";

  if (fonctions.length) {
    texte +=
      '<div style="font-size:10px;line-height:1.2;color:' + c.couleurFonctions + ';">' +
      fonctions.map(echapperHtml).join("<br>") + "</div>";
  }

  if (nonVide(elu.telephone)) {
    texte +=
      '<div style="padding-top:5px;font-size:9px;">' +
      '<a href="tel:' + echapperHtml(numeroPourLien(elu.telephone)) + '" style="color:' + c.couleurTelephone +
      ';text-decoration:none;">' + echapperHtml(elu.telephone) + "</a></div>";
  }

  texte +=
    '<div style="padding-top:' + (nonVide(elu.telephone) ? 3 : 7) + 'px;font-size:11px;">' +
    '<a href="mailto:' + echapperHtml(adresse) + '" style="color:' + c.couleurLien +
    ';text-decoration:underline;">' + echapperHtml(adresse) + "</a></div>";

  if (lignesAdresse.length) {
    texte +=
      '<div style="padding-top:4px;font-size:9px;line-height:1.2;color:' + c.couleurAdresse + ';">' +
      lignesAdresse.map(echapperHtml).join("<br>") + "</div>";
  }

  return (
    '<table cellpadding="0" cellspacing="0" border="0" style="font-family:' + c.police + ';border-collapse:collapse;">' +
    "<tr>" +
    '<td style="vertical-align:middle;padding-right:14px;">' +
    '<img src="' + echapperHtml(srcLogo) + '" alt="' + echapperHtml(c.nomOrganisation) + '" width="' + c.logoLargeur +
    '" style="display:block;width:' + c.logoLargeur + 'px;height:auto;border:0;">' +
    "</td>" +
    '<td style="vertical-align:middle;white-space:nowrap;">' +
    texte +
    "</td>" +
    "</tr>" +
    "</table>"
  );
}

// Garantit qu'une fonction de rappel n'est appelée qu'une seule fois.
function uneSeuleFois(fn) {
  let fait = false;
  return function () {
    if (fait) return;
    fait = true;
    fn.apply(null, arguments);
  };
}

// Adresse d'envoi : champ « De » si disponible, sinon compte connecté.
function obtenirAdresseExpediteur(item, rappel) {
  const profil = Office.context.mailbox.userProfile;
  const parDefaut = (profil && profil.emailAddress) || "";
  if (item && item.from && typeof item.from.getAsync === "function") {
    item.from.getAsync(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.emailAddress) {
        rappel(r.value.emailAddress);
      } else {
        rappel(parDefaut);
      }
    });
  } else {
    rappel(parDefaut);
  }
}

function telechargerEnBase64(url, rappel) {
  const fin = uneSeuleFois(rappel);
  if (typeof fetch !== "function" || typeof FileReader !== "function") return fin(null);
  fetch(url, { cache: "no-cache" })
    .then(function (rep) {
      return rep.ok ? rep.blob() : null;
    })
    .then(function (blob) {
      if (!blob) return fin(null);
      const lecteur = new FileReader();
      lecteur.onloadend = function () {
        const s = String(lecteur.result || "");
        const i = s.indexOf(",");
        fin(i >= 0 ? s.slice(i + 1) : null);
      };
      lecteur.onerror = function () {
        fin(null);
      };
      lecteur.readAsDataURL(blob);
    })
    .catch(function () {
      fin(null);
    });
}

// Mode "integre" : joint le logo au message. En cas d'échec, revient au lien.
function preparerLogo(item, rappel) {
  const fin = uneSeuleFois(rappel);
  if (CONFIG.logoMode !== "integre" || typeof item.addFileAttachmentFromBase64Async !== "function") {
    return fin(CONFIG.logoUrl);
  }
  const extension = (CONFIG.logoUrl.split(".").pop() || "jpg").toLowerCase();
  const nomFichier = "logo-cse." + extension;
  telechargerEnBase64(CONFIG.logoUrl, function (base64) {
    if (!base64) return fin(CONFIG.logoUrl);
    item.addFileAttachmentFromBase64Async(base64, nomFichier, { isInline: true }, function (r) {
      fin(r.status === Office.AsyncResultStatus.Succeeded ? "cid:" + nomFichier : CONFIG.logoUrl);
    });
  });
}

function insererSignature(event) {
  const terminer = uneSeuleFois(function () {
    try {
      event.completed();
    } catch (e) {
      /* rien */
    }
  });
  // Sécurité : Outlook mobile coupe le complément au bout de 60 secondes.
  setTimeout(terminer, 45000);

  try {
    const item = Office.context.mailbox.item;
    obtenirAdresseExpediteur(item, function (adresse) {
      try {
        const elu = trouverElu(adresse);
        if (!elu) return terminer();
        preparerLogo(item, function (srcLogo) {
          try {
            const html = construireSignature(adresse, elu, srcLogo);
            item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
              if (r.status === Office.AsyncResultStatus.Failed) {
                console.log("Signature CSE : " + r.error.message);
              }
              terminer();
            });
          } catch (e) {
            console.log("Signature CSE : " + e);
            terminer();
          }
        });
      } catch (e) {
        console.log("Signature CSE : " + e);
        terminer();
      }
    });
  } catch (e) {
    console.log("Signature CSE : " + e);
    terminer();
  }
}

// Déclenché automatiquement à l'ouverture d'un nouveau message, d'une réponse ou d'un transfert.
function onNewMessageComposeHandler(event) {
  insererSignature(event);
}

// Bouton « Réappliquer la signature » (Outlook sur le web et nouvel Outlook).
function reappliquerSignature(event) {
  insererSignature(event);
}

if (typeof Office !== "undefined") {
  if (typeof Office.onReady === "function") Office.onReady();
  if (Office.actions && typeof Office.actions.associate === "function") {
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
    Office.actions.associate("reappliquerSignature", reappliquerSignature);
  }
}

// Utilisé uniquement pour les tests automatiques (sans effet dans Outlook).
if (typeof module !== "undefined" && module.exports) {
  module.exports = { CONFIG, ELUS, construireSignature, trouverElu, numeroPourLien, insererSignature };
}
