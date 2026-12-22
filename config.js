// Adresse du programme Google (Déployer > Application Web). Vide = le site utilise produits.js et l'e-mail de secours.
window.AEROSOIN_API = "https://script.google.com/macros/s/AKfycbwHvmS4M0zmBFiWzamFVWA8bR245CzDSzkP3Jb3bqERwMKcnw1oH3aj8gv1yO57D-MB/exec";

// Produits masqués sur la boutique (sans les supprimer). Vider la liste pour les remettre.
window.AEROSOIN_HIDDEN = ["mini-climatiseur", "ampoule-led-rgb", "bain-de-pieds", "mini-humidificateur"];

// Catégorie de chaque produit (identifiant du produit → catégorie).
// Utilisé tant que le programme Google n'enregistre pas les catégories ; une catégorie remplie dans l'admin (programme v4) passe avant.
window.AEROSOIN_CATS = {
  "distributeur-de-boissons-globe-3-5-l-avec-robinet": "Maison & fêtes",
  "kit-cables-et-adaptateurs-de-charge-rapide-60-w-boite-de-ran": "Téléphone & accessoires",
  "camera-de-surveillance-solaire-4g-4-objectifs-rotative": "Sécurité & surveillance",
  "camera-de-poche-stabilisee-avec-ecran-vlog-et-tiktok": "Photo & vidéo",
  "mini-climatiseur": "Électroménager",
  "ampoule-led-rgb": "Maison & fêtes",
  "bain-de-pieds": "Bien-être",
  "mini-humidificateur": "Bien-être"
};
