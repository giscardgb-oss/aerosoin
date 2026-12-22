// Catalogue de la boutique. Pour ajouter un produit : copier un bloc { ... } et changer les valeurs.
// price : prix en FCFA, ou null pour « Prix sur WhatsApp ».
var PRODUITS = window.PRODUITS = [
  {
    id: "mini-climatiseur",
    category: "Électroménager",
    name: "Mini climatiseur & humidificateur portable USB",
    price: 7500,
    images: ["produits/mini-climatiseur-1.jpg", "produits/mini-climatiseur-2.jpg", "produits/mini-climatiseur-3.jpg"],
    tag: "Spécial chaleur",
    points: [
      "Air frais + brume fraîche devant vous",
      "Glaçons et eau dans le réservoir, et c'est prêt",
      "Branché en USB : prise, ordinateur ou power bank",
      "Plusieurs vitesses, poignée de transport",
    ],
    note: "Il rafraîchit l'air devant vous : ce n'est pas un climatiseur de pièce.",
  },
  {
    id: "ampoule-led-rgb",
    category: "Maison",
    name: "Ampoule LED couleurs avec télécommande – 9 W",
    price: 5000,
    images: ["produits/ampoule-led-rgb-1.jpg", "produits/ampoule-led-rgb-2.jpg", "produits/ampoule-led-rgb-3.jpg", "produits/ampoule-led-rgb-4.jpg"],
    tag: "Nouveau",
    points: [
      "Changez la couleur de la pièce en un clic",
      "Télécommande incluse : couleurs, blanc, luminosité",
      "Se visse comme une ampoule normale (culot E27)",
      "Basse consommation : 9 W",
    ],
  },
  {
    id: "bain-de-pieds",
    category: "Bien-être",
    name: "Bain de pieds massant pliable",
    price: null,
    images: ["produits/bain-de-pieds-1.jpg", "produits/bain-de-pieds-2.jpg", "produits/bain-de-pieds-3.jpg"],
    tag: "Idée cadeau",
    points: [
      "Bulles et rouleaux de massage",
      "Se plie à plat pour le rangement",
      "Un moment de détente après la journée",
    ],
  },
  {
    id: "mini-humidificateur",
    category: "Maison",
    name: "Mini humidificateur USB avec veilleuse",
    price: null,
    images: ["produits/mini-humidificateur-1.jpg", "produits/mini-humidificateur-2.jpg", "produits/mini-humidificateur-3.jpg"],
    tag: "Spécial harmattan",
    points: [
      "Brume fine contre l'air sec",
      "Veilleuse douce pour la nuit",
      "Branché en USB, tient dans la main",
    ],
    note: "Utilisez de l'eau propre uniquement.",
  },
];
