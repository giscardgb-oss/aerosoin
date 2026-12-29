# Aerosoin – boutique

Site sans base de données, publié avec GitHub Pages. Les produits et les commandes sont gardés dans un Google Sheets.

- `index.html` : la boutique. `admin.html` : l'espace admin (code secret).
- `config.js` : adresse du programme Google (Application Web). Vide = catalogue de secours `produits.js` et e-mail de secours.
- `apps-script/Code.gs` : programme à coller dans le Google Sheets (Extensions > Apps Script).
- `pays.js` : pays, indicatifs et longueurs de numéros.

Commande : enregistrée dans l'onglet « Commandes », e-mail envoyé, puis WhatsApp s'ouvre avec la commande déjà écrite.

Ajout automatique (programme v7) : un produit écrit dans `nouveaux-produits.json` est copié une seule fois dans le Google Sheets. Pour le modifier ensuite depuis GitHub, augmenter son `rev`. Les changements et suppressions faits dans l'admin sont respectés. Ne jamais y mettre de coût d'achat : ce fichier est public.
