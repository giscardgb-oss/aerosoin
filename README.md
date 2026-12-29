# Aerosoin – boutique

Site sans base de données, publié avec GitHub Pages. Les produits et les commandes sont gardés dans un Google Sheets.

- `index.html` : la boutique. `admin.html` : l'espace admin (code secret).
- `config.js` : adresse du programme Google (Application Web). Vide = catalogue de secours `produits.js` et e-mail de secours.
- `apps-script/Code.gs` : programme à coller dans le Google Sheets (Extensions > Apps Script).
- `pays.js` : pays, indicatifs et longueurs de numéros.

Commande : enregistrée dans l'onglet « Commandes », e-mail envoyé, puis WhatsApp s'ouvre avec la commande déjà écrite.

Ajout automatique (programme v7) : un produit écrit dans `nouveaux-produits.json` est copié une seule fois dans le Google Sheets. Pour le modifier ensuite depuis GitHub, augmenter son `rev`. Les changements et suppressions faits dans l'admin sont respectés. Ne jamais y mettre de coût d'achat : ce fichier est public.

## Adresses (29/12/2026)
- La boutique vit dans `aerosoin/aerosoin.github.io` → https://aerosoin.github.io/ : c'est là qu'on modifie les pages et les photos.
- L'ancien dépôt `giscardgb-oss/aerosoin` ne fait plus que renvoyer vers la nouvelle adresse. NE PAS LE SUPPRIMER : les photos des produits du Google Sheets y sont encore, et le programme Google (v7) lit `nouveaux-produits.json` à cette ancienne adresse.
- Nouveau produit : photos dans le nouveau dépôt, puis ajouter la même entrée dans `nouveaux-produits.json` des DEUX dépôts.
- Retour en arrière : dans l'ancien dépôt, `git revert` du commit « Ancienne adresse : renvoi ».
