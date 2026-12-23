from django.contrib import admin

from . import models

for m in [models.Client, models.Fournisseur, models.Categorie, models.Produit, models.Matiere, models.MouvementStock,
          models.Machine, models.Employe, models.Devis, models.Commande, models.LigneCommande, models.Facture,
          models.Paiement, models.Depense]:
    admin.site.register(m)

admin.site.site_header = 'ICMA — Administration'
