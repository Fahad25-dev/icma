"""Déclaration des modules CRUD génériques (liste, ajout, modification, suppression)."""
from .forms import DocumentWordForm, FactureForm, PaiementForm, form_pour
from .models import (Categorie, Client, Commande, Depense, Devis, DocumentWord, Employe, Facture, Fournisseur,
                     Machine, Matiere, MouvementStock, Paiement, Produit)

# Colonnes : (attribut, libellé, format)  — format : None | 'money' | 'date' | 'badge' | 'bool' | 'qte'
MODULES = {
    'clients': dict(
        model=Client, titre='Clients', icone='bi-people', singulier='client',
        colonnes=[('nom', 'Nom', None), ('get_type_client_display', 'Type', 'badge'), ('telephone', 'Téléphone', None),
                  ('email', 'Email', None), ('ville', 'Ville', None), ('date_creation', 'Inscrit le', 'date')],
        recherche=['nom', 'telephone', 'email', 'ville'], filtre='type_client'),
    'devis': dict(
        model=Devis, titre='Devis', icone='bi-file-earmark-text', singulier='devis',
        colonnes=[('numero', 'N°', None), ('client', 'Client', None), ('objet', 'Objet', None), ('montant', 'Montant', 'money'),
                  ('date', 'Date', 'date'), ('date_validite', 'Validité', 'date'), ('get_statut_display', 'Statut', 'badge')],
        recherche=['numero', 'objet', 'client__nom'], filtre='statut', select=['client']),
    'commandes': dict(
        model=Commande, titre='Commandes', icone='bi-cart3', singulier='commande',
        colonnes=[('numero', 'N°', None), ('client', 'Client', None), ('date', 'Date', 'date'),
                  ('date_livraison', 'Livraison', 'date'), ('get_priorite_display', 'Priorité', 'badge'),
                  ('total', 'Total', 'money'), ('get_statut_display', 'Statut', 'badge')],
        recherche=['numero', 'client__nom', 'notes'], filtre='statut', select=['client'], prefetch=['lignes'],
        lien_detail='commande_detail', url_ajout='commande_ajouter', url_modif='commande_modifier'),
    'factures': dict(
        model=Facture, titre='Factures', icone='bi-receipt', singulier='facture', form=FactureForm,
        colonnes=[('numero', 'N°', None), ('commande', 'Commande', None), ('client', 'Client', None), ('date', 'Date', 'date'),
                  ('date_echeance', 'Échéance', 'date'), ('montant', 'Montant', 'money'), ('reste', 'Reste à payer', 'money'),
                  ('get_statut_display', 'Statut', 'badge')],
        recherche=['numero', 'commande__numero', 'commande__client__nom'], filtre='statut',
        select=['commande__client'], lien_detail='facture_detail'),
    'documents': dict(
        model=DocumentWord, titre='Traitement des documents', icone='bi-file-earmark-word', singulier='document', form=DocumentWordForm,
        colonnes=[('titre', 'Titre', None), ('client', 'Client', None), ('nom_fichier', 'Fichier', None),
                  ('nb_versions', 'Versions', None), ('get_statut_display', 'Statut', 'badge'), ('date_modification', 'Modifié le', 'date')],
        recherche=['titre', 'client__nom'], filtre='statut', select=['client'], lien_detail='document_atelier',
        apres_creation='document_atelier'),
    'paiements': dict(
        model=Paiement, titre='Paiements', icone='bi-cash-coin', singulier='paiement', form=PaiementForm,
        colonnes=[('date', 'Date', 'date'), ('facture', 'Facture', None), ('facture.commande.client', 'Client', None),
                  ('montant', 'Montant', 'money'), ('get_mode_display', 'Mode', 'badge'), ('reference', 'Référence', None)],
        recherche=['facture__numero', 'reference', 'facture__commande__client__nom'], filtre='mode',
        select=['facture__commande__client']),
    'produits': dict(
        model=Produit, titre='Produits & services', icone='bi-printer', singulier='produit',
        colonnes=[('nom', 'Désignation', None), ('categorie', 'Catégorie', None), ('get_unite_display', 'Unité', None),
                  ('prix_unitaire', 'Prix unitaire', 'money'), ('cout_revient', 'Coût de revient', 'money'), ('actif', 'Actif', 'bool')],
        recherche=['nom', 'categorie__nom'], filtre='categorie', select=['categorie']),
    'categories': dict(
        model=Categorie, titre='Catégories', icone='bi-tags', singulier='catégorie',
        colonnes=[('nom', 'Nom', None), ('description', 'Description', None)], recherche=['nom']),
    'machines': dict(
        model=Machine, titre='Machines', icone='bi-gear-wide-connected', singulier='machine',
        colonnes=[('nom', 'Nom', None), ('get_type_machine_display', 'Type', None), ('marque', 'Marque / Modèle', None),
                  ('get_statut_display', 'Statut', 'badge'), ('derniere_maintenance', 'Dern. maintenance', 'date'),
                  ('prochaine_maintenance', 'Proch. maintenance', 'date')],
        recherche=['nom', 'marque'], filtre='statut'),
    'matieres': dict(
        model=Matiere, titre='Stock des matières', icone='bi-box-seam', singulier='matière',
        colonnes=[('nom', 'Désignation', None), ('get_type_matiere_display', 'Type', None), ('quantite', 'Stock', 'qte'),
                  ('seuil_alerte', 'Seuil', None), ('unite', 'Unité', None), ('prix_achat', 'Prix d\'achat', 'money'),
                  ('valeur', 'Valeur stock', 'money'), ('fournisseur', 'Fournisseur', None)],
        recherche=['nom', 'fournisseur__nom'], filtre='type_matiere', select=['fournisseur']),
    'mouvements': dict(
        model=MouvementStock, titre='Mouvements de stock', icone='bi-arrow-left-right', singulier='mouvement',
        colonnes=[('date', 'Date', 'date'), ('matiere', 'Matière', None), ('get_type_mouvement_display', 'Type', 'badge'),
                  ('quantite', 'Quantité', None), ('motif', 'Motif', None)],
        recherche=['matiere__nom', 'motif'], filtre='type_mouvement', select=['matiere']),
    'fournisseurs': dict(
        model=Fournisseur, titre='Fournisseurs', icone='bi-truck', singulier='fournisseur',
        colonnes=[('nom', 'Nom', None), ('contact', 'Contact', None), ('telephone', 'Téléphone', None),
                  ('email', 'Email', None), ('adresse', 'Adresse', None)],
        recherche=['nom', 'contact', 'email']),
    'employes': dict(
        model=Employe, titre='Employés', icone='bi-person-badge', singulier='employé',
        colonnes=[('nom', 'Nom', None), ('prenom', 'Prénom', None), ('get_poste_display', 'Poste', 'badge'),
                  ('telephone', 'Téléphone', None), ('salaire', 'Salaire', 'money'), ('date_embauche', 'Embauché le', 'date'),
                  ('actif', 'Actif', 'bool')],
        recherche=['nom', 'prenom', 'telephone'], filtre='poste'),
    'depenses': dict(
        model=Depense, titre='Dépenses', icone='bi-wallet2', singulier='dépense',
        colonnes=[('date', 'Date', 'date'), ('libelle', 'Libellé', None), ('get_categorie_display', 'Catégorie', 'badge'),
                  ('montant', 'Montant', 'money'), ('fournisseur', 'Fournisseur', None)],
        recherche=['libelle', 'fournisseur__nom'], filtre='categorie', select=['fournisseur']),
}

for cfg in MODULES.values():
    cfg.setdefault('form', None)
    if cfg['form'] is None:
        cfg['form'] = form_pour(cfg['model'])

# Organisation du menu latéral
MENU = [
    ('Ventes', ['clients', 'devis', 'commandes', 'production', 'factures', 'paiements', 'documents']),
    ('Production', ['produits', 'categories', 'machines']),
    ('Stock & achats', ['matieres', 'mouvements', 'fournisseurs']),
    ('Gestion', ['employes', 'depenses']),
]
