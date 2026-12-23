from decimal import Decimal

from django.db import models
from django.db.models import F, Sum
from django.urls import reverse
from django.utils import timezone


class Client(models.Model):
    TYPES = [('particulier', 'Particulier'), ('entreprise', 'Entreprise'), ('administration', 'Administration')]
    nom = models.CharField('Nom / Raison sociale', max_length=150)
    type_client = models.CharField('Type', max_length=20, choices=TYPES, default='particulier')
    telephone = models.CharField('Téléphone', max_length=30, blank=True)
    email = models.EmailField('Email', blank=True)
    adresse = models.CharField('Adresse', max_length=255, blank=True)
    ville = models.CharField('Ville', max_length=80, blank=True)
    date_creation = models.DateField('Date d\'inscription', default=timezone.localdate)

    class Meta:
        ordering = ['nom']
        verbose_name = 'client'

    def __str__(self):
        return self.nom


class Fournisseur(models.Model):
    nom = models.CharField('Nom', max_length=150)
    contact = models.CharField('Personne de contact', max_length=100, blank=True)
    telephone = models.CharField('Téléphone', max_length=30, blank=True)
    email = models.EmailField('Email', blank=True)
    adresse = models.CharField('Adresse', max_length=255, blank=True)

    class Meta:
        ordering = ['nom']

    def __str__(self):
        return self.nom


class Categorie(models.Model):
    nom = models.CharField('Nom', max_length=100, unique=True)
    description = models.CharField('Description', max_length=255, blank=True)

    class Meta:
        ordering = ['nom']
        verbose_name = 'catégorie'

    def __str__(self):
        return self.nom


class Produit(models.Model):
    """Produit ou service d'impression vendu (cartes de visite, flyers, bâches...)."""
    UNITES = [('unite', 'Unité'), ('cent', 'Centaine'), ('mille', 'Millier'), ('m2', 'm²'), ('page', 'Page')]
    nom = models.CharField('Désignation', max_length=150)
    categorie = models.ForeignKey(Categorie, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Catégorie')
    unite = models.CharField('Unité', max_length=10, choices=UNITES, default='unite')
    prix_unitaire = models.DecimalField('Prix unitaire', max_digits=10, decimal_places=2)
    cout_revient = models.DecimalField('Coût de revient', max_digits=10, decimal_places=2, default=0)
    actif = models.BooleanField('Actif', default=True)

    class Meta:
        ordering = ['nom']
        verbose_name = 'produit / service'

    def __str__(self):
        return self.nom


class Matiere(models.Model):
    """Matière première / consommable en stock (papier, encre, plaques...)."""
    TYPES = [('papier', 'Papier'), ('encre', 'Encre / Toner'), ('support', 'Support grand format'),
             ('plaque', 'Plaque offset'), ('finition', 'Finition'), ('autre', 'Autre')]
    nom = models.CharField('Désignation', max_length=150)
    type_matiere = models.CharField('Type', max_length=20, choices=TYPES, default='papier')
    unite = models.CharField('Unité', max_length=30, default='rame')
    quantite = models.DecimalField('Quantité en stock', max_digits=12, decimal_places=2, default=0)
    seuil_alerte = models.DecimalField('Seuil d\'alerte', max_digits=12, decimal_places=2, default=10)
    prix_achat = models.DecimalField('Prix d\'achat unitaire', max_digits=10, decimal_places=2, default=0)
    fournisseur = models.ForeignKey(Fournisseur, on_delete=models.SET_NULL, null=True, blank=True)

    class Meta:
        ordering = ['nom']
        verbose_name = 'matière / stock'
        verbose_name_plural = 'matières'

    def __str__(self):
        return f'{self.nom} ({self.unite})'

    @property
    def en_alerte(self):
        return self.quantite <= self.seuil_alerte

    @property
    def valeur(self):
        return self.quantite * self.prix_achat


class MouvementStock(models.Model):
    TYPES = [('entree', 'Entrée'), ('sortie', 'Sortie')]
    matiere = models.ForeignKey(Matiere, on_delete=models.CASCADE, related_name='mouvements', verbose_name='Matière')
    type_mouvement = models.CharField('Type', max_length=10, choices=TYPES)
    quantite = models.DecimalField('Quantité', max_digits=12, decimal_places=2)
    date = models.DateField('Date', default=timezone.localdate)
    motif = models.CharField('Motif', max_length=255, blank=True)

    class Meta:
        ordering = ['-date', '-id']
        verbose_name = 'mouvement de stock'

    def __str__(self):
        return f'{self.get_type_mouvement_display()} {self.quantite} {self.matiere.nom}'

    def _effet(self):
        return self.quantite if self.type_mouvement == 'entree' else -self.quantite

    def save(self, *args, **kwargs):
        # Met à jour le stock de la matière (annule l'ancien effet en cas de modification)
        if self.pk:
            ancien = MouvementStock.objects.get(pk=self.pk)
            Matiere.objects.filter(pk=ancien.matiere_id).update(quantite=F('quantite') - ancien._effet())
        super().save(*args, **kwargs)
        Matiere.objects.filter(pk=self.matiere_id).update(quantite=F('quantite') + self._effet())

    def delete(self, *args, **kwargs):
        Matiere.objects.filter(pk=self.matiere_id).update(quantite=F('quantite') - self._effet())
        return super().delete(*args, **kwargs)


class Machine(models.Model):
    TYPES = [('offset', 'Offset'), ('numerique', 'Numérique'), ('grand_format', 'Grand format'),
             ('serigraphie', 'Sérigraphie'), ('finition', 'Finition / Façonnage'), ('autre', 'Autre')]
    STATUTS = [('active', 'En service'), ('maintenance', 'En maintenance'), ('panne', 'En panne'), ('arret', 'À l\'arrêt')]
    nom = models.CharField('Nom', max_length=120)
    type_machine = models.CharField('Type', max_length=20, choices=TYPES, default='numerique')
    marque = models.CharField('Marque / Modèle', max_length=120, blank=True)
    statut = models.CharField('Statut', max_length=20, choices=STATUTS, default='active')
    date_achat = models.DateField('Date d\'achat', null=True, blank=True)
    derniere_maintenance = models.DateField('Dernière maintenance', null=True, blank=True)
    prochaine_maintenance = models.DateField('Prochaine maintenance', null=True, blank=True)

    class Meta:
        ordering = ['nom']

    def __str__(self):
        return self.nom


class Employe(models.Model):
    POSTES = [('gerant', 'Gérant'), ('infographiste', 'Infographiste'), ('operateur', 'Opérateur machine'),
              ('commercial', 'Commercial'), ('comptable', 'Comptable'), ('livreur', 'Livreur'), ('autre', 'Autre')]
    nom = models.CharField('Nom', max_length=100)
    prenom = models.CharField('Prénom', max_length=100)
    poste = models.CharField('Poste', max_length=20, choices=POSTES, default='operateur')
    telephone = models.CharField('Téléphone', max_length=30, blank=True)
    email = models.EmailField('Email', blank=True)
    salaire = models.DecimalField('Salaire mensuel', max_digits=10, decimal_places=2, default=0)
    date_embauche = models.DateField('Date d\'embauche', default=timezone.localdate)
    actif = models.BooleanField('Actif', default=True)

    class Meta:
        ordering = ['nom', 'prenom']
        verbose_name = 'employé'

    def __str__(self):
        return f'{self.prenom} {self.nom}'


class Devis(models.Model):
    STATUTS = [('brouillon', 'Brouillon'), ('envoye', 'Envoyé'), ('accepte', 'Accepté'), ('refuse', 'Refusé'), ('expire', 'Expiré')]
    numero = models.CharField('N° devis', max_length=30, unique=True, blank=True)
    client = models.ForeignKey(Client, on_delete=models.PROTECT, related_name='devis')
    objet = models.CharField('Objet', max_length=255)
    montant = models.DecimalField('Montant', max_digits=12, decimal_places=2)
    date = models.DateField('Date', default=timezone.localdate)
    date_validite = models.DateField('Valable jusqu\'au', null=True, blank=True)
    statut = models.CharField('Statut', max_length=20, choices=STATUTS, default='brouillon')

    class Meta:
        ordering = ['-date', '-id']
        verbose_name = 'devis'
        verbose_name_plural = 'devis'

    def __str__(self):
        return self.numero

    def save(self, *args, **kwargs):
        super().save(*args, **kwargs)
        if not self.numero:
            self.numero = f'DEV-{self.date:%Y}-{self.pk:05d}'
            super().save(update_fields=['numero'])


class Commande(models.Model):
    STATUTS = [('attente', 'En attente'), ('maquette', 'Maquette / BAT'), ('production', 'En production'),
               ('terminee', 'Terminée'), ('livree', 'Livrée'), ('annulee', 'Annulée')]
    PRIORITES = [('normale', 'Normale'), ('urgente', 'Urgente')]
    numero = models.CharField('N° commande', max_length=30, unique=True, blank=True)
    client = models.ForeignKey(Client, on_delete=models.PROTECT, related_name='commandes')
    date = models.DateField('Date de commande', default=timezone.localdate)
    date_livraison = models.DateField('Date de livraison prévue', null=True, blank=True)
    statut = models.CharField('Statut', max_length=20, choices=STATUTS, default='attente')
    priorite = models.CharField('Priorité', max_length=10, choices=PRIORITES, default='normale')
    responsable = models.ForeignKey(Employe, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Responsable')
    machine = models.ForeignKey(Machine, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Machine')
    remise = models.DecimalField('Remise', max_digits=10, decimal_places=2, default=0)
    notes = models.TextField('Notes', blank=True)

    class Meta:
        ordering = ['-date', '-id']

    def __str__(self):
        return self.numero

    def get_absolute_url(self):
        return reverse('commande_detail', args=[self.pk])

    def save(self, *args, **kwargs):
        super().save(*args, **kwargs)
        if not self.numero:
            self.numero = f'CMD-{self.date:%Y}-{self.pk:05d}'
            super().save(update_fields=['numero'])

    @property
    def sous_total(self):
        return sum((l.total for l in self.lignes.all()), Decimal('0'))

    @property
    def total(self):
        return self.sous_total - self.remise

    @property
    def en_retard(self):
        return (self.date_livraison and self.date_livraison < timezone.localdate()
                and self.statut not in ('livree', 'annulee'))


class LigneCommande(models.Model):
    commande = models.ForeignKey(Commande, on_delete=models.CASCADE, related_name='lignes')
    produit = models.ForeignKey(Produit, on_delete=models.PROTECT, verbose_name='Produit')
    description = models.CharField('Détails (format, papier, couleurs...)', max_length=255, blank=True)
    quantite = models.DecimalField('Quantité', max_digits=12, decimal_places=2, default=1)
    prix_unitaire = models.DecimalField('Prix unitaire', max_digits=10, decimal_places=2)

    @property
    def total(self):
        return (self.quantite or 0) * (self.prix_unitaire or 0)

    def __str__(self):
        return f'{self.produit} x {self.quantite}'


class Facture(models.Model):
    STATUTS = [('impayee', 'Impayée'), ('partielle', 'Partiellement payée'), ('payee', 'Payée')]
    numero = models.CharField('N° facture', max_length=30, unique=True, blank=True)
    commande = models.OneToOneField(Commande, on_delete=models.PROTECT, related_name='facture')
    date = models.DateField('Date', default=timezone.localdate)
    date_echeance = models.DateField('Échéance', null=True, blank=True)
    montant = models.DecimalField('Montant TTC', max_digits=12, decimal_places=2)
    statut = models.CharField('Statut', max_length=20, choices=STATUTS, default='impayee', editable=False)

    class Meta:
        ordering = ['-date', '-id']

    def __str__(self):
        return self.numero

    def save(self, *args, **kwargs):
        super().save(*args, **kwargs)
        if not self.numero:
            self.numero = f'FAC-{self.date:%Y}-{self.pk:05d}'
            super().save(update_fields=['numero'])

    @property
    def client(self):
        return self.commande.client

    @property
    def montant_paye(self):
        return self.paiements.aggregate(s=Sum('montant'))['s'] or Decimal('0')

    @property
    def reste(self):
        return self.montant - self.montant_paye

    def maj_statut(self):
        paye = self.montant_paye
        statut = 'payee' if paye >= self.montant else ('partielle' if paye > 0 else 'impayee')
        Facture.objects.filter(pk=self.pk).update(statut=statut)


class Paiement(models.Model):
    MODES = [('especes', 'Espèces'), ('cheque', 'Chèque'), ('virement', 'Virement'), ('carte', 'Carte bancaire'), ('mobile', 'Mobile money')]
    facture = models.ForeignKey(Facture, on_delete=models.CASCADE, related_name='paiements')
    montant = models.DecimalField('Montant', max_digits=12, decimal_places=2)
    date = models.DateField('Date', default=timezone.localdate)
    mode = models.CharField('Mode de paiement', max_length=20, choices=MODES, default='especes')
    reference = models.CharField('Référence', max_length=100, blank=True)

    class Meta:
        ordering = ['-date', '-id']

    def __str__(self):
        return f'{self.montant} - {self.facture}'

    def save(self, *args, **kwargs):
        super().save(*args, **kwargs)
        self.facture.maj_statut()

    def delete(self, *args, **kwargs):
        facture = self.facture
        r = super().delete(*args, **kwargs)
        facture.maj_statut()
        return r


class Depense(models.Model):
    CATEGORIES = [('matiere', 'Achat matières'), ('salaire', 'Salaires'), ('loyer', 'Loyer'), ('electricite', 'Électricité / Eau'),
                  ('maintenance', 'Maintenance machines'), ('transport', 'Transport'), ('marketing', 'Marketing'), ('autre', 'Autre')]
    libelle = models.CharField('Libellé', max_length=200)
    categorie = models.CharField('Catégorie', max_length=20, choices=CATEGORIES, default='autre')
    montant = models.DecimalField('Montant', max_digits=12, decimal_places=2)
    date = models.DateField('Date', default=timezone.localdate)
    fournisseur = models.ForeignKey(Fournisseur, on_delete=models.SET_NULL, null=True, blank=True)

    class Meta:
        ordering = ['-date', '-id']
        verbose_name = 'dépense'

    def __str__(self):
        return self.libelle


class DocumentWord(models.Model):
    """Document Word importé pour une mise en forme (mémoire, rapport...)."""
    STATUTS = [('importe', 'Importé'), ('en_cours', 'En cours de mise en forme'), ('valide', 'Version validée')]
    titre = models.CharField('Titre du document', max_length=200)
    client = models.ForeignKey(Client, on_delete=models.SET_NULL, null=True, blank=True, related_name='documents')
    commande = models.ForeignKey(Commande, on_delete=models.SET_NULL, null=True, blank=True, related_name='documents')
    fichier_original = models.FileField('Fichier Word (.docx)', upload_to='documents/originaux/')
    brouillon = models.FileField('Brouillon', upload_to='documents/brouillons/', blank=True, editable=False)
    parametres = models.JSONField('Réglages appliqués', default=dict, blank=True, editable=False)
    statut = models.CharField('Statut', max_length=20, choices=STATUTS, default='importe', editable=False)
    date_creation = models.DateTimeField('Importé le', auto_now_add=True)
    date_modification = models.DateTimeField('Modifié le', auto_now=True)

    class Meta:
        ordering = ['-date_modification']
        verbose_name = 'document'

    def __str__(self):
        return self.titre

    @property
    def nb_versions(self):
        return self.versions.count()

    @property
    def nom_fichier(self):
        import os
        return os.path.basename(self.fichier_original.name)


class VersionDocument(models.Model):
    document = models.ForeignKey(DocumentWord, on_delete=models.CASCADE, related_name='versions')
    numero = models.PositiveIntegerField('Version')
    fichier = models.FileField(upload_to='documents/versions/')
    parametres = models.JSONField(default=dict)
    commentaire = models.CharField('Commentaire', max_length=255, blank=True)
    auteur = models.ForeignKey('auth.User', on_delete=models.SET_NULL, null=True, blank=True)
    date = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-numero']
        unique_together = [('document', 'numero')]

    def __str__(self):
        return f'{self.document} — v{self.numero}'

    @property
    def source_cle(self):
        return f'v{self.numero}'


class Profil(models.Model):
    """Rôle et droits d'accès d'un utilisateur de l'application."""
    ROLES = [('admin', 'Administrateur'), ('assistant', 'Assistant(e)')]
    user = models.OneToOneField('auth.User', on_delete=models.CASCADE, related_name='profil')
    role = models.CharField('Rôle', max_length=20, choices=ROLES, default='assistant')
    modules = models.JSONField('Modules autorisés', default=list, blank=True)
    telephone = models.CharField('Téléphone', max_length=30, blank=True)

    def __str__(self):
        return f'{self.user} ({self.get_role_display()})'
