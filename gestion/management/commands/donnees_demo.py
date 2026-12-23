"""Génère des données de démonstration réalistes : python3 manage.py donnees_demo [--reset]"""
import random
from datetime import date, timedelta
from decimal import Decimal

from django.core.management.base import BaseCommand
from django.db import transaction
from django.utils import timezone

from gestion.models import (Categorie, Client, Commande, Depense, Devis, Employe, Facture, Fournisseur,
                            LigneCommande, Machine, Matiere, MouvementStock, Paiement, Produit)

PRENOMS = ['Ahmed', 'Fatima', 'Youssef', 'Amina', 'Karim', 'Sara', 'Omar', 'Nadia', 'Ali', 'Leila', 'Hassan', 'Mariam', 'Ibrahim', 'Zainab']
NOMS = ['Benali', 'Houmadi', 'Diallo', 'Martin', 'Saïd', 'Moussa', 'Bernard', 'El Idrissi', 'Traoré', 'Abdallah', 'Dupont', 'Mohamed']
ENTREPRISES = ['Hôtel Le Lagon', 'Pharmacie Centrale', 'École Les Étoiles', 'Restaurant La Baie', 'Banque Atlas', 'Clinique Al Amal',
               'Supermarché Prix Bas', 'Agence Voyage Horizon', 'Cabinet Juridique Lex', 'Garage AutoPlus', 'Boulangerie Dorée',
               'Mairie Centrale', 'Ministère de la Santé', 'ONG Espoir', 'Université Nationale', 'Télécom Plus', 'Assurances Sécura',
               'Agence Immobilière Habitat', 'Club Sportif Étoile', 'Festival Musiques']
VILLES = ['Centre-ville', 'Quartier Nord', 'Zone industrielle', 'Port', 'Quartier Sud']

PRODUITS = {
    'Petits formats': [('Cartes de visite (100 ex.)', 'cent', 150, 60), ('Flyers A5 (100 ex.)', 'cent', 220, 90), ('Flyers A4 (100 ex.)', 'cent', 350, 140), ('Étiquettes autocollantes', 'cent', 180, 70)],
    'Grand format': [('Bâche publicitaire', 'm2', 120, 45), ('Roll-up 85x200', 'unite', 650, 280), ('Affiche A2', 'unite', 40, 12), ('Panneau Forex', 'm2', 280, 110)],
    'Édition': [('Brochure 16 pages', 'unite', 25, 9), ('Livre / mémoire relié', 'unite', 90, 35), ('Calendrier mural', 'unite', 45, 16), ('Catalogue 32 pages', 'unite', 48, 20)],
    'Papeterie': [('Papier en-tête (500 ex.)', 'unite', 400, 160), ('Enveloppes personnalisées (100)', 'cent', 260, 110), ('Bloc-notes A5', 'unite', 30, 11), ('Carnet de factures', 'unite', 70, 25)],
    'Textile & objets': [('T-shirt sérigraphié', 'unite', 60, 28), ('Mug personnalisé', 'unite', 50, 18), ('Stylo gravé', 'unite', 12, 4)],
    'Services graphiques': [('Création de logo', 'unite', 1500, 300), ('Mise en page / PAO', 'page', 80, 20), ('Photocopie N&B', 'page', 0.5, 0.15), ('Impression couleur A4', 'page', 2, 0.6)],
}
MATIERES = [('Papier A4 80g', 'papier', 'rame', 40, 15, 35), ('Papier A3 90g', 'papier', 'rame', 18, 8, 70), ('Papier couché 350g', 'papier', 'rame', 6, 10, 180),
            ('Papier couché 135g', 'papier', 'rame', 22, 10, 120), ('Encre Cyan', 'encre', 'cartouche', 4, 5, 450), ('Encre Magenta', 'encre', 'cartouche', 9, 5, 450),
            ('Encre Jaune', 'encre', 'cartouche', 11, 5, 450), ('Encre Noire', 'encre', 'cartouche', 3, 6, 400), ('Toner laser noir', 'encre', 'toner', 7, 4, 900),
            ('Bâche frontlit 440g', 'support', 'm²', 210, 80, 25), ('Vinyle adhésif', 'support', 'm²', 45, 50, 30), ('Plaques offset', 'plaque', 'unité', 120, 50, 22),
            ('Film de pelliculage', 'finition', 'rouleau', 5, 3, 350), ('Spirales de reliure', 'finition', 'boîte', 12, 5, 90)]


class Command(BaseCommand):
    help = 'Remplit la base icma avec des données de démonstration'

    def add_arguments(self, parser):
        parser.add_argument('--reset', action='store_true', help='Vide les tables avant de générer')

    @transaction.atomic
    def handle(self, *args, **opts):
        random.seed(42)
        if opts['reset']:
            for m in [Paiement, Facture, LigneCommande, Commande, Devis, MouvementStock, Depense, Matiere, Produit,
                      Categorie, Machine, Employe, Client, Fournisseur]:
                m.objects.all().delete()

        today = timezone.localdate()
        debut = date(today.year - 1, 1, 1)
        jours = (today - debut).days

        fournisseurs = [Fournisseur.objects.create(nom=n, contact=random.choice(PRENOMS), telephone=f'+000 {random.randint(300,399)} {random.randint(1000,9999)}',
                                                   email=f'contact@{n.lower().replace(" ", "")}.com', adresse=random.choice(VILLES))
                        for n in ['PapierPro Distribution', 'EncreMax', 'Signalétique Import', 'Office Supplies SA', 'TechPrint Services']]

        produits = []
        for cat, items in PRODUITS.items():
            c = Categorie.objects.create(nom=cat)
            for nom, unite, prix, cout in items:
                produits.append(Produit.objects.create(nom=nom, categorie=c, unite=unite, prix_unitaire=Decimal(str(prix)), cout_revient=Decimal(str(cout))))

        for nom, t, u, q, s, p in MATIERES:
            Matiere.objects.create(nom=nom, type_matiere=t, unite=u, quantite=q, seuil_alerte=s, prix_achat=p, fournisseur=random.choice(fournisseurs))

        machines = [Machine.objects.create(nom=n, type_machine=t, marque=m, statut=s, date_achat=date(2020 + i % 5, 3, 1),
                                           derniere_maintenance=today - timedelta(days=random.randint(10, 120)),
                                           prochaine_maintenance=today + timedelta(days=random.randint(5, 90)))
                    for i, (n, t, m, s) in enumerate([('Offset 4 couleurs', 'offset', 'Heidelberg SM 52', 'active'), ('Presse numérique', 'numerique', 'Konica Minolta C3080', 'active'),
                                                      ('Traceur grand format', 'grand_format', 'Epson SureColor S80600', 'active'), ('Photocopieur', 'numerique', 'Canon iR-ADV', 'maintenance'),
                                                      ('Massicot', 'finition', 'Polar 78', 'active'), ('Plastifieuse', 'finition', 'GMP Excelam', 'panne'),
                                                      ('Presse sérigraphie', 'serigraphie', 'M&R Sidewinder', 'active')])]

        employes = [Employe.objects.create(nom=random.choice(NOMS), prenom=p, poste=poste, telephone=f'+000 {random.randint(300,399)} {random.randint(1000,9999)}',
                                           salaire=sal, date_embauche=date(2019 + i % 6, 1 + i, 1))
                    for i, (p, poste, sal) in enumerate([('Ahmed', 'gerant', 12000), ('Sara', 'infographiste', 6500), ('Karim', 'operateur', 5000),
                                                         ('Omar', 'operateur', 4800), ('Nadia', 'commercial', 5500), ('Leila', 'comptable', 6000), ('Ali', 'livreur', 3500)])]

        clients = []
        for i in range(70):
            if i < len(ENTREPRISES):
                nom, t = ENTREPRISES[i], ('administration' if any(k in ENTREPRISES[i] for k in ['Mairie', 'Ministère', 'Université']) else 'entreprise')
            else:
                nom, t = f'{random.choice(PRENOMS)} {random.choice(NOMS)}', random.choice(['particulier', 'particulier', 'entreprise'])
            clients.append(Client.objects.create(nom=nom, type_client=t, telephone=f'+000 {random.randint(300,399)} {random.randint(1000,9999)}',
                                                 email=f'client{i}@exemple.com', ville=random.choice(VILLES),
                                                 date_creation=debut + timedelta(days=random.randint(0, jours))))
        gros = clients[:20]

        # Commandes, croissance progressive + saisonnalité (rentrée, fin d'année)
        saison = {1: .8, 2: .8, 3: 1, 4: 1, 5: 1.1, 6: 1.2, 7: .7, 8: .6, 9: 1.4, 10: 1.1, 11: 1.3, 12: 1.6}
        for j in range(jours + 1):
            d = debut + timedelta(days=j)
            if d.weekday() == 6:
                continue
            croissance = 1 + j / jours * .6
            for _ in range(int(random.random() * 2.2 * saison[d.month] * croissance)):
                cand = [c for c in clients if c.date_creation <= d] or clients
                client = random.choice([c for c in gros if c.date_creation <= d] or cand) if random.random() < .55 else random.choice(cand)
                age = (today - d).days
                if age > 20:
                    statut = random.choices(['livree', 'annulee'], [95, 5])[0]
                elif age > 7:
                    statut = random.choice(['production', 'terminee', 'livree', 'livree'])
                else:
                    statut = random.choice(['attente', 'maquette', 'production', 'terminee'])
                cmd = Commande.objects.create(client=client, date=d, date_livraison=d + timedelta(days=random.randint(2, 12)), statut=statut,
                                              priorite='urgente' if random.random() < .15 else 'normale',
                                              responsable=random.choice(employes[1:5]), machine=random.choice(machines))
                for p in random.sample(produits, random.randint(1, 3)):
                    q = random.choice([1, 2, 5, 10]) if p.unite in ('cent', 'unite', 'm2') else random.choice([50, 100, 200, 500])
                    LigneCommande.objects.create(commande=cmd, produit=p, quantite=q, prix_unitaire=p.prix_unitaire,
                                                 description=random.choice(['', 'Recto-verso', 'Quadrichromie', 'Pelliculage mat', 'Format standard']))
                if random.random() < .08:
                    cmd.remise = (cmd.sous_total * Decimal('0.1')).quantize(Decimal('1'))
                    cmd.save(update_fields=['remise'])

                if statut in ('terminee', 'livree') or (statut == 'production' and random.random() < .5):
                    fac = Facture.objects.create(commande=cmd, date=d + timedelta(days=random.randint(0, 5)), montant=cmd.total,
                                                 date_echeance=d + timedelta(days=30))
                    r = random.random()
                    if age > 45 and r < .93 or age <= 45 and r < .55:
                        Paiement.objects.create(facture=fac, montant=fac.montant, mode=random.choices([m[0] for m in Paiement.MODES], [40, 15, 25, 10, 10])[0],
                                                date=min(today, fac.date + timedelta(days=random.randint(0, 25))))
                    elif r < .97:
                        Paiement.objects.create(facture=fac, montant=(fac.montant / 2).quantize(Decimal('0.01')), mode='especes',
                                                date=min(today, fac.date + timedelta(days=random.randint(0, 10))))

            if random.random() < .25:
                cl = random.choice(clients)
                Devis.objects.create(client=cl, objet=random.choice(['Impression catalogue', 'Kit communication', 'Signalétique', 'Calendriers fin d\'année', 'Supports salon']),
                                     montant=random.randint(1500, 40000), date=d, date_validite=d + timedelta(days=30),
                                     statut=random.choices(['accepte', 'refuse', 'expire', 'envoye', 'brouillon'], [45, 20, 10, 15, 10])[0])

        # Dépenses mensuelles
        m = date(debut.year, debut.month, 1)
        while m <= today:
            fin = min(today, (m.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1))
            jour = lambda: m + timedelta(days=random.randint(0, (fin - m).days))
            Depense.objects.create(libelle=f'Salaires {m:%m/%Y}', categorie='salaire', montant=sum(e.salaire for e in employes), date=fin)
            Depense.objects.create(libelle=f'Loyer {m:%m/%Y}', categorie='loyer', montant=8000, date=m)
            Depense.objects.create(libelle='Facture électricité', categorie='electricite', montant=random.randint(2500, 4500), date=jour())
            for _ in range(random.randint(2, 4)):
                Depense.objects.create(libelle='Achat papier / encre', categorie='matiere', montant=random.randint(3000, 9000), date=jour(), fournisseur=random.choice(fournisseurs))
            if random.random() < .5:
                Depense.objects.create(libelle='Entretien machine', categorie='maintenance', montant=random.randint(800, 4000), date=jour())
            if random.random() < .6:
                Depense.objects.create(libelle='Carburant livraisons', categorie='transport', montant=random.randint(500, 1500), date=jour())
            if random.random() < .3:
                Depense.objects.create(libelle='Publicité réseaux sociaux', categorie='marketing', montant=random.randint(500, 3000), date=jour())
            m = fin + timedelta(days=1)

        # Mouvements de stock récents (sans modifier les quantités de départ)
        for mat in Matiere.objects.all():
            q0 = mat.quantite
            for _ in range(3):
                MouvementStock.objects.create(matiere=mat, type_mouvement=random.choice(['entree', 'sortie']), quantite=random.randint(1, 10),
                                              date=today - timedelta(days=random.randint(0, 60)), motif=random.choice(['Réception fournisseur', 'Consommation production', 'Inventaire']))
            Matiere.objects.filter(pk=mat.pk).update(quantite=q0)

        self.stdout.write(self.style.SUCCESS(
            f'OK : {Client.objects.count()} clients, {Commande.objects.count()} commandes, {Facture.objects.count()} factures, '
            f'{Paiement.objects.count()} paiements, {Depense.objects.count()} dépenses.'))
