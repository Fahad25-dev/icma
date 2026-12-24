# ICMA — Système de gestion d'imprimerie

Application web Django + PostgreSQL (base `icma`), thème bleu ciel et blanc.

## Lancer le projet

```bash
pip3 install django psycopg2-binary python-docx
createdb -U postgres icma
python3 manage.py migrate
python3 manage.py createsuperuser          # crée votre compte administrateur
python3 manage.py donnees_demo             # (optionnel) données de démonstration
python3 manage.py runserver
```

Ouvrir http://127.0.0.1:8000 et se connecter.
Pour repartir de zéro avec les données de démo : `python3 manage.py donnees_demo --reset`.

## Configuration (`icma/settings.py`)
- `DATABASES` : utilisateur / mot de passe PostgreSQL (par défaut `postgres` sans mot de passe, 127.0.0.1:5432).
- `DEVISE` : devise affichée (`DH`, `€`, `FCFA`, `KMF`...).
- `NOM_ENTREPRISE` : nom affiché sur les factures.

## Menus
- **Tableau de bord** : indicateurs clés + 14 graphiques (CA, encaissements, dépenses, bénéfice, commandes, clients, produits, stock…), filtre par année.
- **Ventes** : Traitement des documents (import Word .docx, panneau de mise en forme de mémoire : police, tailles, interligne, marges, titres, numérotation, table des matières, pagination, en-tête/pied ; modèles « Guide – Mémoire » et « Guide – Thèse » : numérotation en 3 sections, intercalaires, listes des figures et tableaux ; aperçu ; versions validées téléchargeables), Clients, Commandes (lignes d’articles, calcul automatique, changement de statut depuis le détail), Factures (génération depuis une commande, impression), Paiements (statut de facture mis à jour automatiquement).
- **Production** : Produits & services, Catégories, Machines.
- **Stock & achats** : Stock des matières (alertes de seuil), Mouvements de stock (mise à jour automatique des quantités), Fournisseurs.
- **Gestion** : Employés, Dépenses.
- **Administration** : Utilisateurs (admin Django).
- **Utilisateurs** (administrateur) : création des comptes, rôle Administrateur ou Assistant(e), choix des modules accessibles, activation/désactivation, suppression. Un(e) assistant(e) n'a jamais accès aux factures, aux paiements ni aux utilisateurs, et son tableau de bord n'affiche aucun montant facturé ou encaissé.
