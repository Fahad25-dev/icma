from django import forms
from django.forms import inlineformset_factory, modelform_factory

from .models import Commande, Facture, LigneCommande, Paiement


class StyleMixin:
    """Applique les classes Bootstrap et les bons widgets à tous les champs."""

    def appliquer_style(self):
        for name, field in self.fields.items():
            w = field.widget
            if isinstance(w, forms.CheckboxInput):
                w.attrs['class'] = 'form-check-input'
                continue
            if isinstance(w, forms.Select):
                w.attrs['class'] = 'form-select'
            else:
                w.attrs['class'] = 'form-control'
            if isinstance(field, forms.DateField):
                w.input_type = 'date'
                w.format = '%Y-%m-%d'
            if isinstance(w, forms.Textarea):
                w.attrs['rows'] = 3


class BaseStyledForm(StyleMixin, forms.ModelForm):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.appliquer_style()


def form_pour(model, exclude=('numero',)):
    exclude = [f for f in exclude if f in [x.name for x in model._meta.fields]]
    return modelform_factory(model, form=BaseStyledForm, exclude=exclude)


class CommandeForm(BaseStyledForm):
    class Meta:
        model = Commande
        exclude = ['numero']


class LigneForm(BaseStyledForm):
    class Meta:
        model = LigneCommande
        fields = ['produit', 'description', 'quantite', 'prix_unitaire']


LigneFormSet = inlineformset_factory(Commande, LigneCommande, form=LigneForm, extra=0, can_delete=True, min_num=1, validate_min=True)


class FactureForm(BaseStyledForm):
    class Meta:
        model = Facture
        fields = ['commande', 'date', 'date_echeance', 'montant']

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        qs = Commande.objects.exclude(statut='annulee').filter(facture__isnull=True)
        if self.instance.pk:
            qs = Commande.objects.filter(pk=self.instance.commande_id) | qs
        self.fields['commande'].queryset = qs.select_related('client')
        self.fields['montant'].required = False
        self.fields['montant'].help_text = 'Laisser vide pour reprendre le total de la commande.'

    def clean(self):
        data = super().clean()
        if data.get('commande') and not data.get('montant'):
            data['montant'] = data['commande'].total
        return data


class PaiementForm(BaseStyledForm):
    class Meta:
        model = Paiement
        fields = ['facture', 'montant', 'date', 'mode', 'reference']

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['facture'].queryset = self.fields['facture'].queryset.select_related('commande__client')
        self.fields['facture'].label_from_instance = lambda f: f'{f.numero} — {f.commande.client} ({f.montant})'


# --------------------------------------------------------------------------- Traitement des documents
from .docx_engine import DEFAUTS, POLICES  # noqa: E402
from .models import DocumentWord  # noqa: E402


class DocumentWordForm(BaseStyledForm):
    class Meta:
        model = DocumentWord
        fields = ['titre', 'client', 'commande', 'fichier_original']

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['fichier_original'].widget.attrs['accept'] = '.docx'
        self.fields['fichier_original'].help_text = 'Format Word .docx (les anciens fichiers .doc doivent être enregistrés en .docx dans Word).'
        self.fields['commande'].queryset = Commande.objects.select_related('client')

    def clean_fichier_original(self):
        f = self.cleaned_data['fichier_original']
        if f and not f.name.lower().endswith('.docx'):
            raise forms.ValidationError('Seuls les fichiers Word .docx sont acceptés.')
        if f and hasattr(f, 'size') and f.size > 50 * 1024 * 1024:
            raise forms.ValidationError('Fichier trop volumineux (50 Mo maximum).')
        return f


_POL = [(p, p) for p in POLICES]
_ALIGN = [('justify', 'Justifié'), ('left', 'À gauche'), ('center', 'Centré'), ('right', 'À droite')]


def _dec(label, mini, maxi, pas=0.5, aide=''):
    return forms.FloatField(label=label, min_value=mini, max_value=maxi, help_text=aide,
                            widget=forms.NumberInput(attrs={'step': pas}))


class FormatageForm(StyleMixin, forms.Form):
    """Toutes les options de mise en forme d'un mémoire / rapport."""
    GROUPES = [
        ('Guide thèse / mémoire', 'bi-mortarboard', ['sections_memoire', 'intercalaires', 'listes_auto', 'numeroter_legendes']),
        ('Mise en page', 'bi-file-earmark', ['format_papier', 'orientation', 'marge_haut', 'marge_bas', 'marge_gauche', 'marge_droite']),
        ('Corps du texte', 'bi-fonts', ['police', 'taille', 'interligne', 'alignement', 'retrait', 'espace_avant', 'espace_apres', 'couleur_texte']),
        ('Titres', 'bi-type-h1', ['detecter_titres', 'titre_police', 'h1_taille', 'h2_taille', 'h3_taille', 'titre_couleur', 'h1_alignement',
                                  'h2_alignement', 'titre_espace_avant', 'titre_espace_apres', 'titres_gras', 'h1_majuscules',
                                  'h2_italique', 'h3_italique', 'titres_souligne', 'saut_page_h1', 'numeroter_titres']),
        ('Table des matières', 'bi-list-ol', ['table_matieres', 'toc_titre', 'toc_niveaux', 'toc_position', 'toc_numeros']),
        ('Structure du mémoire', 'bi-journal-bookmark', ['page_garde', 'legendes', 'images_centrees', 'tableaux_taille']),
        ('Pagination, en-tête et pied de page', 'bi-123', ['pagination', 'format_pagination', 'entete', 'pied_candidat', 'pied_discipline',
                                                             'pied_promotion', 'pied_faculte', 'pied_universite', 'pied_annee', 'pied']),
        ('Nettoyage', 'bi-stars', ['nettoyer_lignes_vides', 'nettoyer_espaces']),
    ]

    format_papier = forms.ChoiceField(label='Format du papier', choices=[('A4', 'A4 (21 × 29,7 cm)'), ('A5', 'A5'), ('Letter', 'Lettre US')])
    orientation = forms.ChoiceField(label='Orientation', choices=[('portrait', 'Portrait'), ('paysage', 'Paysage')])
    marge_haut = _dec('Marge haut (cm)', 0.5, 6)
    marge_bas = _dec('Marge bas (cm)', 0.5, 6)
    marge_gauche = _dec('Marge gauche (cm)', 0.5, 6, aide='Prévoir 3 cm pour la reliure.')
    marge_droite = _dec('Marge droite (cm)', 0.5, 6)

    police = forms.ChoiceField(label='Police', choices=_POL)
    taille = forms.ChoiceField(label='Taille (pt)', choices=[(str(t), t) for t in (9, 10, 10.5, 11, 11.5, 12, 13, 14)])
    interligne = forms.ChoiceField(label='Interligne', choices=[('1.0', 'Simple (1,0)'), ('1.15', '1,15'), ('1.5', '1,5 ligne'), ('2.0', 'Double (2,0)')])
    alignement = forms.ChoiceField(label='Alignement', choices=_ALIGN)
    retrait = _dec('Retrait de 1re ligne (cm)', 0, 3, 0.25)
    espace_avant = forms.IntegerField(label='Espace avant paragraphe (pt)', min_value=0, max_value=48)
    espace_apres = forms.IntegerField(label='Espace après paragraphe (pt)', min_value=0, max_value=48)
    couleur_texte = forms.CharField(label='Couleur du texte', widget=forms.TextInput(attrs={'type': 'color'}))

    detecter_titres = forms.BooleanField(label='Détecter automatiquement les titres (Chapitre, 1., 1.1, Introduction...)', required=False)
    titre_police = forms.ChoiceField(label='Police des titres', choices=_POL)
    h1_taille = forms.IntegerField(label='Taille titre niveau 1', min_value=10, max_value=36)
    h2_taille = forms.IntegerField(label='Taille titre niveau 2', min_value=9, max_value=30)
    h3_taille = forms.IntegerField(label='Taille titre niveau 3', min_value=8, max_value=24)
    titre_couleur = forms.CharField(label='Couleur des titres', widget=forms.TextInput(attrs={'type': 'color'}))
    h1_alignement = forms.ChoiceField(label='Alignement titre 1', choices=_ALIGN[1:])
    h2_alignement = forms.ChoiceField(label='Alignement titres 2 et 3', choices=_ALIGN[1:])
    titre_espace_avant = forms.IntegerField(label='Espace avant titre (pt)', min_value=0, max_value=72)
    titre_espace_apres = forms.IntegerField(label='Espace après titre (pt)', min_value=0, max_value=72)
    titres_gras = forms.BooleanField(label='Titres en gras', required=False)
    h1_majuscules = forms.BooleanField(label='Titres de niveau 1 en MAJUSCULES', required=False)
    h2_italique = forms.BooleanField(label='Titres de niveau 2 en italique', required=False)
    h3_italique = forms.BooleanField(label='Titres de niveau 3 en italique', required=False)
    titres_souligne = forms.BooleanField(label='Titres soulignés', required=False)
    saut_page_h1 = forms.BooleanField(label='Chaque chapitre (titre 1) commence sur une nouvelle page', required=False)
    numeroter_titres = forms.BooleanField(label='Numéroter les titres (1., 1.1, 1.1.1)', required=False)

    page_garde = forms.BooleanField(label='La 1re page est une page de garde (ne pas la modifier, sans numéro)', required=False)
    table_matieres = forms.BooleanField(label='Ajouter une table des matières', required=False)
    toc_titre = forms.CharField(label='Titre de la table', required=False, max_length=80,
                                widget=forms.TextInput(attrs={'list': 'toc-titres'}))
    toc_niveaux = forms.ChoiceField(label='Niveaux de titres inclus', required=False, choices=[('1', 'Titres 1 seulement'), ('2', 'Titres 1 et 2'), ('3', 'Titres 1, 2 et 3')])
    toc_position = forms.ChoiceField(label='Emplacement', required=False, choices=[('apres_garde', 'Après la page de garde'), ('debut', 'Au tout début du document'),
                                                                 ('fin', 'À la fin du document')])
    toc_numeros = forms.BooleanField(label='Afficher les numéros de page (avec points de suite)', required=False)
    legendes = forms.BooleanField(label='Mettre en forme les légendes (Figure, Tableau, Source...)', required=False)
    images_centrees = forms.BooleanField(label='Centrer les images', required=False)
    tableaux_taille = forms.IntegerField(label='Taille du texte dans les tableaux (pt)', min_value=7, max_value=14)

    pagination = forms.ChoiceField(label='Numéro de page', choices=[('bas_centre', 'En bas, centré'), ('bas_droite', 'En bas, à droite'),
                                                                     ('haut_droite', 'En haut, à droite'), ('aucune', 'Aucun')])
    format_pagination = forms.ChoiceField(label='Format du numéro', choices=[('X', '1'), ('Page X', 'Page 1'), ('X / Y', '1 / 50'),
                                                                             ('Page X sur Y', 'Page 1 sur 50'), ('- X -', '- 1 -')])
    entete = forms.CharField(label='En-tête (thème de la thèse ou du mémoire)', required=False, max_length=300)
    pied_candidat = forms.CharField(label='Nom du candidat(e)', required=False, max_length=120)
    pied_discipline = forms.CharField(label='Discipline', required=False, max_length=120)
    pied_promotion = forms.CharField(label='Promotion', required=False, max_length=60)
    pied_faculte = forms.CharField(label='Faculté', required=False, max_length=120)
    pied_universite = forms.CharField(label='Université', required=False, max_length=120)
    pied_annee = forms.CharField(label='Année', required=False, max_length=20)
    pied = forms.CharField(label='Autre texte du pied de page', required=False, max_length=200)

    sections_memoire = forms.BooleanField(label='Numéroter en 3 sections : garde et sommaire sans numéro, listes en chiffres romains, '
                                                'puis chiffres arabes à partir de l\'introduction', required=False)
    intercalaires = forms.BooleanField(label='Ajouter une page intercalaire avant l\'introduction, chaque chapitre, la conclusion, '
                                             'les recommandations, les références et les annexes', required=False)
    listes_auto = forms.BooleanField(label='Générer la liste des figures et la liste des tableaux si elles manquent '
                                           '(numérote aussi les légendes)', required=False)
    numeroter_legendes = forms.BooleanField(label='Numéroter les légendes : tableaux en chiffres romains, figures en chiffres arabes', required=False)

    nettoyer_lignes_vides = forms.BooleanField(label='Supprimer les lignes vides en double', required=False)
    nettoyer_espaces = forms.BooleanField(label='Supprimer les espaces en double', required=False)

    def __init__(self, *args, **kwargs):
        kwargs.setdefault('initial', {})
        kwargs['initial'] = {**DEFAUTS, **kwargs['initial']}
        if kwargs['initial'].get('toc_niveaux') is not None:
            kwargs['initial']['toc_niveaux'] = str(int(kwargs['initial']['toc_niveaux']))
        for k in ('interligne', 'taille'):
            v = kwargs['initial'].get(k)
            if v is not None:
                kwargs['initial'][k] = str(float(v)) if k == 'interligne' else (str(int(v)) if float(v).is_integer() else str(v))
        super().__init__(*args, **kwargs)
        self.appliquer_style()
        for nom in ('couleur_texte', 'titre_couleur'):
            self.fields[nom].widget.attrs['class'] = 'form-control form-control-color w-100'

    def groupes(self):
        return [(titre, icone, [self[n] for n in champs]) for titre, icone, champs in self.GROUPES]

    def parametres(self):
        d = dict(self.cleaned_data)
        d['taille'] = float(d['taille'])
        d['interligne'] = float(d['interligne'])
        d['toc_niveaux'] = int(d['toc_niveaux'] or DEFAUTS['toc_niveaux'])
        d['toc_position'] = d['toc_position'] or DEFAUTS['toc_position']
        d['toc_titre'] = d['toc_titre'].strip() or 'TABLE DES MATIÈRES'
        return d


# --------------------------------------------------------------------------- Utilisateurs
from django.contrib.auth.models import User  # noqa: E402

from .models import Profil  # noqa: E402
from .permissions import modules_assistant, modules_assistant_defaut  # noqa: E402


class UtilisateurForm(StyleMixin, forms.Form):
    prenom = forms.CharField(label='Prénom', max_length=150)
    nom = forms.CharField(label='Nom', max_length=150)
    email = forms.EmailField(label='Adresse e-mail (identifiant de connexion)')
    telephone = forms.CharField(label='Téléphone', max_length=30, required=False)
    role = forms.ChoiceField(label='Rôle', choices=Profil.ROLES,
                             help_text='Administrateur : accès à tout. Assistant(e) : pas d\'accès aux factures, aux paiements ni aux utilisateurs.')
    actif = forms.BooleanField(label='Compte actif (peut se connecter)', required=False, initial=True)
    modules = forms.MultipleChoiceField(label='Modules accessibles (assistant)', choices=[], required=False,
                                        widget=forms.CheckboxSelectMultiple)
    mot_de_passe = forms.CharField(label='Mot de passe', required=False, min_length=8,
                                   widget=forms.PasswordInput(render_value=False, attrs={'autocomplete': 'new-password'}))
    confirmation = forms.CharField(label='Confirmer le mot de passe', required=False,
                                   widget=forms.PasswordInput(render_value=False, attrs={'autocomplete': 'new-password'}))

    def __init__(self, *args, instance=None, utilisateur_courant=None, **kwargs):
        self.instance, self.courant = instance, utilisateur_courant
        if instance is not None and 'initial' not in kwargs:
            p = instance.profil
            kwargs['initial'] = {'prenom': instance.first_name, 'nom': instance.last_name, 'email': instance.email,
                                 'telephone': p.telephone, 'role': p.role, 'actif': instance.is_active,
                                 'modules': p.modules if p.role == 'assistant' else modules_assistant_defaut()}
        elif instance is None:
            kwargs.setdefault('initial', {'role': 'assistant', 'actif': True, 'modules': modules_assistant_defaut()})
        super().__init__(*args, **kwargs)
        self.fields['modules'].choices = modules_assistant()
        self.appliquer_style()
        self.fields['modules'].widget.attrs['class'] = 'form-check-input'
        if instance is None:
            self.fields['mot_de_passe'].required = self.fields['confirmation'].required = True
        else:
            self.fields['mot_de_passe'].help_text = 'Laisser vide pour garder le mot de passe actuel.'
        self.fields['mot_de_passe'].help_text = (self.fields['mot_de_passe'].help_text + ' 8 caractères minimum.').strip()

    def clean_email(self):
        email = self.cleaned_data['email'].strip().lower()
        qs = User.objects.filter(email__iexact=email) | User.objects.filter(username__iexact=email)
        if self.instance is not None:
            qs = qs.exclude(pk=self.instance.pk)
        if qs.exists():
            raise forms.ValidationError('Un compte utilise déjà cette adresse e-mail.')
        return email

    def clean(self):
        d = super().clean()
        if d.get('mot_de_passe') != d.get('confirmation'):
            self.add_error('confirmation', 'Les deux mots de passe ne sont pas identiques.')
        if self.instance is not None and self.instance == self.courant:
            if d.get('role') != 'admin':
                self.add_error('role', 'Vous ne pouvez pas retirer votre propre rôle d\'administrateur.')
            if not d.get('actif'):
                self.add_error('actif', 'Vous ne pouvez pas désactiver votre propre compte.')
        if d.get('role') == 'assistant' and not d.get('modules'):
            self.add_error('modules', 'Cochez au moins un module pour cet(te) assistant(e).')
        return d

    def save(self):
        d = self.cleaned_data
        u = self.instance or User()
        u.username = d['email']
        u.email = d['email']
        u.first_name, u.last_name = d['prenom'].strip(), d['nom'].strip()
        u.is_active = d['actif']
        u.is_staff = u.is_superuser = d['role'] == 'admin'
        if d.get('mot_de_passe'):
            u.set_password(d['mot_de_passe'])
        u.save()
        p, _ = Profil.objects.get_or_create(user=u)
        p.role = d['role']
        p.telephone = d.get('telephone', '')
        p.modules = list(d['modules']) if d['role'] == 'assistant' else []
        p.save()
        return u
