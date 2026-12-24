import json
from datetime import date, timedelta
from decimal import Decimal

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.db import transaction
from django.db.models import Count, DecimalField, ExpressionWrapper, F, ProtectedError, Q, Sum
from django.http import Http404, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.utils.http import url_has_allowed_host_and_scheme
from django.views.decorators.http import require_POST

from .crud import MODULES
from .forms import CommandeForm, LigneFormSet
from .permissions import modules_autorises
from .models import (Client, Commande, Depense, Facture, LigneCommande, Machine, Matiere,
                     Paiement, Produit)

MOIS = ['Jan', 'Fév', 'Mar', 'Avr', 'Mai', 'Juin', 'Juil', 'Août', 'Sep', 'Oct', 'Nov', 'Déc']
MONTANT_LIGNE = ExpressionWrapper(F('quantite') * F('prix_unitaire'), output_field=DecimalField(max_digits=14, decimal_places=2))


def _f(v):
    return float(v or 0)


def _par_mois(qs, champ_date, valeur):
    """Retourne une liste de 12 valeurs (une par mois) à partir d'un queryset filtré sur l'année."""
    res = [0.0] * 12
    for row in qs.values(f'{champ_date}__month').annotate(v=valeur):
        res[row[f'{champ_date}__month'] - 1] = _f(row['v'])
    return res


def _repartition(qs, champ, choices, valeur=None):
    labels_map = dict(choices)
    rows = qs.values(champ).annotate(v=valeur or Count('id')).order_by('-v')
    return {'labels': [labels_map.get(r[champ], r[champ]) for r in rows], 'data': [_f(r['v']) for r in rows]}


# --------------------------------------------------------------------------- Dashboard
@login_required
def dashboard(request):
    today = timezone.localdate()
    annees = sorted({d.year for d in Commande.objects.dates('date', 'year')} | {today.year}, reverse=True)
    try:
        annee = int(request.GET.get('annee', today.year))
    except ValueError:
        annee = today.year

    factures = Facture.objects.filter(date__year=annee)
    paiements = Paiement.objects.filter(date__year=annee)
    depenses = Depense.objects.filter(date__year=annee)
    commandes = Commande.objects.filter(date__year=annee)
    lignes = LigneCommande.objects.filter(commande__date__year=annee).exclude(commande__statut='annulee')

    ca = _f(factures.aggregate(s=Sum('montant'))['s'])
    encaisse = _f(paiements.aggregate(s=Sum('montant'))['s'])
    total_depenses = _f(depenses.aggregate(s=Sum('montant'))['s'])
    total_impaye = sum(_f(f.reste) for f in Facture.objects.exclude(statut='payee').prefetch_related('paiements'))
    nb_cmd = commandes.count()
    valeur_cmd = _f(lignes.aggregate(s=Sum(MONTANT_LIGNE))['s'])

    # Évolution N-1 pour comparaison
    ca_prec = _f(Facture.objects.filter(date__year=annee - 1).aggregate(s=Sum('montant'))['s'])

    ca_mois = _par_mois(factures, 'date', Sum('montant'))
    enc_mois = _par_mois(paiements, 'date', Sum('montant'))
    dep_mois = _par_mois(depenses, 'date', Sum('montant'))
    ca_mois_prec = _par_mois(Facture.objects.filter(date__year=annee - 1), 'date', Sum('montant'))
    cmd_mois = _par_mois(commandes, 'date', Count('id'))
    cmd_mois_prec = _par_mois(Commande.objects.filter(date__year=annee - 1), 'date', Count('id'))
    clients_mois = _par_mois(Client.objects.filter(date_creation__year=annee), 'date_creation', Count('id'))
    benef_mois = [round(e - d, 2) for e, d in zip(enc_mois, dep_mois)]
    ca_cumule, cumul = [], 0
    for v in ca_mois:
        cumul += v
        ca_cumule.append(round(cumul, 2))

    top_produits = (lignes.values('produit__nom').annotate(v=Sum(MONTANT_LIGNE), q=Sum('quantite')).order_by('-v')[:8])
    top_clients = (lignes.values('commande__client__nom').annotate(v=Sum(MONTANT_LIGNE)).order_by('-v')[:6])
    ca_categories = (lignes.values('produit__categorie__nom').annotate(v=Sum(MONTANT_LIGNE)).order_by('-v'))
    stock = list(Matiere.objects.order_by('nom')[:15])

    charts = {
        'mois': MOIS,
        'annee': annee,
        'ca_mois': ca_mois, 'enc_mois': enc_mois, 'dep_mois': dep_mois, 'ca_mois_prec': ca_mois_prec,
        'benef_mois': benef_mois, 'ca_cumule': ca_cumule,
        'cmd_mois': cmd_mois, 'cmd_mois_prec': cmd_mois_prec, 'clients_mois': clients_mois,
        'statuts': _repartition(commandes, 'statut', Commande.STATUTS),
        'depenses_cat': _repartition(depenses, 'categorie', Depense.CATEGORIES, Sum('montant')),
        'modes': _repartition(paiements, 'mode', Paiement.MODES, Sum('montant')),
        'types_clients': _repartition(Client.objects.all(), 'type_client', Client.TYPES),
        'machines': _repartition(Machine.objects.all(), 'statut', Machine.STATUTS),
        'top_produits': {'labels': [r['produit__nom'] for r in top_produits], 'data': [_f(r['v']) for r in top_produits]},
        'top_clients': {'labels': [r['commande__client__nom'] for r in top_clients], 'data': [_f(r['v']) for r in top_clients]},
        'categories': {'labels': [r['produit__categorie__nom'] or 'Sans catégorie' for r in ca_categories],
                       'data': [_f(r['v']) for r in ca_categories]},
        'stock': {'labels': [m.nom for m in stock], 'quantite': [_f(m.quantite) for m in stock],
                  'seuil': [_f(m.seuil_alerte) for m in stock]},
    }

    kpis = {
        'ca': ca, 'encaisse': encaisse, 'depenses': total_depenses, 'benefice': encaisse - total_depenses,
        'impaye': total_impaye, 'nb_cmd': nb_cmd, 'panier_moyen': valeur_cmd / nb_cmd if nb_cmd else 0,
        'cmd_en_cours': Commande.objects.filter(statut__in=['attente', 'maquette', 'production']).count(),
        'nb_clients': Client.objects.count(),
        'nouveaux_clients': Client.objects.filter(date_creation__year=annee).count(),
        'valeur_stock': sum(_f(m.valeur) for m in Matiere.objects.all()),
        'evol_ca': round((ca - ca_prec) * 100 / ca_prec, 1) if ca_prec else None,
        'taux_recouvrement': round(encaisse * 100 / ca) if ca else 0,
        'machines_ok': Machine.objects.filter(statut='active').count(),
        'machines_total': Machine.objects.count(),
    }

    # Chaque utilisateur ne reçoit que les données des modules auxquels il a accès
    acces = modules_autorises(request.user)
    masques = {
        'factures': (['ca_mois', 'enc_mois', 'dep_mois', 'ca_mois_prec', 'benef_mois', 'ca_cumule', 'modes'],
                     ['ca', 'encaisse', 'benefice', 'impaye', 'evol_ca', 'taux_recouvrement']),
        'depenses': (['depenses_cat'], ['depenses']),
        'commandes': (['statuts', 'cmd_mois', 'cmd_mois_prec', 'top_produits', 'top_clients', 'categories'], ['nb_cmd', 'panier_moyen', 'cmd_en_cours']),
        'clients': (['clients_mois', 'types_clients'], ['nb_clients', 'nouveaux_clients']),
        'machines': (['machines'], ['machines_ok', 'machines_total']),
        'matieres': (['stock'], ['valeur_stock']),
    }
    for cle, (cles_graph, cles_kpi) in masques.items():
        if cle not in acces:
            for k in cles_graph:
                charts.pop(k, None)
            for k in cles_kpi:
                kpis.pop(k, None)

    context = {
        'annee': annee, 'annees': annees, 'kpis': kpis, 'charts': charts,
        'dernieres_commandes': Commande.objects.select_related('client').prefetch_related('lignes')[:7],
        'retards': (Commande.objects.select_related('client').filter(date_livraison__lt=today)
                    .exclude(statut__in=['livree', 'annulee']).order_by('date_livraison')[:6]),
        'alertes_stock': Matiere.objects.filter(quantite__lte=F('seuil_alerte'))[:6],
        'impayees': (Facture.objects.select_related('commande__client').exclude(statut='payee')
                     .prefetch_related('paiements').order_by('date_echeance')[:6]) if 'factures' in acces else [],
        'top_produits': top_produits,
    }
    return render(request, 'gestion/dashboard.html', context)


# --------------------------------------------------------------------------- CRUD générique
def _module(cle):
    if cle not in MODULES:
        raise Http404
    return MODULES[cle]


@login_required
def liste(request, module):
    cfg = _module(module)
    model = cfg['model']
    qs = model.objects.all()
    if cfg.get('select'):
        qs = qs.select_related(*cfg['select'])
    if cfg.get('prefetch'):
        qs = qs.prefetch_related(*cfg['prefetch'])

    q = request.GET.get('q', '').strip()
    if q:
        cond = Q()
        for champ in cfg['recherche']:
            cond |= Q(**{f'{champ}__icontains': q})
        qs = qs.filter(cond)

    filtre_choix, filtre_val, filtre_label = None, request.GET.get('filtre', ''), ''
    if cfg.get('filtre'):
        field = model._meta.get_field(cfg['filtre'])
        filtre_label = field.verbose_name
        if field.choices:
            filtre_choix = [(str(k), v) for k, v in field.choices]
        else:
            filtre_choix = [(str(o.pk), str(o)) for o in field.related_model.objects.all()]
        if filtre_val and filtre_val in dict(filtre_choix):
            qs = qs.filter(**{cfg['filtre']: filtre_val})

    page = Paginator(qs, 15).get_page(request.GET.get('page'))
    return render(request, 'gestion/liste.html', {
        'cfg': cfg, 'module': module, 'page': page, 'q': q, 'total': qs.count(),
        'filtre_choix': filtre_choix, 'filtre_val': filtre_val, 'filtre_label': filtre_label,
        'url_ajout': reverse(cfg['url_ajout']) if cfg.get('url_ajout') else reverse('ajouter', args=[module]),
    })


def _est_modale(request):
    return request.headers.get('X-Requested-With') == 'XMLHttpRequest'


def _next(request):
    """URL de retour sûre (même site uniquement)."""
    url = request.POST.get('next') or request.GET.get('next')
    if url and url_has_allowed_host_and_scheme(url, allowed_hosts={request.get_host()}, require_https=request.is_secure()):
        return url
    return None


def _succes(request, url_defaut, url_modale=None):
    """Après un enregistrement : JSON pour la modale (rechargement ou redirection), redirection sinon."""
    if _est_modale(request):
        return JsonResponse({'ok': True, 'redirect': url_modale})
    return redirect(url_defaut)


@login_required
def formulaire(request, module, pk=None):
    cfg = _module(module)
    if module == 'commandes':
        url = reverse('commande_modifier', args=[pk]) if pk else reverse('commande_ajouter')
        return redirect(f'{url}?{request.GET.urlencode()}' if request.GET else url)
    instance = get_object_or_404(cfg['model'], pk=pk) if pk else None
    initial = {k: v for k, v in request.GET.items() if k in [f.name for f in cfg['model']._meta.fields]}
    form = cfg['form'](request.POST or None, request.FILES or None, instance=instance, initial=initial)
    if request.method == 'POST' and form.is_valid():
        obj = form.save()
        messages.success(request, f'{cfg["singulier"].capitalize()} « {obj} » enregistré(e) avec succès.')
        if cfg.get('apres_creation') and not pk:
            url = reverse(cfg['apres_creation'], args=[obj.pk])
            return _succes(request, url, url)
        retour = _next(request)
        return _succes(request, retour or reverse('liste', args=[module]), retour)
    contexte = {'cfg': cfg, 'module': module, 'form': form, 'objet': instance}
    if _est_modale(request):
        return render(request, 'gestion/_form_modal.html', {**contexte, 'action': request.get_full_path()},
                      status=400 if request.method == 'POST' else 200)
    return render(request, 'gestion/formulaire.html', contexte)


@login_required
def supprimer(request, module, pk):
    cfg = _module(module)
    obj = get_object_or_404(cfg['model'], pk=pk)
    if request.method == 'POST':
        try:
            obj.delete()
            messages.success(request, f'« {obj} » a été supprimé(e).')
        except ProtectedError:
            messages.error(request, f'Impossible de supprimer « {obj} » : il est utilisé par d\'autres enregistrements.')
        return redirect(_next(request) or reverse('liste', args=[module]))
    return render(request, 'gestion/supprimer.html', {'cfg': cfg, 'module': module, 'objet': obj})


# --------------------------------------------------------------------------- Commandes
@login_required
def commande_form(request, pk=None):
    commande = get_object_or_404(Commande, pk=pk) if pk else Commande()
    initial = {'client': request.GET.get('client')} if request.GET.get('client') else None
    form = CommandeForm(request.POST or None, instance=commande, initial=initial)
    formset = LigneFormSet(request.POST or None, instance=commande, prefix='lignes')
    if request.method == 'POST' and form.is_valid() and formset.is_valid():
        with transaction.atomic():
            commande = form.save()
            formset.instance = commande
            formset.save()
        messages.success(request, f'Commande {commande.numero} enregistrée.')
        url = reverse('commande_detail', args=[commande.pk])
        return _succes(request, url, _next(request) or (None if pk else url))
    prix = {p.pk: float(p.prix_unitaire) for p in Produit.objects.all()}
    contexte = {
        'form': form, 'formset': formset, 'commande': commande if pk else None, 'prix_json': json.dumps(prix),
        'cfg': MODULES['commandes'], 'module': 'commandes',
    }
    if _est_modale(request):
        return render(request, 'gestion/_commande_modal.html', {**contexte, 'action': request.get_full_path()},
                      status=400 if request.method == 'POST' else 200)
    return render(request, 'gestion/commande_form.html', contexte)


@login_required
def commande_detail(request, pk):
    commande = get_object_or_404(Commande.objects.select_related('client', 'responsable', 'machine'), pk=pk)
    return render(request, 'gestion/commande_detail.html', {
        'commande': commande, 'lignes': commande.lignes.select_related('produit'),
        'statuts': Commande.STATUTS, 'facture': getattr(commande, 'facture', None), 'cfg': MODULES['commandes'], 'module': 'commandes',
    })


@login_required
@require_POST
def commande_statut(request, pk):
    commande = get_object_or_404(Commande, pk=pk)
    statut = request.POST.get('statut')
    if statut in dict(Commande.STATUTS):
        commande.statut = statut
        commande.save(update_fields=['statut'])
        messages.success(request, f'{commande.numero} : statut changé en « {commande.get_statut_display()} ».')
    return redirect(request.POST.get('next') or commande.get_absolute_url())


@login_required
@require_POST
def commande_facturer(request, pk):
    commande = get_object_or_404(Commande, pk=pk)
    if hasattr(commande, 'facture'):
        return redirect('facture_detail', pk=commande.facture.pk)
    facture = Facture.objects.create(commande=commande, montant=commande.total,
                                     date_echeance=timezone.localdate() + timedelta(days=30))
    messages.success(request, f'Facture {facture.numero} générée.')
    return redirect('facture_detail', pk=facture.pk)


# --------------------------------------------------------------------------- Factures
@login_required
def facture_detail(request, pk):
    facture = get_object_or_404(Facture.objects.select_related('commande__client'), pk=pk)
    return render(request, 'gestion/facture_detail.html', {
        'facture': facture, 'commande': facture.commande,
        'lignes': facture.commande.lignes.select_related('produit'), 'paiements': facture.paiements.all(),
        'cfg': MODULES['factures'], 'module': 'factures',
    })


# --------------------------------------------------------------------------- Traitement des documents
import os  # noqa: E402
import re as _re  # noqa: E402
import shutil  # noqa: E402

from django.conf import settings  # noqa: E402
from django.http import FileResponse, JsonResponse  # noqa: E402
from django.utils.text import slugify  # noqa: E402

from .docx_engine import DEFAUTS, appliquer, rendre_apercu, texte_pied  # noqa: E402
from .forms import FormatageForm  # noqa: E402
from .models import DocumentWord, VersionDocument  # noqa: E402

GUIDE = {**DEFAUTS, 'toc_titre': 'SOMMAIRE', 'sections_memoire': True, 'intercalaires': True, 'listes_auto': True, 'numeroter_legendes': True}
PRESETS = {
    'guide_memoire': {'label': 'Guide – Mémoire (Times 12, interligne 1,5, 3 sections, intercalaires)', 'params': GUIDE},
    'guide_these': {'label': 'Guide – Thèse (Times 14, interligne 1,5, 3 sections, intercalaires)', 'params': {
        **GUIDE, 'taille': 14, 'h1_taille': 18, 'h2_taille': 16, 'h3_taille': 14, 'tableaux_taille': 12}},
    'memoire_classique': {'label': 'Mémoire universitaire classique (Times 12, interligne 1,5)', 'params': DEFAUTS},
    'memoire_moderne': {'label': 'Mémoire moderne (Arial 12, titres bleus numérotés)', 'params': {
        **DEFAUTS, 'police': 'Arial', 'titre_police': 'Arial', 'titre_couleur': '#1f4e79', 'h1_alignement': 'left',
        'numeroter_titres': True, 'format_pagination': 'Page X sur Y', 'pagination': 'bas_droite'}},
    'rapport_stage': {'label': 'Rapport de stage (Calibri 11, interligne 1,15)', 'params': {
        **DEFAUTS, 'police': 'Calibri', 'titre_police': 'Calibri', 'taille': 11, 'interligne': 1.15, 'marge_gauche': 2.5,
        'toc_titre': 'SOMMAIRE', 'toc_niveaux': 2,
        'h1_taille': 18, 'h2_taille': 14, 'h3_taille': 12, 'h1_alignement': 'left', 'h1_majuscules': False,
        'titre_couleur': '#0369a1', 'retrait': 0, 'espace_apres': 8}},
    'these': {'label': 'Thèse (Garamond 12, double interligne)', 'params': {
        **DEFAUTS, 'police': 'Garamond', 'titre_police': 'Garamond', 'interligne': 2.0, 'marge_gauche': 3.5, 'h1_taille': 18,
        'toc_position': 'fin'}},
}


def _chemin_media(*parts):
    return os.path.join(settings.MEDIA_ROOT, *parts)


@login_required
def document_atelier(request, pk):
    doc = get_object_or_404(DocumentWord.objects.select_related('client', 'commande'), pk=pk)
    versions = list(doc.versions.select_related('auteur'))
    initial, version_chargee = dict(doc.parametres or {}), None
    if request.GET.get('version'):
        version_chargee = get_object_or_404(VersionDocument, pk=request.GET['version'], document=doc)
        initial = dict(version_chargee.parametres)
    derniere = versions[0] if versions else None
    non_valide = bool(doc.brouillon) and (derniere is None or derniere.parametres != doc.parametres)
    return render(request, 'gestion/document_atelier.html', {
        'doc': doc, 'form': FormatageForm(initial=initial), 'versions': versions, 'version_chargee': version_chargee,
        'non_valide': non_valide, 'presets': PRESETS, 'presets_json': json.dumps({k: v['params'] for k, v in PRESETS.items()}),
        'module': 'documents', 'cfg': MODULES['documents'],
    })


@login_required
@require_POST
def document_appliquer(request, pk):
    doc = get_object_or_404(DocumentWord, pk=pk)
    form = FormatageForm(request.POST)
    if not form.is_valid():
        erreurs = {form.fields[k].label: ' '.join(v) for k, v in form.errors.items() if k in form.fields}
        return JsonResponse({'ok': False, 'erreurs': erreurs}, status=400)
    params = form.parametres()
    relatif = f'documents/brouillons/document_{doc.pk}.docx'
    try:
        info = appliquer(doc.fichier_original.path, _chemin_media(relatif), params)
    except Exception as exc:  # document corrompu ou non pris en charge
        return JsonResponse({'ok': False, 'erreurs': {'Document': f'Impossible de traiter ce fichier Word ({exc}).'}}, status=400)
    doc.brouillon.name = relatif
    doc.parametres = params
    doc.statut = 'en_cours'
    doc.save()
    return JsonResponse({'ok': True, 'introduction': info['introduction_trouvee'], 'page_garde': info['page_garde_detectee'], 'toc_existante': info['toc_existante']})


@login_required
@require_POST
def document_valider(request, pk):
    doc = get_object_or_404(DocumentWord, pk=pk)
    if not doc.brouillon:
        messages.error(request, 'Appliquez d\'abord une mise en forme avant de valider.')
        return redirect('document_atelier', pk=pk)
    with transaction.atomic():
        numero = (doc.versions.order_by('-numero').values_list('numero', flat=True).first() or 0) + 1
        relatif = f'documents/versions/document_{doc.pk}_v{numero}.docx'
        os.makedirs(os.path.dirname(_chemin_media(relatif)), exist_ok=True)
        shutil.copyfile(doc.brouillon.path, _chemin_media(relatif))
        VersionDocument.objects.create(document=doc, numero=numero, fichier=relatif, parametres=doc.parametres,
                                       commentaire=request.POST.get('commentaire', '')[:255], auteur=request.user)
        doc.statut = 'valide'
        doc.save(update_fields=['statut', 'date_modification'])
    messages.success(request, f'Version {numero} du document « {doc} » enregistrée.')
    return redirect('document_atelier', pk=pk)


def _source(doc, source):
    """Retourne (chemin, paramètres, libellé, sous-dossier images) pour la source demandée."""
    if source.startswith('v') and source[1:].isdigit():
        v = get_object_or_404(VersionDocument, document=doc, numero=int(source[1:]))
        return v.fichier.path, v.parametres, f'Version {v.numero}', source
    if source == 'brouillon' and doc.brouillon:
        return doc.brouillon.path, doc.parametres, 'Aperçu de la mise en forme', 'brouillon'
    return doc.fichier_original.path, None, 'Document original', 'original'


@login_required
def document_apercu(request, pk):
    doc = get_object_or_404(DocumentWord, pk=pk)
    chemin, params, libelle, sous = _source(doc, request.GET.get('source', 'brouillon'))
    dossier = _chemin_media('documents', 'apercus', str(doc.pk), sous)
    shutil.rmtree(dossier, ignore_errors=True)
    try:
        apercu = rendre_apercu(chemin, params, dossier, f'{settings.MEDIA_URL}documents/apercus/{doc.pk}/{sous}/')
        erreur = None
    except Exception as exc:
        apercu, erreur = None, str(exc)
    simulation = None
    if params:
        simulation = {k: params.get(k, DEFAUTS[k]) for k in ('entete', 'pagination', 'format_pagination', 'page_garde')}
        simulation['pied'] = texte_pied(params)
        simulation['sections'] = apercu['sections'] if apercu else None
    return render(request, 'gestion/document_apercu.html', {
        'doc': doc, 'apercu': apercu, 'erreur': erreur, 'libelle': libelle, 'simulation': simulation,
    })


@login_required
def document_telecharger(request, pk, source):
    doc = get_object_or_404(DocumentWord, pk=pk)
    chemin, _, _, _ = _source(doc, source)
    suffixe = {'original': 'original', 'brouillon': 'apercu'}.get(source, source)
    nom = f'{slugify(doc.titre) or "document"}_{suffixe}.docx'
    return FileResponse(open(chemin, 'rb'), as_attachment=True, filename=nom)


# --------------------------------------------------------------------------- Utilisateurs (administrateur uniquement)
from django.contrib.auth.models import User  # noqa: E402

from .forms import UtilisateurForm  # noqa: E402
from .models import Profil  # noqa: E402
from .permissions import modules_assistant, profil as _profil  # noqa: E402


@login_required
def utilisateurs(request):
    q = request.GET.get('q', '').strip()
    qs = User.objects.select_related('profil').order_by('-is_active', 'first_name', 'last_name')
    if q:
        qs = qs.filter(Q(first_name__icontains=q) | Q(last_name__icontains=q) | Q(email__icontains=q))
    role = request.GET.get('role', '')
    if role in dict(Profil.ROLES):
        qs = qs.filter(profil__role=role)
    for u in qs:
        _profil(u)
    noms = dict(modules_assistant())
    return render(request, 'gestion/utilisateurs.html', {
        'utilisateurs': qs, 'q': q, 'role': role, 'roles': Profil.ROLES, 'noms_modules': noms, 'module': 'utilisateurs',
        'nb_admins': Profil.objects.filter(role='admin').count(), 'nb_assistants': Profil.objects.filter(role='assistant').count(),
    })


@login_required
def utilisateur_form(request, pk=None):
    instance = get_object_or_404(User, pk=pk) if pk else None
    if instance:
        _profil(instance)
    form = UtilisateurForm(request.POST or None, instance=instance, utilisateur_courant=request.user)
    if request.method == 'POST' and form.is_valid():
        u = form.save()
        messages.success(request, f'Compte de {u.get_full_name() or u.email} {"modifié" if pk else "créé"} avec succès.')
        return _succes(request, reverse('utilisateurs'))
    ctx = {'form': form, 'objet': instance, 'action': request.get_full_path(), 'module': 'utilisateurs'}
    if _est_modale(request):
        return render(request, 'gestion/_utilisateur_modal.html', ctx, status=400 if request.method == 'POST' else 200)
    return render(request, 'gestion/utilisateur_page.html', ctx)


@login_required
@require_POST
def utilisateur_supprimer(request, pk):
    u = get_object_or_404(User, pk=pk)
    if u == request.user:
        messages.error(request, 'Vous ne pouvez pas supprimer votre propre compte.')
    else:
        nom = u.get_full_name() or u.email
        u.delete()
        messages.success(request, f'Le compte de {nom} a été supprimé.')
    return redirect('utilisateurs')


@login_required
@require_POST
def utilisateur_activer(request, pk):
    u = get_object_or_404(User, pk=pk)
    if u == request.user:
        messages.error(request, 'Vous ne pouvez pas désactiver votre propre compte.')
    else:
        u.is_active = not u.is_active
        u.save(update_fields=['is_active'])
        messages.success(request, f'Compte de {u.get_full_name() or u.email} {"activé" if u.is_active else "désactivé"}.')
    return redirect('utilisateurs')
