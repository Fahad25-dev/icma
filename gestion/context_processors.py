from django.conf import settings
from django.db.models import F
from django.urls import reverse
from django.utils import timezone

from .crud import MENU, MODULES
from .models import Commande, Matiere


def global_context(request):
    if not request.user.is_authenticated:
        return {'DEVISE': settings.DEVISE, 'NOM_ENTREPRISE': settings.NOM_ENTREPRISE}
    menu = []
    for section, cles in MENU:
        items = []
        for cle in cles:
            if cle == 'production':
                items.append({'cle': cle, 'titre': 'Suivi production', 'icone': 'bi-kanban', 'url': reverse('production')})
            else:
                m = MODULES[cle]
                items.append({'cle': cle, 'titre': m['titre'], 'icone': m['icone'], 'url': reverse('liste', args=[cle])})
        menu.append((section, items))
    alertes_stock = Matiere.objects.filter(quantite__lte=F('seuil_alerte')).count()
    retards = (Commande.objects.filter(date_livraison__lt=timezone.localdate())
               .exclude(statut__in=['livree', 'annulee']).count())
    return {
        'DEVISE': settings.DEVISE,
        'NOM_ENTREPRISE': settings.NOM_ENTREPRISE,
        'MENU': menu,
        'nb_alertes_stock': alertes_stock,
        'nb_retards': retards,
        'nb_notifications': alertes_stock + retards,
    }
