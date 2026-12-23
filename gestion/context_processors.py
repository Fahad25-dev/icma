from django.conf import settings
from django.db.models import F
from django.urls import reverse
from django.utils import timezone

from .crud import MENU, MODULES
from .models import Commande, Matiere
from .permissions import est_admin, modules_autorises


def global_context(request):
    if not request.user.is_authenticated:
        return {'DEVISE': settings.DEVISE, 'NOM_ENTREPRISE': settings.NOM_ENTREPRISE}
    acces = modules_autorises(request.user)
    menu = []
    for section, cles in MENU:
        items = [{'cle': cle, 'titre': MODULES[cle]['titre'], 'icone': MODULES[cle]['icone'], 'url': reverse('liste', args=[cle])}
                 for cle in cles if cle in acces]
        if items:
            menu.append((section, items))
    alertes_stock = Matiere.objects.filter(quantite__lte=F('seuil_alerte')).count() if 'matieres' in acces else 0
    retards = (Commande.objects.filter(date_livraison__lt=timezone.localdate())
               .exclude(statut__in=['livree', 'annulee']).count()) if 'commandes' in acces else 0
    return {
        'DEVISE': settings.DEVISE,
        'NOM_ENTREPRISE': settings.NOM_ENTREPRISE,
        'MENU': menu,
        'nb_alertes_stock': alertes_stock,
        'nb_retards': retards,
        'nb_notifications': alertes_stock + retards,
        'ACCES': {cle: True for cle in acces},
        'EST_ADMIN': est_admin(request.user),
    }
