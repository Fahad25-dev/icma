from django.http import JsonResponse
from django.shortcuts import render

from .permissions import est_admin, peut

# Pages qui ne passent pas par le CRUD générique → module concerné
PAGES = {
    'commande_ajouter': 'commandes', 'commande_modifier': 'commandes', 'commande_detail': 'commandes',
    'commande_statut': 'commandes', 'commande_facturer': 'factures', 'facture_detail': 'factures',
    'document_atelier': 'documents', 'document_appliquer': 'documents', 'document_valider': 'documents',
    'document_apercu': 'documents', 'document_telecharger': 'documents',
    'utilisateurs': 'utilisateurs', 'utilisateur_ajouter': 'utilisateurs', 'utilisateur_modifier': 'utilisateurs',
    'utilisateur_supprimer': 'utilisateurs', 'utilisateur_activer': 'utilisateurs',
}


class AccesMiddleware:
    """Refuse l'accès aux pages des modules que l'utilisateur n'a pas le droit de voir."""

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        return self.get_response(request)

    def process_view(self, request, view_func, args, kwargs):
        user = request.user
        if not user.is_authenticated:
            return None
        if request.path.startswith('/admin/'):
            return None if est_admin(user) else self.refus(request)
        match = request.resolver_match
        nom = match.url_name if match else None
        cle = kwargs.get('module') if nom in ('liste', 'ajouter', 'modifier', 'supprimer') else PAGES.get(nom)
        if cle and not peut(user, cle):
            return self.refus(request)
        return None

    @staticmethod
    def refus(request):
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
            return JsonResponse({'ok': False, 'erreur': 'Accès refusé'}, status=403)
        return render(request, 'gestion/acces_refuse.html', status=403)
