"""Rôles et droits d'accès.

- Administrateur : accès à tout, y compris la gestion des utilisateurs.
- Assistant(e)   : accès aux modules cochés par l'administrateur, jamais aux factures, aux paiements
                   ni à la gestion des utilisateurs.
"""
INTERDITS_ASSISTANT = {'factures', 'paiements', 'utilisateurs'}


def _modules():
    from .crud import MODULES  # import différé (évite un import circulaire avec forms)
    return MODULES


def modules_assistant():
    """[(clé, titre)] des modules qu'un(e) assistant(e) peut recevoir."""
    return [(cle, cfg['titre']) for cle, cfg in _modules().items() if cle not in INTERDITS_ASSISTANT]


def modules_assistant_defaut():
    return [cle for cle, _ in modules_assistant()]


def profil(user):
    from .models import Profil
    if not user.is_authenticated:
        return None
    try:
        return user.profil
    except Profil.DoesNotExist:
        p = Profil.objects.create(user=user, role='admin' if user.is_superuser else 'assistant',
                                  modules=[] if user.is_superuser else modules_assistant_defaut())
        user.profil = p
        return p


def est_admin(user):
    p = profil(user)
    return bool(p and p.role == 'admin')


def modules_autorises(user):
    if not user.is_authenticated:
        return set()
    if est_admin(user):
        return set(_modules()) | {'utilisateurs'}
    return set(profil(user).modules or []) - INTERDITS_ASSISTANT


def peut(user, cle):
    return cle in modules_autorises(user)
