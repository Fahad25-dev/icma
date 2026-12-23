from django.contrib.auth import get_user_model
from django.contrib.auth.backends import ModelBackend


class EmailBackend(ModelBackend):
    """Connexion avec l'adresse e-mail (insensible à la casse) au lieu du nom d'utilisateur."""

    def authenticate(self, request, username=None, password=None, email=None, **kwargs):
        identifiant = (email or username or '').strip()
        if not identifiant or password is None:
            return None
        User = get_user_model()
        user = User.objects.filter(email__iexact=identifiant).order_by('id').first()
        if user is None:
            User().set_password(password)  # temps de réponse constant
            return None
        if user.check_password(password) and self.user_can_authenticate(user):
            return user
        return None
