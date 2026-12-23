from django.urls import path

from . import views

urlpatterns = [
    path('', views.dashboard, name='dashboard'),
    path('commandes/nouvelle/', views.commande_form, name='commande_ajouter'),
    path('commandes/<int:pk>/', views.commande_detail, name='commande_detail'),
    path('commandes/<int:pk>/modifier/', views.commande_form, name='commande_modifier'),
    path('commandes/<int:pk>/statut/', views.commande_statut, name='commande_statut'),
    path('commandes/<int:pk>/facturer/', views.commande_facturer, name='commande_facturer'),
    path('factures/<int:pk>/', views.facture_detail, name='facture_detail'),
    path('documents/<int:pk>/', views.document_atelier, name='document_atelier'),
    path('documents/<int:pk>/appliquer/', views.document_appliquer, name='document_appliquer'),
    path('documents/<int:pk>/valider/', views.document_valider, name='document_valider'),
    path('documents/<int:pk>/apercu/', views.document_apercu, name='document_apercu'),
    path('documents/<int:pk>/telecharger/<str:source>/', views.document_telecharger, name='document_telecharger'),
    path('utilisateurs/', views.utilisateurs, name='utilisateurs'),
    path('utilisateurs/ajouter/', views.utilisateur_form, name='utilisateur_ajouter'),
    path('utilisateurs/<int:pk>/modifier/', views.utilisateur_form, name='utilisateur_modifier'),
    path('utilisateurs/<int:pk>/supprimer/', views.utilisateur_supprimer, name='utilisateur_supprimer'),
    path('utilisateurs/<int:pk>/activer/', views.utilisateur_activer, name='utilisateur_activer'),
    path('<slug:module>/', views.liste, name='liste'),
    path('<slug:module>/ajouter/', views.formulaire, name='ajouter'),
    path('<slug:module>/<int:pk>/modifier/', views.formulaire, name='modifier'),
    path('<slug:module>/<int:pk>/supprimer/', views.supprimer, name='supprimer'),
]
