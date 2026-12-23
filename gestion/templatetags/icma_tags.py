from datetime import date
from decimal import Decimal

from django import template
from django.conf import settings
from django.contrib.humanize.templatetags.humanize import intcomma
from django.utils.html import format_html

register = template.Library()

COULEURS = {
    # statuts commandes / factures / devis / machines
    'En attente': 'secondary', 'Maquette / BAT': 'info', 'En production': 'primary', 'Terminée': 'teal',
    'Livrée': 'success', 'Annulée': 'danger', 'Impayée': 'danger', 'Partiellement payée': 'warning', 'Payée': 'success',
    'Brouillon': 'secondary', 'Envoyé': 'info', 'Accepté': 'success', 'Refusé': 'danger', 'Expiré': 'dark',
    'En service': 'success', 'En maintenance': 'warning', 'En panne': 'danger', "À l'arrêt": 'secondary',
    'Importé': 'secondary', 'En cours de mise en forme': 'warning', 'Version validée': 'success',
    'Urgente': 'danger', 'Normale': 'light', 'Entrée': 'success', 'Sortie': 'warning',
}


@register.filter
def money(v):
    try:
        v = round(float(v or 0), 2)
    except (TypeError, ValueError):
        return v
    txt = intcomma(f'{v:.2f}').replace(',', ' ').replace('.', ',')
    return f'{txt} {settings.DEVISE}'


@register.filter
def nombre(v):
    try:
        return intcomma(int(round(float(v or 0)))).replace(',', ' ')
    except (TypeError, ValueError):
        return v


@register.filter
def badge(v):
    return format_html('<span class="badge badge-{}">{}</span>', COULEURS.get(str(v), 'sky'), v)


@register.simple_tag
def cellule(obj, attr, fmt):
    val = obj
    for part in attr.split('.'):
        val = getattr(val, part, None)
        if callable(val):
            val = val()
        if val is None:
            break
    if val in (None, ''):
        return format_html('<span class="text-muted">—</span>')
    if fmt == 'money':
        return money(val)
    if fmt == 'date' and isinstance(val, date):
        return val.strftime('%d/%m/%Y')
    if fmt == 'badge':
        return badge(val)
    if fmt == 'bool':
        return format_html('<i class="bi {}"></i>', 'bi-check-circle-fill text-success' if val else 'bi-x-circle text-muted')
    if fmt == 'qte':
        alerte = getattr(obj, 'en_alerte', False)
        return format_html('<span class="{}">{}</span>', 'text-danger fw-bold' if alerte else 'fw-semibold',
                           f'{val:g}' if isinstance(val, (int, float, Decimal)) else val)
    if isinstance(val, Decimal):
        return f'{val:g}'
    return val


@register.simple_tag(takes_context=True)
def url_param(context, **kwargs):
    params = context['request'].GET.copy()
    for k, v in kwargs.items():
        params[k] = v
    return params.urlencode()


@register.filter
def split(texte):
    return texte.split()


@register.filter
def champ(form, nom):
    return form[nom]


@register.filter
def get(dico, cle):
    return dico.get(cle) if hasattr(dico, 'get') else None
