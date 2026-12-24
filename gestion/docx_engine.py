"""Moteur de mise en forme de documents Word (mémoires de soutenance, rapports...).

- appliquer(source, destination, params) : applique les réglages choisis au document d'origine
  et enregistre le résultat (le document d'origine n'est jamais modifié).
- rendre_apercu(chemin, params, dossier_images, url_images) : produit un aperçu HTML page par page.
"""
import copy
import html
import os
import re
import unicodedata

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

POLICES = ['Times New Roman', 'Arial', 'Calibri', 'Cambria', 'Garamond', 'Georgia', 'Book Antiqua',
           'Palatino Linotype', 'Century Gothic', 'Verdana', 'Tahoma', 'Helvetica', 'Segoe UI']
FORMATS = {'A4': (21.0, 29.7), 'A5': (14.8, 21.0), 'Letter': (21.59, 27.94)}
ALIGN = {'justify': WD_ALIGN_PARAGRAPH.JUSTIFY, 'left': WD_ALIGN_PARAGRAPH.LEFT,
         'center': WD_ALIGN_PARAGRAPH.CENTER, 'right': WD_ALIGN_PARAGRAPH.RIGHT}
ALIGN_CSS = {WD_ALIGN_PARAGRAPH.JUSTIFY: 'justify', WD_ALIGN_PARAGRAPH.CENTER: 'center',
             WD_ALIGN_PARAGRAPH.RIGHT: 'right', WD_ALIGN_PARAGRAPH.LEFT: 'left'}

DEFAUTS = {
    # Mise en page
    'format_papier': 'A4', 'orientation': 'portrait',
    'marge_haut': 2.5, 'marge_bas': 2.5, 'marge_gauche': 3.0, 'marge_droite': 2.5,
    # Corps du texte
    'police': 'Times New Roman', 'taille': 12, 'interligne': 1.5, 'alignement': 'justify',
    'retrait': 1.25, 'espace_avant': 0, 'espace_apres': 6, 'couleur_texte': '#000000',
    # Titres
    'titre_police': 'Times New Roman', 'h1_taille': 16, 'h2_taille': 14, 'h3_taille': 12,
    'titre_couleur': '#000000', 'h1_alignement': 'center', 'h2_alignement': 'left',
    'titres_gras': True, 'h1_majuscules': True, 'h2_italique': False, 'h3_italique': True, 'titres_souligne': False,
    'titre_espace_avant': 18, 'titre_espace_apres': 12,
    'saut_page_h1': True, 'numeroter_titres': False, 'detecter_titres': True,
    # Structure du mémoire
    'table_matieres': True, 'toc_titre': 'TABLE DES MATIÈRES', 'toc_niveaux': 3, 'toc_position': 'apres_garde', 'toc_numeros': True,
    'page_garde': True, 'legendes': True, 'images_centrees': True, 'tableaux_taille': 10,
    # Pagination, en-tête, pied de page
    'pagination': 'bas_centre', 'format_pagination': 'X', 'entete': '', 'pied': '',
    'pied_candidat': '', 'pied_discipline': '', 'pied_promotion': '', 'pied_faculte': '', 'pied_universite': '', 'pied_annee': '',
    # Guide de mise en forme (thèses et mémoires)
    'sections_memoire': False, 'intercalaires': False, 'listes_auto': False, 'numeroter_legendes': False,
    # Nettoyage
    'nettoyer_lignes_vides': True, 'nettoyer_espaces': True,
}

CHAMPS_PIED = ('pied_candidat', 'pied_discipline', 'pied_promotion', 'pied_faculte', 'pied_universite', 'pied_annee')

MOTS_H1 = ('introduction', 'conclusion', 'bibliographie', 'webographie', 'remerciement', 'dédicace', 'dedicace',
           'résumé', 'resume', 'abstract', 'annexe', 'liste des', 'glossaire', 'avant-propos',
           'références', 'references', 'sigles et abréviations', 'partie', 'recommandation', 'abréviation', 'abreviation')
TITRES_TOC = ('table des matières', 'table des matieres', 'sommaire')
NON_NUMEROTES = ('introduction', 'conclusion', 'bibliographie', 'webographie', 'remerciement', 'dédicace', 'dedicace',
                 'résumé', 'resume', 'abstract', 'sommaire', 'annexe', 'liste des', 'glossaire', 'avant-propos',
                 'table des matières', 'références', 'references', 'sigles', 'recommandation', 'abréviation', 'abreviation')
RE_NUMERO = re.compile(r'^\s*((chapitre|partie)\s+[\wIVX]+\s*[:.\-–]?\s*|[IVXLC]+\s*[.\-–)]\s+|(\d+\.)*\d+\.?\)?\s+|[A-H][.)]\s+)', re.I)
RE_LEGENDE = re.compile(r'^\s*(figure|fig\.|tableau|graphique|image|photo|source|carte|schéma)\s*[\dIVX:n°]', re.I)

RE_LIGNE_TOC = re.compile(r'(\t|\.{3,}|…)\s*[\dIVXLC]+\s*$', re.I)
RE_LEGENDE_NUM = re.compile(r'^\s*(figure|fig\.?|tableau)\s*(?:n\s*[°o]\s*)?((?:\d+(?:[.\-]\d+)*|[IVXLC]+)\b)?', re.I)
RE_RENVOI = re.compile(r'(\b(tableau|figure|fig\.)(\s+(?:n°\s*)?))(\d+(?:[.\-]\d+)*|[IVXLC]+)\b', re.I)
# Ces deux motifs s'appliquent à un texte sans accents, en minuscules
RE_LIMINAIRE = re.compile(r'^(liste des|sigles|abreviation|sommaire|table des|remerciement|dedicace|resume|abstract|avant-propos|glossaire|serment)')
RE_LISTES = re.compile(r'^(liste des|sigles|abreviation)')
RE_INTERCALAIRE = re.compile(r'^(introduction|chapitre|partie|generalites|materiels? et methodes?|resultats?|discussion|conclusion|'
                             r'recommandation|reference|bibliographie|annexe)')


def normaliser(params):
    p = dict(DEFAUTS)
    p.update({k: v for k, v in (params or {}).items() if k in DEFAUTS})
    return p


# --------------------------------------------------------------------------- utilitaires XML
def _iter_blocs(parent_elm, parent):
    for child in parent_elm.iterchildren():
        if child.tag == qn('w:p'):
            yield Paragraph(child, parent)
        elif child.tag == qn('w:tbl'):
            yield Table(child, parent)


def _runs(p):
    return [Run(r, p) for r in p._p.xpath('./w:r | ./w:hyperlink/w:r | ./w:smartTag/w:r | ./w:ins/w:r')]


def _a_image(p):
    return bool(p._p.xpath('.//w:drawing | .//w:pict'))


def _a_saut_page(p):
    return bool(p._p.xpath('.//w:br[@w:type="page"]')) or bool(p._p.xpath('./w:pPr/w:sectPr'))


def _instr_toc(elm):
    """Champ « table des matières » (les listes de figures/tableaux, TOC \\c, ne comptent pas)."""
    instrs = [''.join(t.text or '' for t in elm.xpath('.//w:instrText'))]
    instrs += [f.get(qn('w:instr')) or '' for f in elm.xpath('.//w:fldSimple')]
    return any('TOC' in i and '\\c' not in i for i in instrs)


def _a_champ_toc(p):
    return _instr_toc(p._p)


def _est_vide(p):
    return not p.text.strip() and not _a_image(p) and not _a_saut_page(p) and \
        not p._p.xpath('.//w:fldChar | .//w:fldSimple | .//w:object | .//w:txbxContent')


def _est_liste(p):
    if p._p.xpath('./w:pPr/w:numPr'):
        return True
    nom = (p.style.name or '').lower() if p.style is not None else ''
    return 'list' in nom or 'liste' in nom


def _niveau_style(p):
    if p.style is None:
        return 0
    m = re.match(r'(heading|titre)\s*(\d)', (p.style.name or '').lower())
    return int(m.group(2)) if m and int(m.group(2)) <= 3 else (4 if m else 0)


def _police_run(run, police):
    run.font.name = police
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rFonts.set(qn(a), police)
    for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        rFonts.attrib.pop(qn(a), None)


def _police_style(style, police):
    style.font.name = police
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is not None:
        for a in ('w:eastAsia', 'w:cs'):
            rFonts.set(qn(a), police)
        for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            rFonts.attrib.pop(qn(a), None)


def _rgb(hexa):
    return RGBColor.from_string((hexa or '#000000').lstrip('#').upper()[:6].ljust(6, '0'))


def _style_titre(doc, n):
    nom = f'Heading {n}'
    try:
        return doc.styles[nom]
    except KeyError:
        st = doc.styles.add_style(nom, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles['Normal']
        st.next_paragraph_style = doc.styles['Normal']
        pPr = st.element.get_or_add_pPr()
        ol = OxmlElement('w:outlineLvl')
        ol.set(qn('w:val'), str(n - 1))
        pPr.append(ol)
        return st


def _detecter_niveau(p):
    t = p.text.strip()
    if not t or len(t) > 110 or _a_image(p) or t.lower() in TITRES_TOC:
        return 0
    if RE_LIGNE_TOC.search(t) or RE_LEGENDE.match(t):
        return 0
    bas = t.lower()
    runs = [r for r in _runs(p) if r.text.strip()]
    tout_gras = bool(runs) and all(r.bold or (r.bold is None and p.style is not None and p.style.font.bold) for r in runs)
    finit_phrase = t.endswith(('.', ';', ',')) and not re.match(r'^[\dIVX]+\.?$', t)
    if re.match(r'^(chapitre|partie)\b', bas):
        return 1
    if any(bas.startswith(m) for m in MOTS_H1) and len(t) < 60 and not finit_phrase:
        return 1
    if finit_phrase:
        return 0
    if re.match(r'^\d+\.\d+\.\d+\.?\s+\S', t):
        return 3
    if re.match(r'^\d+\.\d+\.?\s+\S', t):
        return 2
    if re.match(r'^[IVX]+\s*[.\-–)]\s+\S', t) and len(t) < 90:
        return 1
    if re.match(r'^\d+[.)]\s+\S', t) and tout_gras:
        return 1
    if re.match(r'^[A-H][.)]\s+\S', t) and tout_gras:
        return 2
    if tout_gras and len(t) < 80 and not _est_liste(p):
        return 2
    return 0


def _remplacer_texte(p, texte):
    runs = _runs(p)
    if not runs:
        p.add_run(texte)
        return
    runs[0].text = texte
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def _nouveau_paragraphe_apres(elm):
    p = OxmlElement('w:p')
    elm.addnext(p)
    return p


def _ajouter_champ(par, code, defaut='1'):
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), f' {code} ')
    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = defaut
    r.append(t)
    fld.append(r)
    par._p.append(fld)


def _vider(conteneur):
    paras = conteneur.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    for t in conteneur.tables:
        t._tbl.getparent().remove(t._tbl)
    p0 = paras[0]
    for child in list(p0._p):
        if child.tag != qn('w:pPr'):
            p0._p.remove(child)
    return p0


def _ecrire_numero(par, fmt, police):
    morceaux = {'X': ['PAGE'], 'Page X': ['Page ', 'PAGE'], 'X / Y': ['PAGE', ' / ', 'NUMPAGES'],
                'Page X sur Y': ['Page ', 'PAGE', ' sur ', 'NUMPAGES'], '- X -': ['- ', 'PAGE', ' -']}[fmt]
    for m in morceaux:
        if m in ('PAGE', 'NUMPAGES'):
            _ajouter_champ(par, m)
        else:
            r = par.add_run(m)
            _police_run(r, police)
            r.font.size = Pt(10)
    for r in par._p.xpath('.//w:fldSimple/w:r'):
        run = Run(r, par)
        _police_run(run, police)
        run.font.size = Pt(10)


def _run_champ(typ, texte=None, sale=True):
    run = OxmlElement('w:r')
    if typ in ('begin', 'separate', 'end'):
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), typ)
        if typ == 'begin' and sale:
            fc.set(qn('w:dirty'), 'true')
        run.append(fc)
    else:
        it = OxmlElement('w:instrText')
        it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        it.text = texte
        run.append(it)
    return run


def _inserer_toc(doc, body, blocs, fin_garde, p):
    """Insère une table des matières (champ Word TOC) pré-remplie avec les titres du document."""
    niveaux = int(p['toc_niveaux'])
    entrees = [(_niveau_style(x), x.text.strip()) for x in doc.paragraphs
               if 1 <= _niveau_style(x) <= niveaux and x.text.strip() and x.text.strip().lower() not in TITRES_TOC]

    nouveaux = []
    if p['toc_position'] == 'fin':
        saut = Paragraph(OxmlElement('w:p'), doc._body)
        saut.add_run().add_break(WD_BREAK.PAGE)
        nouveaux.append(saut)
    titre = Paragraph(OxmlElement('w:p'), doc._body)
    titre.paragraph_format.alignment = ALIGN[p['h1_alignement']]
    titre.paragraph_format.space_after = Pt(18)
    r = titre.add_run(p['toc_titre'] or 'TABLE DES MATIÈRES')
    _police_run(r, p['titre_police'])
    r.font.size, r.font.bold, r.font.color.rgb = Pt(p['h1_taille']), True, _rgb(p['titre_couleur'])
    nouveaux.append(titre)

    instr = f' TOC \\o "1-{niveaux}" \\h \\z \\u ' + ('' if p['toc_numeros'] else f'\\n "1-{niveaux}" ')
    lignes = entrees or [(1, 'Aucun titre détecté : activez la détection des titres ou utilisez les styles Titre 1, 2, 3.')]
    for i, (niveau, texte) in enumerate(lignes):
        par = Paragraph(OxmlElement('w:p'), doc._body)
        pf = par.paragraph_format
        pf.left_indent = Cm(0.75 * (niveau - 1))
        pf.space_before = Pt(6 if niveau == 1 else 0)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.15
        if p['toc_numeros']:
            pf.tab_stops.add_tab_stop(Cm(_largeur_texte(p)), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        if i == 0:
            par._p.append(_run_champ('begin'))
            par._p.append(_run_champ('instr', instr))
            par._p.append(_run_champ('separate'))
        run = par.add_run(texte + ('\t' if p['toc_numeros'] and entrees else ''))
        _police_run(run, p['police'])
        run.font.size = Pt(p['taille'])
        run.font.bold = niveau == 1
        run.font.italic = niveau == 3
        if i == len(lignes) - 1:
            par._p.append(_run_champ('end'))
        nouveaux.append(par)
    if p['toc_position'] != 'fin':
        saut = Paragraph(OxmlElement('w:p'), doc._body)
        saut.add_run().add_break(WD_BREAK.PAGE)
        nouveaux.append(saut)

    if p['toc_position'] == 'fin':
        sect = body.find(qn('w:sectPr'))
        for n in nouveaux:
            if sect is not None:
                sect.addprevious(n._p)
            else:
                body.append(n._p)
    else:
        if p['toc_position'] == 'apres_garde' and fin_garde >= 0:
            ancre = blocs[fin_garde]._element
            if not (isinstance(blocs[fin_garde], Paragraph) and _a_saut_page(blocs[fin_garde])):
                # La page suivante était amenée par un « saut de page avant » : c'est la table qui le porte désormais
                titre.paragraph_format.page_break_before = True
                suivant = ancre.getnext()
                if suivant is not None and suivant.tag == qn('w:p'):
                    Paragraph(suivant, doc._body).paragraph_format.page_break_before = False
            for n in nouveaux:
                ancre.addnext(n._p)
                ancre = n._p
        else:
            premier = body[0]
            for n in nouveaux:
                premier.addprevious(n._p)

    _maj_champs_ouverture(doc)


def _formater_titre(b, niveau, p):
    pf = b.paragraph_format
    pf.first_line_indent = None
    pf.left_indent = None
    pf.line_spacing = 1.15
    pf.space_before = Pt(p['titre_espace_avant'] if niveau == 1 else max(p['titre_espace_avant'] - 6, 0))
    pf.space_after = Pt(p['titre_espace_apres'] if niveau == 1 else max(p['titre_espace_apres'] - 4, 0))
    pf.keep_with_next = True
    pf.alignment = ALIGN[p['h1_alignement']] if niveau == 1 else ALIGN[p['h2_alignement']]
    for r in _runs(b):
        _police_run(r, p['titre_police'])
        r.font.size = Pt(p[f'h{niveau}_taille'])
        r.font.bold = p['titres_gras']
        r.font.color.rgb = _rgb(p['titre_couleur'])
        r.font.underline = p['titres_souligne']
        r.font.all_caps = bool(niveau == 1 and p['h1_majuscules'])
        r.font.italic = (niveau == 2 and p['h2_italique']) or (niveau == 3 and p['h3_italique'])


def texte_pied(params):
    """Pied de page : « Candidat / Discipline / Promotion / Faculté / Université / Année », puis le texte libre."""
    champs = [str(params.get(c) or '').strip() for c in CHAMPS_PIED]
    return ' — '.join(t for t in (' / '.join(c for c in champs if c), str(params.get('pied') or '').strip()) if t)


def _ecrire_entete_pied(section, p, numeroter=True):
    num_haut = numeroter and p['pagination'] == 'haut_droite'
    num_bas = numeroter and p['pagination'] in ('bas_centre', 'bas_droite')
    pied = texte_pied(p)
    if p['entete'] or num_haut:
        section.header.is_linked_to_previous = False
        par = _vider(section.header)
        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if (num_haut and not p['entete']) else WD_ALIGN_PARAGRAPH.CENTER
        if p['entete']:
            r = par.add_run(p['entete'])
            _police_run(r, p['police'])
            r.font.size, r.font.italic = Pt(9), True
        if num_haut:
            if p['entete']:
                par = section.header.add_paragraph()
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _ecrire_numero(par, p['format_pagination'], p['police'])
    if pied or num_bas:
        section.footer.is_linked_to_previous = False
        par = _vider(section.footer)
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if pied:
            r = par.add_run(pied)
            _police_run(r, p['police'])
            r.font.size, r.font.italic = Pt(9), True
            if num_bas:
                par = section.footer.add_paragraph()
        if num_bas:
            par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if p['pagination'] == 'bas_droite' else WD_ALIGN_PARAGRAPH.CENTER
            _ecrire_numero(par, p['format_pagination'], p['police'])


# --------------------------------------------------------------------------- guide de mise en forme (thèses et mémoires)
def _sans_accents(t):
    return ''.join(c for c in unicodedata.normalize('NFD', t.lower()) if not unicodedata.combining(c)).strip()


def _romain(n):
    out = ''
    for v, s in ((1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'), (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'),
                 (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')):
        out += s * (n // v)
        n %= v
    return out


def _texte_complet(p):
    """Texte du paragraphe, y compris le résultat des champs (que python-docx ignore pour w:fldSimple)."""
    return ''.join(t.text or '' for t in p._p.xpath('.//w:t[not(ancestor::w:txbxContent)]'))


def _est_ligne_de_table(p):
    """Ligne d'une table des matières ou d'une liste de figures/tableaux déjà présente."""
    nom = (p.style.name or '').lower() if p.style is not None else ''
    return nom.startswith(('toc ', 'tm ', 'table of figures', 'table des illustrations')) or bool(RE_LIGNE_TOC.search(p.text))


def _debut_corps(corps):
    """Position de l'introduction ; à défaut, du premier titre qui n'est pas une page liminaire."""
    titres = [(i, _sans_accents(b.text)) for i, b in enumerate(corps)
              if isinstance(b, Paragraph) and _niveau_style(b) == 1 and b.text.strip()]
    for i, t in titres:
        if RE_NUMERO.sub('', t).startswith('introduction'):
            return i, True
    for i, t in titres:
        if not RE_LIMINAIRE.match(t):
            return i, False
    return None, False


def _type_legende(corps, i):
    """Retourne (type, correspondance) si le bloc i est la légende d'une figure ou d'un tableau."""
    b = corps[i]
    if not isinstance(b, Paragraph) or _niveau_style(b) or _est_ligne_de_table(b):
        return None
    texte = _texte_complet(b)
    m = RE_LEGENDE_NUM.match(texte)
    if not m or len(texte) > 300:
        return None
    suite = texte[m.end():].lstrip()
    if not m.group(2) and not suite.startswith(':'):
        return None
    if suite and suite[0] not in ':.-–—':
        # Sans séparateur (« Figure 3 montre que… »), il faut un indice sûr : style Légende ou objet voisin
        nom = (b.style.name or '').lower() if b.style is not None else ''
        voisins = [corps[j] for j in (i - 1, i + 1) if 0 <= j < len(corps)]
        if not nom.startswith(('caption', 'légende')) and \
                not any(isinstance(v, Table) or _a_image(v) for v in voisins):
            return None
    return ('Tableau' if m.group(1).lower() == 'tableau' else 'Figure'), m


def _retirer_champ_seq(p):
    for f in p._p.xpath('.//w:fldSimple[contains(@w:instr, "SEQ")]'):
        for enfant in list(f):
            f.addprevious(enfant)
        f.getparent().remove(f)
    pile = []
    for r in p._p.xpath('.//w:r'):
        debut = r.xpath('./w:fldChar[@w:fldCharType="begin"]')
        if debut:
            pile.append({'runs': [], 'instr': ''})
        if pile and r.xpath('./w:fldChar | ./w:instrText'):
            pile[-1]['runs'].append(r)
            pile[-1]['instr'] += ''.join(t.text or '' for t in r.xpath('./w:instrText'))
        if pile and r.xpath('./w:fldChar[@w:fldCharType="end"]'):
            champ = pile.pop()
            if 'SEQ' in champ['instr']:
                for x in champ['runs']:
                    x.getparent().remove(x)


def _numeroter_legendes(corps, debut):
    """Tableaux en chiffres romains, figures en chiffres arabes, sous forme de champs Word SEQ.

    Les renvois dans le texte (« voir tableau 3 ») suivent la nouvelle numérotation."""
    entrees = {'Figure': [], 'Tableau': []}
    renvois = {'Figure': {}, 'Tableau': {}}
    legendes = set()
    for i in range(debut, len(corps)):
        trouve = _type_legende(corps, i)
        if not trouve:
            continue
        typ, m = trouve
        b = corps[i]
        n = len(entrees[typ]) + 1
        numero = _romain(n) if typ == 'Tableau' else str(n)
        if m.group(2):
            renvois[typ].setdefault(m.group(2).upper(), set()).add(numero)
        _retirer_champ_seq(b)
        reste = m.end()
        textes = b._p.xpath('.//w:t[not(ancestor::w:txbxContent)]')
        for t in textes:  # efface l'ancien « Tableau 3 »
            coupe = min(reste, len(t.text or ''))
            t.text = (t.text or '')[coupe:]
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            reste -= coupe
        premier = textes[0].getparent()
        while premier.getparent() is not b._p:
            premier = premier.getparent()
        rpr = textes[0].getparent().find(qn('w:rPr'))
        nouveaux = [_run_texte(f'{typ} '), _run_champ('begin', sale=False),
                    _run_champ('instr', f' SEQ {typ} \\* {"ROMAN" if typ == "Tableau" else "ARABIC"} '),
                    _run_champ('separate'), _run_texte(numero), _run_champ('end')]
        for r in nouveaux:
            if rpr is not None:
                r.insert(0, copy.deepcopy(rpr))
            premier.addprevious(r)
        entrees[typ].append(re.sub(r'\s+', ' ', _texte_complet(b)).strip())
        legendes.add(id(b))

    def remplacer(m):
        typ = 'Tableau' if m.group(2).lower() == 'tableau' else 'Figure'
        cibles = renvois[typ].get(m.group(4).upper(), ())
        return m.group(1) + next(iter(cibles)) if len(cibles) == 1 else m.group(0)
    for b in corps[debut:]:
        if id(b) in legendes:
            continue
        for t in b._element.xpath('.//w:t'):
            if t.text:
                t.text = RE_RENVOI.sub(remplacer, t.text)
    return entrees


def _run_texte(texte):
    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = texte
    r.append(t)
    return r


def _largeur_texte(p):
    return max(FORMATS[p['format_papier']][1 if p['orientation'] == 'paysage' else 0] - p['marge_gauche'] - p['marge_droite'], 5)


def _inserer_listes(doc, corps, debut, entrees, p):
    """Ajoute, avant l'introduction, la liste des figures puis celle des tableaux si elles manquent."""
    presentes = [_sans_accents(b.text) for b in corps if isinstance(b, Paragraph) and _niveau_style(b) == 1]
    ancre, crees = corps[debut]._element, []
    for typ, titre in (('Figure', 'Liste des figures'), ('Tableau', 'Liste des tableaux')):
        mot = typ.lower()
        if not entrees[typ] or any(t.startswith('liste des') and mot in t for t in presentes):
            continue
        par = Paragraph(OxmlElement('w:p'), doc._body)
        ancre.addprevious(par._p)
        par.style = _style_titre(doc, 1)
        par.add_run(titre)
        _formater_titre(par, 1, p)
        par.paragraph_format.page_break_before = True
        crees.append(par)
        for i, texte in enumerate(entrees[typ]):
            ligne = Paragraph(OxmlElement('w:p'), doc._body)
            ancre.addprevious(ligne._p)
            pf = ligne.paragraph_format
            pf.first_line_indent, pf.space_after, pf.line_spacing = Cm(0), Pt(4), 1.15
            pf.tab_stops.add_tab_stop(Cm(_largeur_texte(p)), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            if i == 0:
                for r in (_run_champ('begin'), _run_champ('instr', f' TOC \\h \\z \\c "{typ}" '), _run_champ('separate')):
                    ligne._p.append(r)
            run = ligne.add_run(texte + '\t')
            _police_run(run, p['police'])
            run.font.size = Pt(p['taille'])
            if i == len(entrees[typ]) - 1:
                ligne._p.append(_run_champ('end'))
    if crees:
        _maj_champs_ouverture(doc)
    return crees


def _inserer_intercalaires(doc, corps, debut, p):
    """Page de séparation portant le seul titre, avant chaque grande partie. Retourne le premier élément du corps."""
    hauteur = FORMATS[p['format_papier']][0 if p['orientation'] == 'paysage' else 1]
    premier = corps[debut]
    for i in range(debut, len(corps)):
        b = corps[i]
        if not isinstance(b, Paragraph) or _niveau_style(b) != 1:
            continue
        texte = b.text.strip()
        nu = _sans_accents(texte)
        if not (RE_INTERCALAIRE.match(nu) or RE_INTERCALAIRE.match(RE_NUMERO.sub('', nu))):
            continue
        par = Paragraph(OxmlElement('w:p'), doc._body)
        b._p.addprevious(par._p)
        pf = par.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent, pf.space_after, pf.line_spacing = Cm(0), Pt(0), 1.15
        pf.space_before = Cm(max((hauteur - p['marge_haut'] - p['marge_bas']) / 2 - 1.5, 0))
        prec = next((x for x in reversed(corps[:i]) if not (isinstance(x, Paragraph) and _est_vide(x))), None)
        pf.page_break_before = not (prec is None or (isinstance(prec, Paragraph) and _a_saut_page(prec)))
        r = par.add_run(texte)
        _police_run(r, p['titre_police'])
        r.font.size, r.font.bold, r.font.all_caps = Pt(p['h1_taille'] + 8), True, bool(p['h1_majuscules'])
        r.font.color.rgb = _rgb(p['titre_couleur'])
        b.paragraph_format.page_break_before = True
        if i == debut:
            premier = par
    return premier


def _couper_section(doc, bloc):
    """Fait commencer une nouvelle section (page suivante) au paragraphe ou tableau donné."""
    elm = bloc._element
    if isinstance(bloc, Paragraph):
        bloc.paragraph_format.page_break_before = False
    prec = elm.getprevious()
    while prec is not None and prec.tag == qn('w:p') and _est_vide(Paragraph(prec, doc._body)):
        vide, prec = prec, prec.getprevious()
        vide.getparent().remove(vide)
    if prec is None:
        return
    gouverne = elm.xpath('./following::w:sectPr[parent::w:body or parent::w:pPr/parent::w:p/parent::w:body]')[0]
    if elm.xpath('./w:pPr/w:sectPr'):
        gouverne = elm.xpath('./w:pPr/w:sectPr')[0]
    if prec.tag != qn('w:p'):
        nouveau = OxmlElement('w:p')
        prec.addnext(nouveau)
        prec = nouveau
    if not prec.xpath('./w:pPr/w:sectPr'):
        # Un saut de page final ferait double emploi avec le changement de section
        sauts = prec.xpath('.//w:br[@w:type="page"]')
        if sauts and _rien_apres(prec, sauts[-1]):
            sauts[-1].getparent().remove(sauts[-1])
        prec.get_or_add_pPr().append(copy.deepcopy(gouverne))
    _enfant_sect(gouverne, 'w:type', {'w:val': 'nextPage'})


def _rien_apres(p, saut):
    vu = False
    for e in p.iter():
        if e is saut:
            vu = True
        elif vu and e.tag in (qn('w:t'), qn('w:drawing'), qn('w:pict')) and (e.tag != qn('w:t') or (e.text or '').strip()):
            return False
    return True


ORDRE_SECT = ['w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt',
              'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings',
              'w:sectPrChange']


def _enfant_sect(sect, nom, attributs):
    """Remplace un réglage de section en respectant l'ordre imposé par le format Word (attributs=None : suppression)."""
    for e in sect.findall(qn(nom)):
        sect.remove(e)
    if attributs is None:
        return
    e = OxmlElement(nom)
    for k, v in attributs.items():
        e.set(qn(k), v)
    suivants = {qn(x) for x in ORDRE_SECT[ORDRE_SECT.index(nom) + 1:]}
    for enfant in sect:
        if enfant.tag in suivants:
            enfant.addprevious(e)
            return
    sect.append(e)


def _paginer_en_sections(doc, liminaire, debut, p, garde):
    """Section 1 sans numéro, section 2 en chiffres romains, section 3 en chiffres arabes à partir de 1."""
    for bloc in (liminaire, debut):
        if bloc is not None:
            _couper_section(doc, bloc)
    # Zone (1, 2 ou 3) de chaque section
    zones, zone = [], 1
    for e in doc.element.body:
        if liminaire is not None and e is liminaire._element:
            zone = 2
        if e is debut._element:
            zone = 3
        if e.tag == qn('w:sectPr') or (e.tag == qn('w:p') and e.xpath('./w:pPr/w:sectPr')):
            zones.append(zone)
    refaire = []
    if p['entete'] or p['pagination'] == 'haut_droite':
        refaire.append('w:headerReference')
    if texte_pied(p) or p['pagination'].startswith('bas') or p['pagination'] == 'aucune':
        refaire.append('w:footerReference')
    if refaire:
        doc.settings.odd_and_even_pages_header_footer = False
    for i, section in enumerate(doc.sections):
        sect, zone = section._sectPr, zones[i]
        premiere = i == 0 or zones[i - 1] != zone
        for nom in refaire:
            for ref in sect.findall(qn(nom)):
                sect.remove(ref)
        section.different_first_page_header_footer = bool(i == 0 and garde)
        if zone == 1:
            _enfant_sect(sect, 'w:pgNumType', None)
        else:
            attrs = {'w:fmt': 'upperRoman' if zone == 2 else 'decimal'}
            if premiere:
                attrs['w:start'] = '1'
            _enfant_sect(sect, 'w:pgNumType', attrs)
        if premiere:  # les sections suivantes de la même zone héritent de celle-ci
            _ecrire_entete_pied(section, p, numeroter=zone != 1)
            if 'w:footerReference' in refaire and not texte_pied(p):
                section.footer.is_linked_to_previous = False


def _maj_champs_ouverture(doc):
    settings = doc.settings.element
    if settings.find(qn('w:updateFields')) is None:
        uf = OxmlElement('w:updateFields')
        uf.set(qn('w:val'), 'true')
        settings.append(uf)


# --------------------------------------------------------------------------- application
def appliquer(source, destination, params):
    p = normaliser(params)
    doc = Document(source)
    body = doc.element.body
    blocs = list(_iter_blocs(body, doc._body))

    # 1. Page de garde : tout ce qui précède le premier saut de page n'est pas modifié
    fin_garde = -1
    if p['page_garde']:
        for i, b in enumerate(blocs[:80]):
            if isinstance(b, Paragraph) and (_a_saut_page(b) or (i > 0 and b.paragraph_format.page_break_before)):
                fin_garde = i if _a_saut_page(b) else i - 1
                break
    garde = set(range(fin_garde + 1))

    # 2. Nettoyage
    if p['nettoyer_lignes_vides']:
        precedent_vide = False
        for i, b in enumerate(blocs):
            if i in garde or not isinstance(b, Paragraph):
                precedent_vide = False
                continue
            if _est_vide(b):
                if precedent_vide:
                    b._p.getparent().remove(b._p)
                    b._supprime = True
                precedent_vide = True
            else:
                precedent_vide = False
        blocs = [b for b in blocs if not getattr(b, '_supprime', False)]
        garde = set(range(fin_garde + 1))

    # 3. Styles de base (Normal + titres) pour que tout nouveau texte suive la charte
    normal = doc.styles['Normal']
    _police_style(normal, p['police'])
    normal.font.size = Pt(p['taille'])
    normal.paragraph_format.line_spacing = float(p['interligne'])
    normal.paragraph_format.space_after = Pt(p['espace_apres'])
    tailles = {1: p['h1_taille'], 2: p['h2_taille'], 3: p['h3_taille']}
    for n in (1, 2, 3):
        st = _style_titre(doc, n)
        _police_style(st, p['titre_police'])
        st.font.size = Pt(tailles[n])
        st.font.bold = p['titres_gras']
        st.font.color.rgb = _rgb(p['titre_couleur'])

    # 4. Paragraphes du corps
    compteurs = [0, 0, 0]
    corps = [b for i, b in enumerate(blocs) if i not in garde]
    # Avec des « Chapitre … », les titres numérotés I., 1., 1.1 sont des subdivisions du chapitre
    guide = p['sections_memoire'] or p['intercalaires']
    decaler = guide and any(isinstance(b, Paragraph) and re.match(r'^\s*chapitre\b', b.text, re.I) and not _est_ligne_de_table(b)
                            for b in corps)
    for idx, b in enumerate(corps):
        if isinstance(b, Table):
            for cell_p in (cp for row in b.rows for cell in row.cells for cp in cell.paragraphs):
                cell_p.paragraph_format.first_line_indent = None
                cell_p.paragraph_format.line_spacing = 1.0
                cell_p.paragraph_format.space_before = Pt(0)
                cell_p.paragraph_format.space_after = Pt(2)
                for r in _runs(cell_p):
                    _police_run(r, p['police'])
                    r.font.size = Pt(p['tableaux_taille'])
            continue
        if _a_champ_toc(b) or _est_ligne_de_table(b):
            continue
        if p['nettoyer_espaces']:
            for r in _runs(b):
                if '  ' in (r.text or ''):
                    r.text = re.sub(r' {2,}', ' ', r.text)

        niveau = _niveau_style(b)
        if niveau == 0 and p['detecter_titres']:
            niveau = _detecter_niveau(b)
            if niveau and decaler and re.match(r'^\s*([IVX]+\s*[.\-–)]|\d+[.)]|\d+\.\d|[A-H][.)])', b.text):
                niveau = min(niveau + 1, 3)
            if niveau:
                b.style = _style_titre(doc, niveau)
        pf = b.paragraph_format

        if niveau in (1, 2, 3):
            texte = b.text.strip()
            if p['numeroter_titres'] and not any(texte.lower().startswith(m) for m in NON_NUMEROTES):
                compteurs[niveau - 1] += 1
                for k in range(niveau, 3):
                    compteurs[k] = 0
                nums = '.'.join(str(c) for c in compteurs[:niveau])
                if not re.match(r'^(chapitre|partie)\b', texte, re.I):  # « Chapitre 1 : ... » est conservé tel quel
                    reste = RE_NUMERO.sub('', texte, count=1) or texte
                    _remplacer_texte(b, f'{nums}. {reste}' if niveau == 1 else f'{nums} {reste}')
            _formater_titre(b, niveau, p)
            if niveau == 1 and p['saut_page_h1']:
                prec = next((x for x in reversed(corps[:idx]) if not (isinstance(x, Paragraph) and _est_vide(x))), None)
                pf.page_break_before = not (prec is None or (isinstance(prec, Paragraph) and _a_saut_page(prec)))
            continue
        if niveau == 4:
            continue

        # Image, légende ou paragraphe normal
        if _a_image(b):
            if p['images_centrees']:
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf.first_line_indent = None
            continue
        if p['legendes'] and RE_LEGENDE.match(_texte_complet(b)):
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = None
            pf.space_before = Pt(3)
            pf.space_after = Pt(10)
            for r in _runs(b):
                _police_run(r, p['police'])
                r.font.size = Pt(max(p['taille'] - 2, 8))
                r.font.italic = True
                r.font.color.rgb = _rgb(p['couleur_texte'])
            continue

        pf.alignment = ALIGN[p['alignement']]
        pf.line_spacing = float(p['interligne'])
        pf.space_before = Pt(p['espace_avant'])
        pf.space_after = Pt(p['espace_apres'])
        pf.first_line_indent = None if _est_liste(b) else (Cm(p['retrait']) if p['retrait'] else Cm(0))
        for r in _runs(b):
            _police_run(r, p['police'])
            r.font.size = Pt(p['taille'])
            r.font.color.rgb = _rgb(p['couleur_texte'])

    # 4 bis. Guide thèses/mémoires : légendes numérotées, listes, intercalaires
    debut, intro_trouvee = _debut_corps(corps)
    if debut is None and p['sections_memoire']:
        debut = next((i for i, b in enumerate(corps)
                      if isinstance(b, Table) or not (_est_vide(b) or _a_champ_toc(b) or _est_ligne_de_table(b))), None)
    premier, liminaire = (corps[debut] if debut is not None else None), None
    if debut is not None:
        liminaire = next((b for b in corps[:debut] if isinstance(b, Paragraph) and _niveau_style(b) == 1
                          and RE_LISTES.match(_sans_accents(b.text))), None)
        if p['numeroter_legendes'] or p['listes_auto']:
            entrees = _numeroter_legendes(corps, debut)
            if p['listes_auto']:
                crees = _inserer_listes(doc, corps, debut, entrees, p)
                liminaire = liminaire or (crees[0] if crees else None)
                if crees and isinstance(premier, Paragraph):
                    premier.paragraph_format.page_break_before = True
        if p['intercalaires']:
            premier = _inserer_intercalaires(doc, corps, debut, p)
            if liminaire is not None and isinstance(premier, Paragraph):
                premier.paragraph_format.page_break_before = True

    # 5. Table des matières (facultative, position au choix, pré-remplie avec les titres)
    deja_toc = _instr_toc(body)
    toc_ajoutee = False
    if p['table_matieres'] and not deja_toc:
        _inserer_toc(doc, body, blocs, fin_garde, p)
        toc_ajoutee = True

    en_sections = p['sections_memoire'] and premier is not None
    if en_sections:
        _paginer_en_sections(doc, liminaire, premier, p, garde=p['page_garde'] and fin_garde >= 0)

    # 6. Mise en page, en-tête, pied de page, pagination
    largeur, hauteur = FORMATS[p['format_papier']]
    if p['orientation'] == 'paysage':
        largeur, hauteur = hauteur, largeur
    for i, section in enumerate(doc.sections):
        section.orientation = WD_ORIENT.LANDSCAPE if p['orientation'] == 'paysage' else WD_ORIENT.PORTRAIT
        section.page_width, section.page_height = Cm(largeur), Cm(hauteur)
        section.top_margin, section.bottom_margin = Cm(p['marge_haut']), Cm(p['marge_bas'])
        section.left_margin, section.right_margin = Cm(p['marge_gauche']), Cm(p['marge_droite'])
        section.header_distance = section.footer_distance = Cm(1.25)
        if i > 0 or en_sections:
            continue
        section.different_first_page_header_footer = bool(p['page_garde'] and fin_garde >= 0)
        _ecrire_entete_pied(section, p)
        if p['pagination'] == 'aucune':
            for hf in (section.footer, section.header):
                for fld in hf._element.xpath('.//w:fldSimple'):
                    if 'PAGE' in (fld.get(qn('w:instr')) or ''):
                        fld.getparent().remove(fld)

    os.makedirs(os.path.dirname(destination), exist_ok=True)
    doc.save(destination)
    return {'page_garde_detectee': fin_garde >= 0, 'toc_ajoutee': toc_ajoutee, 'toc_existante': deja_toc,
            'introduction_trouvee': intro_trouvee}


# --------------------------------------------------------------------------- aperçu HTML
def _style_chaine(style, attr):
    while style is not None:
        v = attr(style)
        if v is not None:
            return v
        style = style.base_style
    return None


def _defauts_doc(doc):
    police, taille = 'Calibri', 11.0
    try:
        rpr = doc.styles.element.xpath('./w:docDefaults/w:rPrDefault/w:rPr')[0]
        f = rpr.find(qn('w:rFonts'))
        if f is not None and f.get(qn('w:ascii')):
            police = f.get(qn('w:ascii'))
        sz = rpr.find(qn('w:sz'))
        if sz is not None:
            taille = int(sz.get(qn('w:val'))) / 2
    except (IndexError, ValueError):
        pass
    return police, taille


class _Rendu:
    def __init__(self, doc, dossier_images, url_images):
        self.doc = doc
        self.dossier, self.url = dossier_images, url_images
        self.police_def, self.taille_def = _defauts_doc(doc)
        self.pages = [[]]
        self.section = 0
        self.section_page = [0]  # section Word de chaque page
        self.titres = []
        self.images = {}

    def nouvelle_page(self):
        if self.pages[-1]:
            self.pages.append([])
            self.section_page.append(self.section)
        self.section_page[-1] = self.section

    def image(self, part, rid):
        if rid in self.images:
            return self.images[rid]
        try:
            img_part = part.related_parts[rid]
        except KeyError:
            return None
        ext = os.path.splitext(img_part.partname)[1] or '.png'
        nom = f'{rid}{ext}'
        os.makedirs(self.dossier, exist_ok=True)
        with open(os.path.join(self.dossier, nom), 'wb') as fh:
            fh.write(img_part.blob)
        self.images[rid] = f'{self.url}{nom}'
        return self.images[rid]

    def run_html(self, run, p):
        out = []
        st = p.style
        f = run.font
        police = f.name or _style_chaine(st, lambda s: s.font.name) or self.police_def
        taille = (f.size.pt if f.size else None) or _style_chaine(st, lambda s: s.font.size.pt if s.font.size else None) or self.taille_def
        gras = f.bold if f.bold is not None else _style_chaine(st, lambda s: s.font.bold)
        ital = f.italic if f.italic is not None else _style_chaine(st, lambda s: s.font.italic)
        soul = f.underline if f.underline is not None else _style_chaine(st, lambda s: s.font.underline)
        caps = f.all_caps if f.all_caps is not None else _style_chaine(st, lambda s: s.font.all_caps)
        couleur = None
        try:
            couleur = f.color.rgb if f.color and f.color.type is not None else None
        except Exception:
            couleur = None
        css = [f"font-family:'{police}'", f'font-size:{taille}pt']
        if gras:
            css.append('font-weight:700')
        if ital:
            css.append('font-style:italic')
        if soul:
            css.append('text-decoration:underline')
        if caps:
            css.append('text-transform:uppercase')
        if couleur:
            css.append(f'color:#{couleur}')
        for child in run._element.iterchildren():
            tag = child.tag
            if tag == qn('w:t'):
                out.append(f'<span style="{";".join(css)}">{html.escape(child.text or "")}</span>')
            elif tag == qn('w:tab'):
                out.append('<span class="tab"></span>')
            elif tag == qn('w:br'):
                if child.get(qn('w:type')) == 'page':
                    out.append('\x00PAGE\x00')
                else:
                    out.append('<br>')
            elif tag == qn('w:drawing'):
                for blip in child.xpath('.//a:blip'):
                    rid = blip.get(qn('r:embed'))
                    src = self.image(p.part, rid) if rid else None
                    ext = child.xpath('.//wp:extent')
                    w = f'{Emu(int(ext[0].get("cx"))).cm:.2f}cm' if ext else 'auto'
                    if src:
                        out.append(f'<img src="{src}" style="width:{w};max-width:100%">')
        return ''.join(out)

    def para_html(self, p, dans_tableau=False):
        if _a_champ_toc(p):
            return '\x00TOC\x00'
        st = p.style
        pf = p.paragraph_format
        align = pf.alignment if pf.alignment is not None else _style_chaine(st, lambda s: s.paragraph_format.alignment)
        interl = pf.line_spacing if pf.line_spacing is not None else _style_chaine(st, lambda s: s.paragraph_format.line_spacing)
        retrait = pf.first_line_indent if pf.first_line_indent is not None else _style_chaine(st, lambda s: s.paragraph_format.first_line_indent)
        gauche = pf.left_indent if pf.left_indent is not None else _style_chaine(st, lambda s: s.paragraph_format.left_indent)
        avant = pf.space_before if pf.space_before is not None else _style_chaine(st, lambda s: s.paragraph_format.space_before)
        apres = pf.space_after if pf.space_after is not None else _style_chaine(st, lambda s: s.paragraph_format.space_after)
        css = [f'text-align:{ALIGN_CSS.get(align, "left")}']
        if isinstance(interl, float):
            css.append(f'line-height:{interl * 1.15:.2f}')
        elif interl is not None and hasattr(interl, 'pt'):
            css.append(f'line-height:{interl.pt}pt')
        if retrait:
            css.append(f'text-indent:{retrait.cm:.2f}cm')
        if gauche:
            css.append(f'margin-left:{gauche.cm:.2f}cm')
        css.append(f'margin-top:{avant.pt if avant else 0}pt')
        css.append(f'margin-bottom:{apres.pt if apres is not None else (0 if dans_tableau else 8)}pt')
        liste = ''
        if _est_liste(p) and not _niveau_style(p):
            liste = '<span class="puce">•</span>'
        contenu = ''.join(self.run_html(r, p) for r in _runs(p))
        if not contenu.strip():
            contenu = '&nbsp;'
        niveau = _niveau_style(p)
        cls = f' class="h{niveau}"' if niveau in (1, 2, 3) else ''
        if niveau in (1, 2, 3) and not dans_tableau and p.text.strip() and p.text.strip().lower() not in TITRES_TOC:
            cls += f' id="titre-{len(self.titres)}"'
            self.titres.append((niveau, p.text.strip()))
        return f'<p{cls} style="{";".join(css)}">{liste}{contenu}</p>'

    def table_html(self, t):
        lignes = []
        for row in t.rows:
            cells = []
            for cell in row.cells:
                cells.append('<td>' + ''.join(self.para_html(cp, True) for cp in cell.paragraphs) + '</td>')
            lignes.append('<tr>' + ''.join(cells) + '</tr>')
        return '<table class="doc-table">' + ''.join(lignes) + '</table>'

    def ajouter(self, fragment):
        morceaux = fragment.split('\x00PAGE\x00')
        for i, m in enumerate(morceaux):
            if i:
                self.nouvelle_page()
            if m and m != '<p style="">&nbsp;</p>':
                self.pages[-1].append(m)

    def rendre(self):
        profondeur_toc = 0  # paragraphes appartenant au champ « table des matières » existant
        for b in _iter_blocs(self.doc.element.body, self.doc._body):
            if profondeur_toc > 0 and isinstance(b, Paragraph):
                profondeur_toc += len(b._p.xpath('.//w:fldChar[@w:fldCharType="begin"]'))
                profondeur_toc -= len(b._p.xpath('.//w:fldChar[@w:fldCharType="end"]'))
                continue
            if isinstance(b, Paragraph) and b._p.xpath('.//w:instrText') and _a_champ_toc(b):
                profondeur_toc = (len(b._p.xpath('.//w:fldChar[@w:fldCharType="begin"]'))
                                  - len(b._p.xpath('.//w:fldChar[@w:fldCharType="end"]')))
                self.pages[-1].append('\x00TOC\x00')
                continue
            if isinstance(b, Table):
                self.pages[-1].append(self.table_html(b))
                continue
            if b.paragraph_format.page_break_before:
                self.nouvelle_page()
            self.ajouter(self.para_html(b))
            if b._p.xpath('./w:pPr/w:sectPr'):
                self.section += 1
                self.nouvelle_page()
        return self.pages


def rendre_apercu(chemin, params, dossier_images, url_images):
    """Retourne un dict avec les pages HTML et les infos de mise en page pour le template d'aperçu."""
    p = normaliser(params)
    doc = Document(chemin)
    rendu = _Rendu(doc, dossier_images, url_images)
    pages = rendu.rendre()

    niveaux = int(p['toc_niveaux'])
    toc = ''.join(f'<div class="toc-l{n}" data-cible="titre-{i}"><span>{html.escape(t)}</span><span class="dots"></span><span class="pg"></span></div>'
                  for i, (n, t) in enumerate(rendu.titres) if n <= niveaux)
    toc = (f'<div class="toc {"avec-numeros" if p["toc_numeros"] else "sans-numeros"}" '
           f'style="font-family:\'{p["police"]}\';font-size:{p["taille"]}pt">{toc}</div>') if toc else '<p><em>Aucun titre détecté.</em></p>'
    pages = [[frag.replace('\x00TOC\x00', toc) for frag in page] for page in pages]

    sec = doc.sections[0]
    return {
        'pages': [{'html': ''.join(pg), 'section': s} for pg, s in zip(pages, rendu.section_page) if pg],
        'sections': [_numerotation(s._sectPr) for s in doc.sections] if p['sections_memoire'] else None,
        'largeur': round(sec.page_width.cm, 2) if sec.page_width else 21,
        'hauteur': round(sec.page_height.cm, 2) if sec.page_height else 29.7,
        'marges': [round(m.cm, 2) if m is not None else 2.5 for m in (sec.top_margin, sec.right_margin, sec.bottom_margin, sec.left_margin)],
        'nb_titres': len(rendu.titres),
        'titres': rendu.titres,
    }


def _numerotation(sect):
    n = sect.find(qn('w:pgNumType'))
    if n is None:
        return {'format': None, 'debut': None}
    debut = n.get(qn('w:start'))
    return {'format': n.get(qn('w:fmt')) or 'decimal', 'debut': int(debut) if debut else None}


def numero_page(fmt, n, total):
    return {'X': f'{n}', 'Page X': f'Page {n}', 'X / Y': f'{n} / {total}',
            'Page X sur Y': f'Page {n} sur {total}', '- X -': f'- {n} -'}.get(fmt, str(n))
