"""Moteur de mise en forme de documents Word (mémoires de soutenance, rapports...).

- appliquer(source, destination, params) : applique les réglages choisis au document d'origine
  et enregistre le résultat (le document d'origine n'est jamais modifié).
- rendre_apercu(chemin, params, dossier_images, url_images) : produit un aperçu HTML page par page.
"""
import html
import os
import re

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
    # Nettoyage
    'nettoyer_lignes_vides': True, 'nettoyer_espaces': True,
}

MOTS_H1 = ('introduction', 'conclusion', 'bibliographie', 'webographie', 'remerciement', 'dédicace', 'dedicace',
           'résumé', 'resume', 'abstract', 'annexe', 'liste des', 'glossaire', 'avant-propos',
           'références', 'references', 'sigles et abréviations', 'partie')
TITRES_TOC = ('table des matières', 'table des matieres', 'sommaire')
NON_NUMEROTES = ('introduction', 'conclusion', 'bibliographie', 'webographie', 'remerciement', 'dédicace', 'dedicace',
                 'résumé', 'resume', 'abstract', 'sommaire', 'annexe', 'liste des', 'glossaire', 'avant-propos',
                 'table des matières', 'références', 'references', 'sigles')
RE_NUMERO = re.compile(r'^\s*((chapitre|partie)\s+[\wIVX]+\s*[:.\-–]?\s*|[IVXLC]+\s*[.\-–)]\s+|(\d+\.)*\d+\.?\)?\s+|[A-H][.)]\s+)', re.I)
RE_LEGENDE = re.compile(r'^\s*(figure|fig\.|tableau|graphique|image|photo|source|carte|schéma)\s*[\dIVX:n°]', re.I)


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


def _a_champ_toc(p):
    return any('TOC' in (t.text or '') for t in p._p.xpath('.//w:instrText')) or \
        any('TOC' in (f.get(qn('w:instr')) or '') for f in p._p.xpath('.//w:fldSimple'))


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


def _run_champ(typ, texte=None):
    run = OxmlElement('w:r')
    if typ in ('begin', 'separate', 'end'):
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), typ)
        if typ == 'begin':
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
    largeur_texte = (FORMATS[p['format_papier']][1 if p['orientation'] == 'paysage' else 0]
                     - p['marge_gauche'] - p['marge_droite'])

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
            pf.tab_stops.add_tab_stop(Cm(max(largeur_texte, 5)), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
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
            for n in nouveaux:
                ancre.addnext(n._p)
                ancre = n._p
        else:
            premier = body[0]
            for n in nouveaux:
                premier.addprevious(n._p)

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
        if _a_champ_toc(b):
            continue
        if p['nettoyer_espaces']:
            for r in _runs(b):
                if '  ' in (r.text or ''):
                    r.text = re.sub(r' {2,}', ' ', r.text)

        niveau = _niveau_style(b)
        if niveau == 0 and p['detecter_titres']:
            niveau = _detecter_niveau(b)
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
            pf.first_line_indent = None
            pf.left_indent = None
            pf.line_spacing = 1.15
            pf.space_before = Pt(p['titre_espace_avant'] if niveau == 1 else max(p['titre_espace_avant'] - 6, 0))
            pf.space_after = Pt(p['titre_espace_apres'] if niveau == 1 else max(p['titre_espace_apres'] - 4, 0))
            pf.keep_with_next = True
            pf.alignment = ALIGN[p['h1_alignement']] if niveau == 1 else ALIGN[p['h2_alignement']]
            if niveau == 1 and p['saut_page_h1']:
                prec = next((x for x in reversed(corps[:idx]) if not (isinstance(x, Paragraph) and _est_vide(x))), None)
                pf.page_break_before = not (prec is None or (isinstance(prec, Paragraph) and _a_saut_page(prec)))
            for r in _runs(b):
                _police_run(r, p['titre_police'])
                r.font.size = Pt(tailles[niveau])
                r.font.bold = p['titres_gras']
                r.font.color.rgb = _rgb(p['titre_couleur'])
                r.font.underline = p['titres_souligne']
                r.font.all_caps = bool(niveau == 1 and p['h1_majuscules'])
                r.font.italic = (niveau == 2 and p['h2_italique']) or (niveau == 3 and p['h3_italique'])
            continue
        if niveau == 4:
            continue

        # Image, légende ou paragraphe normal
        if _a_image(b):
            if p['images_centrees']:
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf.first_line_indent = None
            continue
        if p['legendes'] and RE_LEGENDE.match(b.text):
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

    # 5. Table des matières (facultative, position au choix, pré-remplie avec les titres)
    deja_toc = any(isinstance(b, Paragraph) and _a_champ_toc(b) for b in blocs)
    toc_ajoutee = False
    if p['table_matieres'] and not deja_toc:
        _inserer_toc(doc, body, blocs, fin_garde, p)
        toc_ajoutee = True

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
        if i > 0:
            continue
        section.different_first_page_header_footer = bool(p['page_garde'] and fin_garde >= 0)
        num_haut = p['pagination'] == 'haut_droite'
        num_bas = p['pagination'] in ('bas_centre', 'bas_droite')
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
        if p['pied'] or num_bas:
            section.footer.is_linked_to_previous = False
            par = _vider(section.footer)
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if p['pied']:
                r = par.add_run(p['pied'])
                _police_run(r, p['police'])
                r.font.size, r.font.italic = Pt(9), True
                if num_bas:
                    par = section.footer.add_paragraph()
            if num_bas:
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if p['pagination'] == 'bas_droite' else WD_ALIGN_PARAGRAPH.CENTER
                _ecrire_numero(par, p['format_pagination'], p['police'])
        if p['pagination'] == 'aucune':
            for hf in (section.footer, section.header):
                for fld in hf._element.xpath('.//w:fldSimple'):
                    if 'PAGE' in (fld.get(qn('w:instr')) or ''):
                        fld.getparent().remove(fld)

    os.makedirs(os.path.dirname(destination), exist_ok=True)
    doc.save(destination)
    return {'page_garde_detectee': fin_garde >= 0, 'toc_ajoutee': toc_ajoutee, 'toc_existante': deja_toc}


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
        self.titres = []
        self.images = {}

    def nouvelle_page(self):
        if self.pages[-1]:
            self.pages.append([])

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
            if isinstance(b, Paragraph) and b._p.xpath('.//w:instrText[contains(., "TOC")]'):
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
        'pages': [''.join(pg) for pg in pages if pg],
        'largeur': round(sec.page_width.cm, 2) if sec.page_width else 21,
        'hauteur': round(sec.page_height.cm, 2) if sec.page_height else 29.7,
        'marges': [round(m.cm, 2) if m is not None else 2.5 for m in (sec.top_margin, sec.right_margin, sec.bottom_margin, sec.left_margin)],
        'nb_titres': len(rendu.titres),
        'titres': rendu.titres,
    }


def numero_page(fmt, n, total):
    return {'X': f'{n}', 'Page X': f'Page {n}', 'X / Y': f'{n} / {total}',
            'Page X sur Y': f'Page {n} sur {total}', '- X -': f'- {n} -'}.get(fmt, str(n))
