import os
import tempfile

from django.test import SimpleTestCase
from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn

from .docx_engine import _texte_complet, appliquer, rendre_apercu
from .forms import FormatageForm
from .views import PRESETS

IDENTITE = {'entete': 'Le paludisme aux Comores', 'pied_candidat': 'A. Candidat', 'pied_discipline': 'Médecine',
            'pied_promotion': 'P12', 'pied_faculte': 'FMOS', 'pied_universite': 'USTTB', 'pied_annee': '2026'}


def document_exemple(chemin, saut_garde=True, introduction=True, sections=False):
    d = Document()
    d.add_paragraph('UNIVERSITÉ — THÈSE')
    if saut_garde:
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.add_paragraph('Remerciements')
    d.add_paragraph('Merci à tous.')
    d.add_paragraph('LISTE DES ABREVIATIONS')
    d.add_paragraph('OMS : Organisation mondiale de la santé')
    if introduction:
        d.add_paragraph('Introduction')
        d.add_paragraph('Le paludisme est décrit au tableau 5 et à la figure 2.1.')
    d.add_paragraph('Chapitre I : Généralités')
    d.add_paragraph('I. Définition')
    d.add_paragraph('Figure 9 montre que ce paragraphe est du texte normal.')
    if sections:
        d.add_section()
    d.add_paragraph('Chapitre II : Résultats')
    d.add_paragraph('Tableau 5 : Répartition par âge').runs[0].bold = True
    d.add_table(rows=2, cols=2)
    d.add_paragraph('Tableau 7 : Répartition par sexe')
    d.add_table(rows=2, cols=2)
    d.add_paragraph('Figure 2.1 : Carte')
    d.add_paragraph('Conclusion')
    d.add_paragraph('Fin.')
    d.save(chemin)


class GuideMiseEnFormeTests(SimpleTestCase):
    def traiter(self, preset='guide_memoire', extra=None, **options):
        dossier = tempfile.TemporaryDirectory()
        self.addCleanup(dossier.cleanup)
        source, self.sortie = (os.path.join(dossier.name, n) for n in ('source.docx', 'sortie.docx'))
        document_exemple(source, **options)
        self.params = {**PRESETS[preset]['params'], **IDENTITE, **(extra or {})}
        self.info = appliquer(source, self.sortie, self.params)
        return Document(self.sortie)

    @staticmethod
    def numerotation(doc):
        out = []
        for s in doc.sections:
            n = s._sectPr.find(qn('w:pgNumType'))
            out.append(None if n is None else (n.get(qn('w:fmt')), n.get(qn('w:start'))))
        return out

    def test_trois_sections(self):
        doc = self.traiter()
        self.assertEqual(self.numerotation(doc), [None, ('upperRoman', '1'), ('decimal', '1')])
        champs = [s.footer._element.xpath('.//w:fldSimple') for s in doc.sections]
        self.assertEqual([len(c) for c in champs], [0, 1, 1])
        self.assertTrue(doc.sections[0].different_first_page_header_footer)
        for s in doc.sections:
            self.assertEqual(s.header.paragraphs[0].text, 'Le paludisme aux Comores')
            self.assertEqual(s.footer.paragraphs[0].text, 'A. Candidat / Médecine / P12 / FMOS / USTTB / 2026')

    def test_sections_existantes(self):
        doc = self.traiter(sections=True)
        self.assertEqual(self.numerotation(doc), [None, ('upperRoman', '1'), ('decimal', '1'), ('decimal', None)])

    def test_sans_garde_ni_introduction(self):
        doc = self.traiter(saut_garde=False, introduction=False)
        self.assertFalse(self.info['introduction_trouvee'])
        self.assertEqual(self.numerotation(doc), [None, ('upperRoman', '1'), ('decimal', '1')])

    def test_legendes_listes_et_renvois(self):
        doc = self.traiter()
        textes = [_texte_complet(p) for p in doc.paragraphs]
        for t in ('Tableau I : Répartition par âge', 'Tableau II : Répartition par sexe', 'Figure 1 : Carte'):
            self.assertEqual(textes.count(t), 2, t)  # la légende et sa ligne dans la liste
        self.assertIn('Le paludisme est décrit au tableau I et à la figure 1.', textes)
        self.assertIn('Figure 9 montre que ce paragraphe est du texte normal.', textes)
        ordre = [textes.index(t) for t in ('LISTE DES ABREVIATIONS', 'Liste des figures', 'Liste des tableaux', 'Introduction')]
        self.assertEqual(ordre, sorted(ordre))

    def test_intercalaires_et_hierarchie(self):
        doc = self.traiter()
        par_texte = {}
        for p in doc.paragraphs:
            par_texte.setdefault(p.text, []).append(p.style.name)
        for t in ('Introduction', 'Chapitre I : Généralités', 'Chapitre II : Résultats', 'Conclusion'):
            self.assertEqual(par_texte[t], ['Normal', 'Heading 1'], t)
        self.assertEqual(par_texte['Remerciements'], ['Heading 1'])
        self.assertEqual(par_texte['I. Définition'], ['Heading 2'])

    def test_these_en_14(self):
        doc = self.traiter('guide_these')
        self.assertEqual(doc.styles['Normal'].font.size.pt, 14)
        self.assertEqual(doc.styles['Normal'].font.name, 'Times New Roman')
        self.assertEqual(doc.styles['Normal'].paragraph_format.line_spacing, 1.5)

    def test_anciens_modeles_inchanges(self):
        doc = self.traiter('memoire_classique')
        self.assertEqual(self.numerotation(doc), [None])
        self.assertIn('Tableau 7 : Répartition par sexe', [p.text for p in doc.paragraphs])

    def test_apercu(self):
        self.traiter()
        a = rendre_apercu(self.sortie, self.params, os.path.dirname(self.sortie), '/')
        self.assertEqual([s['format'] for s in a['sections']], [None, 'upperRoman', 'decimal'])
        self.assertEqual({p['section'] for p in a['pages']}, {0, 1, 2})
        self.assertEqual(sum('class="toc ' in p['html'] for p in a['pages']), 1)

    def test_formulaire_accepte_les_modeles(self):
        for nom, preset in PRESETS.items():
            initial = FormatageForm(initial=preset['params'])
            donnees = {n: initial[n].value() for n in initial.fields}
            form = FormatageForm({k: v for k, v in donnees.items() if v is not False})
            self.assertTrue(form.is_valid(), (nom, form.errors))
