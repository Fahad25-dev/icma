/* Formulaires et confirmations de suppression dans des fenêtres modales.
 * - Tout lien/bouton avec [data-modal-form] ouvre son formulaire (href ou data-url) dans une modale.
 * - Le formulaire est envoyé sans recharger la page ; en cas d'erreur la modale réaffiche les champs en erreur.
 * - Tout lien/bouton avec [data-modal-suppr] (data-url, data-nom) demande une confirmation obligatoire.
 */
(function () {
  const ENTETES = {'X-Requested-With': 'XMLHttpRequest'};
  const modalEl = document.getElementById('modal-form');
  const supEl = document.getElementById('modal-suppr');
  if (!modalEl || !supEl) return;
  const modal = bootstrap.Modal.getOrCreateInstance(modalEl);
  const supModal = bootstrap.Modal.getOrCreateInstance(supEl);
  const dialog = modalEl.querySelector('.modal-dialog');
  const contenu = modalEl.querySelector('.modal-content');
  const CHARGEMENT = '<div class="p-5 text-center"><div class="spinner-border" style="color:var(--sky)"></div><div class="mt-2 text-muted">Chargement…</div></div>';

  function executerScripts(racine) {
    racine.querySelectorAll('script').forEach(ancien => {
      const s = document.createElement('script');
      s.textContent = ancien.textContent;
      ancien.replaceWith(s);
    });
  }

  function injecter(html) {
    contenu.innerHTML = html;
    const f = contenu.querySelector('form[data-ajax-form]');
    dialog.className = 'modal-dialog modal-dialog-centered modal-dialog-scrollable ' + ((f && f.dataset.taille) || 'modal-lg');
    executerScripts(contenu);
    const erreur = contenu.querySelector('.is-invalid, .text-danger.small');
    const cible = erreur ? erreur.closest('div').querySelector('input,select,textarea') : contenu.querySelector('.modal-body input:not([type=hidden]):not([type=checkbox]), .modal-body select, .modal-body textarea');
    if (cible) setTimeout(() => cible.focus(), 150);
  }

  async function ouvrir(url) {
    dialog.className = 'modal-dialog modal-dialog-centered modal-lg';
    contenu.innerHTML = CHARGEMENT;
    modal.show();
    try {
      const r = await fetch(url, {headers: ENTETES});
      if (!r.ok) throw new Error(r.status);
      injecter(await r.text());
    } catch (e) {
      contenu.innerHTML = '<div class="modal-body"><div class="alert alert-danger mb-0">Impossible d\'ouvrir le formulaire (' + e.message + ').</div></div>';
    }
  }

  document.addEventListener('click', e => {
    const lien = e.target.closest('[data-modal-form]');
    if (lien) {
      e.preventDefault();
      ouvrir(lien.dataset.url || lien.getAttribute('href'));
      return;
    }
    const sup = e.target.closest('[data-modal-suppr]');
    if (sup) {
      e.preventDefault();
      const form = supEl.querySelector('form');
      form.action = sup.dataset.url || sup.getAttribute('href');
      form.querySelector('[name=next]').value = sup.dataset.next || '';
      supEl.querySelector('.nom-objet').textContent = sup.dataset.nom || 'cet élément';
      supEl.querySelector('.type-objet').textContent = sup.dataset.type || '';
      supModal.show();
    }
  });

  document.addEventListener('submit', async e => {
    const f = e.target.closest('form[data-ajax-form]');
    if (!f) return;
    e.preventDefault();
    const btn = f.querySelector('[type=submit]');
    const texte = btn ? btn.innerHTML : '';
    if (btn) { btn.disabled = true; btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Enregistrement…'; }
    try {
      const r = await fetch(f.action, {method: 'POST', body: new FormData(f), headers: ENTETES});
      if ((r.headers.get('content-type') || '').includes('application/json')) {
        const d = await r.json();
        if (d.ok) { window.location.href = d.redirect || window.location.href; return; }
      }
      injecter(await r.text());
    } catch (ex) {
      if (btn) { btn.disabled = false; btn.innerHTML = texte; }
      alert('Erreur réseau : ' + ex);
    }
  });

  // Empêche la double soumission de la confirmation de suppression
  supEl.querySelector('form').addEventListener('submit', ev => {
    const b = ev.target.querySelector('[type=submit]');
    b.disabled = true;
    b.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Suppression…';
  });
})();
