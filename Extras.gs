// Votes du bureau + contrôle IA (Gemini, 2 appels). À ajouter comme fichier « Extras » du projet Apps Script.
const EXTRA = {
  REFS: { RI: '', Statut: '' },            // IDs des Google Docs (PDF ouverts avec Google Docs) : règlement intérieur, Statut
  MODEL_ROUTE: 'gemini-3.1-flash-lite',    // appel 1 : repérage des articles utiles (modèle léger)
  MODEL_CHECK: 'gemini-3.5-flash',         // appel 2 : correction + conformité sur ces seuls articles
  ALWAYS: ['Statut 39', 'RI Annexe 3']     // toujours inclus : mesures administratives + barème
};

// Pendant un vote ouvert, les choix ne sont pas visibles (seulement qui a voté).
function pub(it) {
  if (!(it.vote && it.vote.open)) return it;
  const c = JSON.parse(JSON.stringify(it));
  Object.keys(c.vote.ballots).forEach(k => c.vote.ballots[k] = '✓');
  return c;
}

function extra(d) {
  if (d.action === 'list') return { ok: true, items: sh('Dossiers').getDataRange().getValues().filter(r => r[0]).map(r => pub(JSON.parse(r[1]))) };
  if (d.action === 'save' || d.action === 'valid') {
    try { d.item.vote = get(d.item.id).vote; } catch (x) { delete d.item.vote; }
    if (d.action === 'save') { store(d.item); return { ok: true }; }
    return; // 'valid' continue dans doPost
  }
  if (d.action.indexOf('vote') === 0) {
    const it = get(d.id);
    if (d.action === 'voteOpen') it.vote = { options: d.options, ballots: {}, open: true };
    else if (!it.vote) throw new Error('Aucun vote ouvert');
    else if (d.action === 'voteCast') { if (!it.vote.open) throw new Error('Le vote est clos'); it.vote.ballots[d.who] = d.choice; }
    else if (d.action === 'voteClose') it.vote.open = false;
    it.maj = Date.now(); store(it);
    return { ok: true, item: pub(it) };
  }
  if (d.action === 'ia') return { ok: true, result: ia(d) };
}

// À lancer une fois à la main (et après toute mise à jour des textes) : découpe les Docs en articles dans l'onglet « Références ».
function importerRefs() {
  const s = sh('Références'); s.clear(); s.appendRow(['Réf', 'Titre', 'Texte']);
  const art = /^\s*art(?:icle)?\s+(\d+(?:\.\d+)*(?:\s*(?:bis|ter))?)\s*[–—:-]\s*(.*)$/i, ann = /^\s*annexe\s+(\d+)\s*(.*)$/i;
  Object.keys(EXTRA.REFS).forEach(src => {
    if (!EXTRA.REFS[src]) return;
    let cur = null; const rows = [];
    DocumentApp.openById(EXTRA.REFS[src]).getBody().getText().split('\n').forEach(line => {
      const a = line.match(art), n = a ? null : line.match(ann), m = a || n;
      if (m) { cur = [src + (a ? ' ' : ' Annexe ') + m[1].replace(/\s+/g, ' '), m[2].trim(), []]; rows.push(cur); }
      else if (cur && line.trim()) cur[2].push(line.trim());
    });
    rows.forEach(r => s.appendRow([r[0], r[1], r[2].join('\n').slice(0, 45000)]));
  });
}

// Gemini (palier gratuit : les données envoyées peuvent servir à améliorer les produits Google => on anonymise).
function gem(model, system, user) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Clé GEMINI_API_KEY manquante (Propriétés du script)');
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: [{ role: 'user', parts: [{ text: user }] }],
      generationConfig: { temperature: 0.2, responseMimeType: 'application/json' }
    })
  });
  const j = JSON.parse(r.getContentText());
  if (j.error) throw new Error('IA (' + model + ') : ' + j.error.message);
  const c = j.candidates && j.candidates[0] && j.candidates[0].content;
  const t = c && c.parts ? c.parts.map(p => p.text || '').join('') : '';
  if (!t) throw new Error('Réponse IA vide (contenu bloqué ?)');
  return JSON.parse(t.replace(/^\s*```json|```\s*$/g, '').trim());
}

// Remplace noms et club par des marqueurs [P1]… avant envoi, et les rétablit dans le texte corrigé.
function anonymizer(names) {
  const terms = [];
  names.forEach(n => { n = String(n || '').replace(/^Copie au club (de |du |des |de l’|d’)?/i, '').trim(); if (n.length > 2) { terms.push(n); n.split(/\s+/).forEach(w => { if (w.length > 2) terms.push(w); }); } });
  const uniq = terms.filter((t, i) => terms.indexOf(t) === i).sort((a, b) => b.length - a.length);
  const esc = x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return {
    inn: t => uniq.reduce((s, w, i) => s.replace(new RegExp(esc(w), 'gi'), '[P' + (i + 1) + ']'), String(t)),
    out: t => uniq.reduce((s, w, i) => s.split('[P' + (i + 1) + ']').join(w), String(t))
  };
}

function ia(d) {
  const refs = sh('Références').getDataRange().getValues().slice(1).filter(r => r[0] && r[2]);
  if (!refs.length) throw new Error('Onglet « Références » vide : renseignez EXTRA.REFS puis lancez importerRefs()');
  const A = anonymizer(d.names || []), ctx = A.inn(JSON.stringify(d.ctx)), text = A.inn(d.text);

  // Appel 1 : quels articles consulter ?
  const pick = gem(EXTRA.MODEL_ROUTE,
    'Tu aides un Pôle Arbitrage de football. À partir d\'un INDEX d\'articles (règlement intérieur « RI », Statut), du contexte et du projet de courrier, liste au plus 8 références pertinentes à consulter pour contrôler la conformité de la décision. Réponds uniquement en JSON : {"refs":["RI 3.30","Statut 39"]} en recopiant les références exactement comme dans l\'index.',
    'INDEX :\n' + refs.map(r => r[0] + ' — ' + r[1]).join('\n') + '\n\nCONTEXTE :\n' + ctx + '\n\nCOURRIER :\n' + text);
  const want = (pick.refs || []).concat(EXTRA.ALWAYS).map(x => String(x).trim());
  const used = refs.filter(r => want.indexOf(String(r[0]).trim()) >= 0).slice(0, 12);

  // Appel 2 : correction + conformité, sur ces seuls articles.
  const sys = 'Tu assistes le Pôle Arbitrage d\'un District de football français. Tâche 1 : corrige uniquement orthographe, grammaire, typographie et ponctuation du COURRIER, sans changer le sens, les dates, les chiffres, la structure en paragraphes (lignes vides) ni les marqueurs ** en début de paragraphe ; conserve tels quels les marqueurs [P1], [P2]… ' +
    'Tâche 2 : contrôle la conformité et les fragilités possibles de la décision : contradictoire respecté (information préalable, délai laissé, réponse recueillie), base réglementaire, cohérence avec le barème (récidive = doublement), motivation précise, mention des voies et délais de recours, vote et majorité, ton. ' +
    'Saison en cours : 2026/2027 ; le Statut fourni peut dater d\'une saison précédente, signale-le si un point en dépend. Ne cite que les articles des EXTRAITS fournis ; si un élément n\'y figure pas, dis-le ; ne garantis jamais qu\'une décision est inattaquable. ' +
    'Réponds uniquement par un objet JSON : {"texte_corrige":"...","corrections":["..."],"verdict":"conforme"|"à vérifier"|"risque","points":[{"gravite":"haute"|"moyenne"|"faible","point":"...","conseil":"..."}]}';
  const res = gem(EXTRA.MODEL_CHECK, sys,
    'EXTRAITS DES TEXTES DE RÉFÉRENCE :\n' + used.map(r => '### ' + r[0] + ' — ' + r[1] + '\n' + r[2]).join('\n\n') + '\n\nCONTEXTE DU DOSSIER :\n' + ctx + '\n\nCOURRIER :\n' + text);
  res.texte_corrige = A.out(res.texte_corrige || d.text);
  res.refs = used.map(r => r[0]);
  return res;
}
