/*
 * core.js : lecture d'un export Panoptès (.xlsx) et calculs des indicateurs.
 * Fonctions pures, sans DOM. Fonctionne dans le navigateur (global IndicCore)
 * et sous Node (module.exports). Aucune dépendance.
 */
(function (root) {
  'use strict';

  const NOT_XLSX = 'Ce fichier n\'est pas un classeur Excel (.xlsx) lisible.';
  const TYPES = ['E', 'S', 'T'];
  const TRANCHES = ['07h-10h', '10h-15h', '15h-18h', 'Hors tranches', 'Sans heure'];
  const MOIS_NOMS = ['janvier', 'fevrier', 'mars', 'avril', 'mai', 'juin',
    'juillet', 'aout', 'septembre', 'octobre', 'novembre', 'decembre'];
  const FICHE = {
    E: ['livre', 'refuse'],
    S: ['expedie', 'cloture', 'retourne'],
    T: ['livre', 'cloture']
  };
  // Statuts en attente, exprimés en forme normalisée (sans accents, minuscules).
  const EN_ATTENTE = ['a receptionner', 'a valider', 'a imprimer', 'en cours',
    'a traiter', 'a controler', 'a dispatcher', 'reception partielle'];
  const NON_RENSEIGNE = 'Non renseigné';
  const utf8 = new TextDecoder('utf-8');

  function norm(s) {
    return String(s == null ? '' : s)
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .replace(/\s+/g, ' ').trim().toLowerCase();
  }

  /* ---------- ZIP ---------- */

  function toBytes(input) {
    if (input instanceof Uint8Array) return input;
    if (input instanceof ArrayBuffer) return new Uint8Array(input);
    if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
    throw new Error('Entrée de lecture non valide.');
  }

  async function inflateRaw(data) {
    if (typeof DecompressionStream !== 'function') {
      throw new Error('Ce navigateur ne sait pas décompresser les fichiers .xlsx.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    const [buf] = await Promise.all([
      new Response(ds.readable).arrayBuffer(),
      writer.write(data).then(() => writer.close())
    ]);
    return new Uint8Array(buf);
  }

  async function readZip(input) {
    const bytes = toBytes(input);
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const u16 = (o) => dv.getUint16(o, true);
    const u32 = (o) => dv.getUint32(o, true);

    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 65535); i--) {
      if (u32(i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error(NOT_XLSX);

    const count = u16(eocd + 10);
    let p = u32(eocd + 16);
    const entries = new Map();
    for (let k = 0; k < count; k++) {
      if (u32(p) !== 0x02014b50) throw new Error(NOT_XLSX);
      const method = u16(p + 10);
      const csize = u32(p + 20);
      const nlen = u16(p + 28);
      const xlen = u16(p + 30);
      const clen = u16(p + 32);
      const localOff = u32(p + 42);
      const name = utf8.decode(bytes.subarray(p + 46, p + 46 + nlen));
      entries.set(name, { method, csize, localOff });
      p += 46 + nlen + xlen + clen;
    }

    async function read(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lp = e.localOff;
      if (u32(lp) !== 0x04034b50) throw new Error(NOT_XLSX);
      const start = lp + 30 + u16(lp + 26) + u16(lp + 28);
      const data = bytes.subarray(start, start + e.csize);
      if (e.method === 0) return data;
      if (e.method === 8) return inflateRaw(data);
      throw new Error('Méthode de compression non prise en charge dans ce fichier.');
    }

    return {
      names: () => Array.from(entries.keys()),
      read,
      text: async (name) => {
        const d = await read(name);
        return d ? utf8.decode(d) : null;
      }
    };
  }

  /* ---------- XML (analyse par expressions régulières) ---------- */

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

  function unescapeXml(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, function (m, e) {
      if (e.charAt(0) === '#') {
        const code = e.charAt(1) === 'x'
          ? parseInt(e.slice(2), 16)
          : parseInt(e.slice(1), 10);
        return String.fromCodePoint(code);
      }
      return ENT[e];
    });
  }

  function attr(s, name) {
    const m = new RegExp('(?:^|\\s)' + name + '="([^"]*)"').exec(s);
    return m ? unescapeXml(m[1]) : null;
  }

  function textRuns(inner) {
    let txt = '';
    const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let m;
    while ((m = re.exec(inner))) txt += unescapeXml(m[1]);
    return txt;
  }

  function parseSharedStrings(xml) {
    const out = [];
    const re = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    let m;
    while ((m = re.exec(xml))) out.push(textRuns(m[1]));
    return out;
  }

  function cellValue(t, inner, sst) {
    if (t === 'inlineStr') {
      const is = /<is>([\s\S]*?)<\/is>/.exec(inner);
      return is ? textRuns(is[1]) : undefined;
    }
    const vm = /<v>([\s\S]*?)<\/v>/.exec(inner);
    if (!vm) return undefined;
    const raw = unescapeXml(vm[1]);
    if (t === 's') return sst[parseInt(raw, 10)];
    if (t === 'str') return raw.trim() === '' ? undefined : raw;
    if (t === 'e') return undefined;
    if (raw.trim() === '') return undefined;
    const n = Number(raw);
    return Number.isFinite(n) ? n : raw;
  }

  // Retourne une Map : numéro de ligne -> { A: valeur, B: valeur, ... }
  function parseSheet(xml, sst) {
    const rows = new Map();
    const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let m;
    while ((m = re.exec(xml))) {
      const ref = attr(m[1], 'r');
      const rm = ref ? /^([A-Z]+)(\d+)$/.exec(ref) : null;
      if (!rm) continue;
      const value = cellValue(attr(m[1], 't'), m[2] || '', sst);
      if (value === undefined) continue;
      const rowNum = parseInt(rm[2], 10);
      if (!rows.has(rowNum)) rows.set(rowNum, {});
      rows.get(rowNum)[rm[1]] = value;
    }
    return rows;
  }

  /* ---------- Lecture du classeur ---------- */

  function monthOf(nomFeuille) {
    const key = norm(nomFeuille).split(' ')[0];
    const idx = MOIS_NOMS.indexOf(key);
    return idx >= 0 ? idx + 1 : null;
  }

  function cellStr(v) {
    if (v === undefined || v === null) return '';
    return String(v);
  }

  function parseHeure(v) {
    if (typeof v === 'number') {
      if (!Number.isFinite(v)) return null;
      return v - Math.floor(v);
    }
    if (typeof v === 'string') {
      const m = /^\s*(\d{1,2})\s*[:h]\s*(\d{2})/.exec(v);
      if (!m) return null;
      const hh = Number(m[1]);
      const mm = Number(m[2]);
      if (hh > 23 || mm > 59) return null;
      return (hh * 60 + mm) / 1440;
    }
    return null;
  }

  async function readWorkbook(input) {
    const zip = await readZip(input);
    const wbXml = await zip.text('xl/workbook.xml');
    if (!wbXml) throw new Error(NOT_XLSX);
    const relsXml = (await zip.text('xl/_rels/workbook.xml.rels')) || '';
    const sstXml = await zip.text('xl/sharedStrings.xml');
    const sst = sstXml ? parseSharedStrings(sstXml) : [];

    const rels = {};
    (relsXml.match(/<Relationship\b[^>]*\/?>/g) || []).forEach(function (el) {
      const id = attr(el, 'Id');
      const target = attr(el, 'Target');
      if (!id || !target) return;
      rels[id] = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target;
    });

    const sheetEls = wbXml.match(/<sheet\b[^>]*\/?>/g) || [];
    const feuilles = [];
    const feuillesIgnorees = [];
    const all = [];

    for (const el of sheetEls) {
      const nom = attr(el, 'name') || '';
      const mois = monthOf(nom);
      if (mois === null) { feuillesIgnorees.push(nom); continue; }
      const path = rels[attr(el, 'r:id')];
      const xml = path ? await zip.text(path) : null;
      const sheetRows = xml ? parseSheet(xml, sst) : new Map();
      let lignes = 0;
      Array.from(sheetRows.keys()).sort(function (a, b) { return a - b; }).forEach(function (rn) {
        const c = sheetRows.get(rn);
        const num = cellStr(c.A).replace(/\s+/g, '');
        const tf = cellStr(c.D).trim();
        if (!num || TYPES.indexOf(tf) < 0) return;
        lignes++;
        all.push({
          mois: mois,
          num: num,
          heure: parseHeure(c.C),
          tf: tf,
          direction: cellStr(c.F).trim(),
          marchandise: cellStr(c.H).trim() || NON_RENSEIGNE,
          quantite: cellStr(c.I).trim(),
          statut: cellStr(c.K).replace(/\s+/g, ' ').trim()
        });
      });
      feuilles.push({ nom: nom, mois: mois, lignes: lignes });
    }

    const vus = new Set();
    const rows = [];
    all.forEach(function (r) {
      if (vus.has(r.num)) return;
      vus.add(r.num);
      rows.push(r);
    });

    const moisLus = Array.from(new Set(feuilles.filter(function (f) { return f.lignes > 0; })
      .map(function (f) { return f.mois; }))).sort(function (a, b) { return a - b; });

    return {
      lignesLues: all.length,
      doublons: all.length - rows.length,
      fluxUniques: rows.length,
      feuilles: feuilles,
      feuillesIgnorees: feuillesIgnorees,
      moisLus: moisLus,
      rows: rows
    };
  }

  /* ---------- Calculs ---------- */

  function factorOf(unite) {
    if (unite.indexOf('palette') === 0) return 1.5;
    if (unite.indexOf('colis') === 0) return 0.2;
    if (unite.indexOf('unite') === 0) return 0.2;
    if (unite.indexOf('remorque') === 0) return 6;
    return 0;
  }

  function volumeOf(quantite) {
    const s = norm(quantite);
    if (!s) return 0;
    const re = /(\d+(?:[.,]\d+)?)\s*([a-z]+)/g;
    let total = 0;
    let m;
    while ((m = re.exec(s))) {
      total += parseFloat(m[1].replace(',', '.')) * factorOf(m[2]);
    }
    return total;
  }

  function heureOf(frac) {
    if (frac === null || frac === undefined) return null;
    return Math.floor((Math.round(frac * 1440) % 1440) / 60);
  }

  function trancheOf(frac) {
    const h = heureOf(frac);
    if (h === null) return 'Sans heure';
    if (h >= 7 && h < 10) return '07h-10h';
    if (h >= 10 && h < 15) return '10h-15h';
    if (h >= 15 && h < 18) return '15h-18h';
    return 'Hors tranches';
  }

  function entityOf(direction) {
    const label = String(direction || '').trim().toUpperCase();
    if (!label) return { categorie: NON_RENSEIGNE, nom: NON_RENSEIGNE };
    const suffixe = '-DIRECTION';
    if (label.slice(-suffixe.length) === suffixe) {
      return {
        categorie: label.indexOf('D-') === 0 ? 'Département' : 'Direction',
        nom: label.slice(0, -suffixe.length).trim()
      };
    }
    return { categorie: 'Prestataire / concession', nom: label };
  }

  function compte(r, regle, s) {
    if (regle === 'fiche') return FICHE[r.tf].indexOf(s) >= 0;
    return s !== '' && EN_ATTENTE.indexOf(s) < 0;
  }

  function bucket() {
    return { n: { E: 0, S: 0, T: 0, total: 0 }, m3: { E: 0, S: 0, T: 0, total: 0 } };
  }

  function addRow(b, tf, vol) {
    b.n[tf] += 1;
    b.n.total += 1;
    b.m3[tf] += vol;
    b.m3.total += vol;
  }

  function sortByTotal(list) {
    return list.sort(function (a, b) {
      if (b.n.total !== a.n.total) return b.n.total - a.n.total;
      return a.nom.localeCompare(b.nom, 'fr');
    });
  }

  function compute(rows, opts) {
    const regle = (opts && opts.regle) || 'fiche';
    const mois = opts && opts.mois !== undefined && opts.mois !== null ? opts.mois : 'annee';
    if (regle !== 'fiche' && regle !== 'classeur') throw new Error('Règle de comptage inconnue.');
    const dansPeriode = function (r) { return mois === 'annee' || r.mois === mois; };

    const totaux = bucket();
    const parMois = [];
    for (let m = 1; m <= 12; m++) parMois.push(Object.assign({ mois: m }, bucket()));
    const tranches = TRANCHES.map(function (t) { return { tranche: t, n: { E: 0, S: 0, T: 0, total: 0 } }; });
    const marchandises = new Map();
    const entites = new Map();
    const caducs = [];
    let enAttente = 0;

    rows.forEach(function (r) {
      const s = norm(r.statut);
      if (EN_ATTENTE.indexOf(s) >= 0 && dansPeriode(r)) enAttente++;
      if (s === 'caduc' && dansPeriode(r)) {
        caducs.push({
          num: r.num,
          mois: r.mois,
          tf: r.tf,
          entite: entityOf(r.direction).nom,
          marchandise: r.marchandise
        });
      }
      if (!compte(r, regle, s)) return;

      const vol = volumeOf(r.quantite);
      addRow(parMois[r.mois - 1], r.tf, vol);
      if (!dansPeriode(r)) return;

      addRow(totaux, r.tf, vol);
      const tr = tranches[TRANCHES.indexOf(trancheOf(r.heure))];
      tr.n[r.tf] += 1;
      tr.n.total += 1;

      if (!marchandises.has(r.marchandise)) marchandises.set(r.marchandise, { nom: r.marchandise, b: bucket() });
      addRow(marchandises.get(r.marchandise).b, r.tf, vol);

      const e = entityOf(r.direction);
      const cle = e.categorie + '|' + e.nom;
      if (!entites.has(cle)) entites.set(cle, { categorie: e.categorie, nom: e.nom, b: bucket() });
      addRow(entites.get(cle).b, r.tf, vol);
    });

    const mapToList = function (map) {
      return Array.from(map.values()).map(function (x) {
        return Object.assign({ nom: x.nom, categorie: x.categorie }, x.b);
      });
    };

    return {
      regle: regle,
      mois: mois,
      totaux: totaux,
      parMois: parMois,
      tranches: tranches,
      marchandises: sortByTotal(mapToList(marchandises)),
      entites: sortByTotal(mapToList(entites)),
      enAttente: enAttente,
      caducs: { total: caducs.length, liste: caducs }
    };
  }

  const api = {
    readZip: readZip,
    readWorkbook: readWorkbook,
    compute: compute,
    volumeOf: volumeOf,
    trancheOf: trancheOf,
    entityOf: entityOf,
    norm: norm,
    TRANCHES: TRANCHES,
    EN_ATTENTE: EN_ATTENTE,
    FICHE: FICHE,
    MOIS_NOMS: MOIS_NOMS
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  } else {
    root.IndicCore = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
