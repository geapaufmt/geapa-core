// Canonical nominal rules. Core is the single semantic authority for formal
// names (givenNames/familyNames/fullName), nicknames, legacy preferredName, and
// everyday presentation. Never alters historical records or invents surnames.
function f4MemberNames_() {
  const C = f4Core_(), N = C.need;
  const PARTICLES = new Set([
    'de', 'da', 'do', 'dos', 'das', 'e', 'd',
    'del', 'della', 'di', 'du', 'van', 'von', 'la', 'las', 'los'
  ]);
  const AGNOMES = new Set([
    'filho', 'filha', 'junior', 'júnior', 'neto', 'neta',
    'sobrinho', 'sobrinha', 'segundo', 'terceiro'
  ]);
  const COMPOUND_PREFIXES = new Set([
    'sao', 'santa', 'santo', 'espirito', 'monte', 'castelo', 'vila',
    'boa', 'belo', 'rio', 'mato', 'porto', 'campo', 'ponta', 'nova', 'novo'
  ]);
  const CODE_RE = /^GEAPA-(?!000000$)([0-9]{6})$/i;

  function collapse(raw) {
    return typeof raw === 'string' ? raw.trim().replace(/\s+/g, ' ') : '';
  }

  function fold(raw) {
    return collapse(String(raw ?? ''))
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLocaleLowerCase('pt-BR');
  }

  function tokens(raw) {
    const s = collapse(raw);
    return s ? s.split(' ').filter(Boolean) : [];
  }

  function safeText(raw, max, required = true) {
    N(typeof raw === 'string' && raw.length <= max && !/[\x00-\x1f<>]/.test(raw), 'COMMAND_PAYLOAD_INVALID');
    const norm = collapse(raw);
    N(!required || norm.length > 0, 'COMMAND_PAYLOAD_INVALID');
    return norm;
  }

  function normalizePart(raw, max = 120, required = true) {
    return safeText(raw, max, required);
  }

  function normalizeNullablePart(raw, max = 120) {
    if (raw === null || raw === undefined) return '';
    return safeText(raw, max, false);
  }

  function composeFullName(givenNames, familyNames) {
    const given = normalizePart(givenNames, 120, true);
    const family = normalizeNullablePart(familyNames, 120);
    const full = family ? (given + ' ' + family) : given;
    N(full.length <= 180, 'COMMAND_PAYLOAD_INVALID');
    return full;
  }

  function validateStructured(givenNames, familyNames, displayName = null, code = 'M1_SCHEMA_INVALID') {
    const fail = () => { const e = new Error(code); e.code = code; throw e; };
    if (typeof givenNames !== 'string' || givenNames.length > 120 || /[\x00-\x1f<>]/.test(givenNames)) fail();
    const given = collapse(givenNames);
    if (!given || given !== givenNames) fail();
    let family = null;
    if (familyNames !== null && familyNames !== undefined) {
      if (typeof familyNames !== 'string' || familyNames.length > 120 || /[\x00-\x1f<>]/.test(familyNames)) fail();
      const famClean = collapse(familyNames);
      if (famClean !== familyNames) fail();
      family = famClean || null;
    }
    const fullName = family ? (given + ' ' + family) : given;
    if (fullName.length > 180) fail();
    if (displayName !== null && displayName !== undefined) {
      if (typeof displayName !== 'string' || displayName !== fullName) fail();
    }
    return { givenNames: given, familyNames: familyNames === '' ? '' : family, fullName };
  }

  function principalSurnameTokens(familyTokens) {
    if (!Array.isArray(familyTokens) || !familyTokens.length) return [];
    if (familyTokens.length === 1) return [familyTokens[0]];
    const lastIdx = familyTokens.length - 1;
    const lastFold = fold(familyTokens[lastIdx]);
    if (AGNOMES.has(lastFold)) {
      let base = lastIdx - 1;
      while (base > 0 && PARTICLES.has(fold(familyTokens[base]))) base--;
      if (base > 0 && COMPOUND_PREFIXES.has(fold(familyTokens[base - 1])) && fold(familyTokens[base - 1]) !== fold(familyTokens[base])) {
        return familyTokens.slice(base - 1, base + 1).concat(familyTokens[lastIdx]);
      }
      return [familyTokens[base], familyTokens[lastIdx]];
    }
    const prevFold = fold(familyTokens[lastIdx - 1]);
    if (COMPOUND_PREFIXES.has(prevFold) && prevFold !== lastFold) {
      return [familyTokens[lastIdx - 1], familyTokens[lastIdx]];
    }
    return [familyTokens[lastIdx]];
  }

  function legacyTailIndices(toks) {
    if (!toks.length) return [];
    const lastIdx = toks.length - 1;
    const lastFold = fold(toks[lastIdx]);
    if (toks.length >= 2 && AGNOMES.has(lastFold)) {
      let base = lastIdx - 1;
      while (base > 1 && PARTICLES.has(fold(toks[base]))) base--;
      if (base > 1 && COMPOUND_PREFIXES.has(fold(toks[base - 1])) && fold(toks[base - 1]) !== fold(toks[base])) {
        return [base - 1, base, lastIdx];
      }
      if (base > 0) return [base, lastIdx];
    }
    if (toks.length >= 2 && COMPOUND_PREFIXES.has(fold(toks[lastIdx - 1])) && fold(toks[lastIdx - 1]) !== lastFold) {
      return [lastIdx - 1, lastIdx];
    }
    return [lastIdx];
  }

  function everydayName(input) {
    const src = typeof input === 'string' ? { displayName: input } : (input || {});
    const social = collapse(src.socialName);
    if (social) {
      const sTokens = tokens(social);
      if (sTokens.length <= 2) return social;
      const tail = legacyTailIndices(sTokens);
      if (tail[0] === 0) return social;
      return [sTokens[0], ...tail.filter(i => i > 0).map(i => sTokens[i])].join(' ');
    }
    const nick = collapse(src.nickname);
    if (nick) return nick;
    const pref = collapse(src.preferredName);
    const given = collapse(src.givenNames);
    const family = collapse(src.familyNames);
    const full = collapse(src.fullName || src.displayName || src.displayLabel || (given ? (family ? given + ' ' + family : given) : ''));

    if (pref) {
      const pTokens = tokens(pref);
      if (pTokens.length >= 2) return pref;
      if (given) {
        const tailWords = principalSurnameTokens(tokens(family)).filter(w => fold(w) !== fold(pref));
        return tailWords.length ? pref + ' ' + tailWords.join(' ') : pref;
      }
      const fTokens = tokens(full);
      if (!fTokens.length) return pref;
      const tail = legacyTailIndices(fTokens);
      const tailWords = tail.map(i => fTokens[i]).filter(w => fold(w) !== fold(pref));
      return tailWords.length ? pref + ' ' + tailWords.join(' ') : pref;
    }

    if (given) {
      const gTokens = tokens(given);
      const fTokens = tokens(family);
      if (!fTokens.length) return given;
      const pSurname = principalSurnameTokens(fTokens);
      const out = [gTokens[0]];
      for (const w of pSurname) {
        if (fold(w) !== fold(gTokens[0]) || out.length > 1) out.push(w);
      }
      return out.join(' ');
    }

    const fTokens = tokens(full);
    if (!fTokens.length) return '';
    if (fTokens.length === 1) return fTokens[0];
    const tail = legacyTailIndices(fTokens);
    if (tail[0] === 0) return full;
    return [fTokens[0], ...tail.filter(i => i > 0).map(i => fTokens[i])].join(' ');
  }

  function greetingName(input) {
    const src = typeof input === 'string' ? { displayName: input } : (input || {});
    const social = collapse(src.socialName);
    if (social) return tokens(social)[0] || social;
    const nick = collapse(src.nickname);
    if (nick) return nick;
    const pref = collapse(src.preferredName);
    if (pref) return pref;
    const given = collapse(src.givenNames);
    if (given) return tokens(given)[0] || '';
    const full = collapse(src.fullName || src.displayName || src.displayLabel);
    return tokens(full)[0] || '';
  }

  function formatCode(raw) {
    const m = CODE_RE.exec(collapse(raw).toUpperCase());
    return m ? 'GEAPA-' + m[1] : null;
  }

  function expandStructuredParts(givenTokens, familyTokens, step, fullFallback, firstOverride) {
    const fToks = Array.isArray(familyTokens) ? familyTokens : [];
    const baseTail = principalSurnameTokens(fToks);
    const famRest = fToks.slice(0, Math.max(0, fToks.length - baseTail.length));
    const nonParticleMiddles = [];
    if (!firstOverride) {
      for (let i = 1; i < givenTokens.length; i++) {
        if (!PARTICLES.has(fold(givenTokens[i]))) nonParticleMiddles.push({ part: 'G', idx: i });
      }
    }
    for (let i = 0; i < famRest.length; i++) {
      if (!PARTICLES.has(fold(famRest[i]))) nonParticleMiddles.push({ part: 'F', idx: i });
    }
    const take = Math.min(step, nonParticleMiddles.length);
    if (take < step) return fullFallback || null;
    const gSet = firstOverride ? new Set() : new Set([0]);
    const fSet = new Set();
    for (let j = fToks.length - baseTail.length; j < fToks.length; j++) fSet.add(j);
    const chosen = nonParticleMiddles.slice(nonParticleMiddles.length - take);
    for (const item of chosen) {
      if (item.part === 'G') {
        gSet.add(item.idx);
        if (item.idx - 1 > 0 && PARTICLES.has(fold(givenTokens[item.idx - 1]))) gSet.add(item.idx - 1);
      } else {
        fSet.add(item.idx);
        if (item.idx - 1 >= 0 && PARTICLES.has(fold(fToks[item.idx - 1]))) fSet.add(item.idx - 1);
      }
    }
    if (fToks.length > baseTail.length && fSet.size > baseTail.length && PARTICLES.has(fold(fToks[fToks.length - baseTail.length - 1]))) {
      fSet.add(fToks.length - baseTail.length - 1);
    }
    const gStr = firstOverride ? firstOverride : [...gSet].sort((a, b) => a - b).map(i => givenTokens[i]).join(' ');
    const fStr = [...fSet].sort((a, b) => a - b).map(i => fToks[i]).join(' ');
    return fStr ? (gStr + ' ' + fStr) : gStr;
  }

  function expandLegacyFull(toks, step, fullFallback) {
    if (!toks.length) return '';
    const tail = legacyTailIndices(toks);
    const tailStart = tail[0] ?? toks.length - 1;
    const middles = [];
    for (let i = 1; i < tailStart; i++) {
      if (!PARTICLES.has(fold(toks[i]))) middles.push(i);
    }
    if (step > middles.length) return fullFallback || null;
    const chosen = new Set([0, ...tail]);
    for (let k = middles.length - step; k < middles.length; k++) {
      const idx = middles[k];
      chosen.add(idx);
      if (idx - 1 > 0 && PARTICLES.has(fold(toks[idx - 1]))) chosen.add(idx - 1);
    }
    if (tailStart - 1 > 0 && step > 0 && PARTICLES.has(fold(toks[tailStart - 1]))) chosen.add(tailStart - 1);
    return [...chosen].sort((a, b) => a - b).map(i => toks[i]).join(' ');
  }

  function expandedCandidate(s, step) {
    if (step <= 0) return s.baseLabel;
    // Social name homonyms may only expand within socialName tokens, never into civil given/family names.
    if (s.mode === 'social') {
      return expandLegacyFull(tokens(s.social), step, s.social);
    }
    // Nickname homonyms may append at most principal surname token(s), never civil givenNames/fullName.
    if (s.mode === 'nickname') {
      if (step === 1) {
        const famToks = s.family !== null ? tokens(s.family) : (tokens(s.full).length >= 2 ? legacyTailIndices(tokens(s.full)).map(i => tokens(s.full)[i]) : []);
        const pSurn = principalSurnameTokens(famToks);
        if (pSurn.length) return s.nickname + ' (' + pSurn.join(' ') + ')';
      }
      return null;
    }
    // Preferred name homonyms expand only declared surname tokens (when single-token), never civil givenNames/fullName.
    if (s.mode === 'preferred') {
      if (s.singlePref && s.family !== null) {
        const fToks = tokens(s.family);
        const maxPref = fToks.length ? (s.singlePref + ' ' + s.family) : s.singlePref;
        return expandStructuredParts([], fToks, step, maxPref, s.singlePref);
      }
      return null;
    }
    if (s.mode !== 'formal') return null;
    if (s.given && s.family !== null) {
      return expandStructuredParts(tokens(s.given), tokens(s.family), step, s.full, null);
    }
    return expandLegacyFull(tokens(s.full), step, s.full);
  }

  function disambiguateEverydayNames(items, options = {}) {
    const admin = options.admin === true;
    const allowTech = options.allowTechnicalIdFallback === true;
    const states = (items || []).map((item, idx) => {
      const src = typeof item === 'string' ? { displayName: item } : (item || {});
      const given = collapse(src.givenNames);
      const family = src.familyNames === null ? '' : collapse(src.familyNames);
      const full = collapse(src.fullName || src.displayName || src.displayLabel || (given ? (family ? given + ' ' + family : given) : ''));
      const nick = collapse(src.nickname);
      const pref = collapse(src.preferredName);
      const social = collapse(src.socialName);
      const mode = social ? 'social' : nick ? 'nickname' : pref ? 'preferred' : 'formal';
      const baseLabel = everydayName(src);
      return {
        key: collapse(src.idPessoa || src.id) || '__row_' + idx,
        id: collapse(src.idPessoa || src.id),
        code: formatCode(src.institutionalCode),
        mode,
        given,
        family: given ? family : null,
        full,
        social,
        nickname: nick,
        singlePref: mode === 'preferred' && tokens(pref).length === 1 ? pref : '',
        baseLabel,
        label: baseLabel,
        step: 0,
        exhausted: false
      };
    });

    for (let round = 0; round < 12; round++) {
      const groups = new Map();
      for (const s of states) {
        const fk = fold(s.label);
        if (!fk) continue;
        if (!groups.has(fk)) groups.set(fk, new Set());
        groups.get(fk).add(s.key);
      }
      let changed = false;
      for (const s of states) {
        const fk = fold(s.label);
        if (!fk || (groups.get(fk)?.size || 0) <= 1 || s.exhausted) continue;
        const nextStep = s.step + 1;
        const candidate = expandedCandidate(s, nextStep);
        if (candidate && fold(candidate) !== fold(s.label)) {
          s.step = nextStep;
          s.label = candidate;
          changed = true;
        } else if (s.mode === 'formal' && s.full && fold(s.label) !== fold(s.full)) {
          s.label = s.full;
          s.exhausted = true;
          changed = true;
        } else {
          s.exhausted = true;
        }
      }
      if (!changed) break;
    }

    const finalGroups = new Map();
    for (const s of states) {
      const fk = fold(s.label);
      if (!fk) continue;
      if (!finalGroups.has(fk)) finalGroups.set(fk, new Set());
      finalGroups.get(fk).add(s.key);
    }

    return states.map(s => {
      const fk = fold(s.label);
      if (fk && (finalGroups.get(fk)?.size || 0) > 1) {
        if (s.code) return s.label + ' · ' + s.code;
        if ((admin || allowTech) && s.id) return s.label + ' · ' + s.id;
      }
      return s.label;
    });
  }

  function adminOptionLabel(fullName, institutionalCode) {
    const name = collapse(fullName) || 'Pessoa não identificada';
    const code = formatCode(institutionalCode);
    return code ? (name + ' · ' + code) : name;
  }

  function present(identity, privateProfile) {
    const id = identity || {};
    const priv = privateProfile || {};
    const givenNames = collapse(id.givenNames) || null;
    const familyNames = Object.hasOwn(id, 'familyNames') ? (id.familyNames === null ? null : collapse(id.familyNames) || null) : null;
    const fullName = givenNames ? (familyNames ? givenNames + ' ' + familyNames : givenNames) : collapse(id.displayName);
    const nickname = collapse(priv.nickname) || null;
    const preferredName = collapse(priv.preferredName) || null;
    const socialName = collapse(priv.socialName) || null;
    const payload = { fullName, givenNames, familyNames, nickname, preferredName, socialName };
    return {
      fullName,
      ...(givenNames ? { givenNames } : {}),
      ...(Object.hasOwn(id, 'familyNames') ? { familyNames } : {}),
      ...(nickname ? { nickname } : {}),
      ...(preferredName ? { preferredName } : {}),
      ...(socialName ? { socialName } : {}),
      everydayName: everydayName(payload),
      greetingName: greetingName(payload)
    };
  }

  return Object.freeze({
    PARTICLES,
    AGNOMES,
    COMPOUND_PREFIXES,
    collapse,
    fold,
    tokens,
    normalizePart,
    normalizeNullablePart,
    composeFullName,
    validateStructured,
    principalSurnameTokens,
    everydayName,
    greetingName,
    disambiguateEverydayNames,
    adminOptionLabel,
    present
  });
}
