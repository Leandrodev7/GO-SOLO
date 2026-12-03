/* Leitores locais: Papa Parse 5.5.4 (MIT) e SheetJS Community 0.20.3 (Apache-2.0), em vendor/. */
(() => {
  'use strict';

  const MAX_FILE_BYTES = 10 * 1024 * 1024;
  const MAX_DATA_ROWS = 25000;
  const MAX_COLUMNS = 100;

  const fileInput = document.getElementById('file-input');
  const compareInput = document.getElementById('compare-input');
  const statusLines = document.querySelectorAll('[data-file-status]');
  const reportContent = document.getElementById('relatorio-conteudo');
  const reportBody = reportContent.querySelector('tbody');
  const reportFile = reportContent.querySelector('.report__file');
  const reportCount = reportContent.querySelector('.report__count');
  const reportTime = reportContent.querySelector('.report__time');
  const reportBy = reportContent.querySelector('.report__by');
  const reportKey = document.getElementById('relatorio-chave');
  const reportSettled = document.getElementById('conferencia');
  const reportNote = document.getElementById('relatorio-nota');
  const fechoNota = document.getElementById('fecho-nota');
  const keyPick = document.getElementById('key-pick');
  const keySelect = document.getElementById('key-select');
  const focusBox = document.getElementById('foco');
  const focusIndex = document.getElementById('foco-indice');
  const focusPrevious = document.getElementById('foco-anterior');
  const focusNext = document.getElementById('foco-proximo');
  const proofFigure = document.getElementById('prova');
  const proofReason = document.getElementById('prova-motivo');
  const proofBody = document.getElementById('prova-corpo');
  const proofNote = document.getElementById('prova-nota');
  const proofTable = proofFigure.querySelector('.diff__table');

  let keyColumn = 0;
  let focused = null;
  let base = null;
  let compared = null;
  let findings = [];
  let readTime = '';

  const STOP = new Set(['sim', 'nao', 'ok', 'true', 'false', 'yes', 'no', 'x', 'xx']);
  const CATEGORY = /^(cidade|estado|uf|regiao|região|pais|país|status|situacao|situação|tipo|categoria|genero|gênero)$/i;
  const STATES = ['Pendente', 'Resolvido', 'Ignorado'];
  const STATE_CLASS = { Pendente: 'chip--wait', Resolvido: 'chip--done', Ignorado: 'chip--ignored' };
  const GROUPS = [
    { status: 'Pendente', label: 'Pendentes' },
    { status: 'Resolvido', label: 'Resolvidos' },
    { status: 'Ignorado', label: 'Ignorados' }
  ];

  const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;
  const setStatus = (text) => statusLines.forEach((line) => { line.textContent = text; });
  const isPhoneColumn = (header) => /telefone|fone|celular|phone|tel/i.test(header);
  const compareValue = (raw, header) => isPhoneColumn(header)
    ? String(raw || '').replace(/\D/g, '')
    : normalize(raw);

  function decodeBytes(buffer) {
    const bytes = new Uint8Array(buffer);
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
      return new TextDecoder('utf-8').decode(bytes.subarray(3));
    }
    const utf8 = new TextDecoder('utf-8').decode(bytes);
    if (utf8.includes('\uFFFD')) {
      try { return new TextDecoder('windows-1252').decode(bytes); } catch (_) { /* mantém utf-8 */ }
    }
    return utf8;
  }

  function toTable(matrix, name) {
    const clean = matrix
      .map((row) => Array.isArray(row) ? row.map((cell) => cell == null ? '' : String(cell).trim()) : [])
      .filter((row) => row.some((cell) => cell !== ''));
    if (!clean.length) throw new Error('vazio');
    if (clean.length - 1 > MAX_DATA_ROWS) throw new Error('limite-linhas');
    if (clean[0].length > MAX_COLUMNS) throw new Error('limite-colunas');

    const seen = new Map();
    const headers = clean[0].map((header, index) => {
      const label = header || `Coluna ${index + 1}`;
      const key = label.toLowerCase();
      const count = seen.get(key) || 0;
      seen.set(key, count + 1);
      return count ? `${label} (${count + 1})` : label;
    });

    const rows = clean.slice(1).map((cells, index) => ({
      line: index + 2,
      cells: headers.map((_, column) => cells[column] == null ? '' : String(cells[column]).trim())
    }));
    if (!rows.length) throw new Error('sem linhas');
    return { name, headers, rows };
  }

  function readFile(file) {
    return new Promise((resolve, reject) => {
      if (!file || file.size > MAX_FILE_BYTES) {
        reject(new Error('limite-tamanho'));
        return;
      }

      const reader = new FileReader();
      reader.onerror = () => reject(new Error('leitura'));
      reader.onload = () => {
        try {
          const ext = (file.name.split('.').pop() || '').toLowerCase();
          if (ext === 'xlsx' || ext === 'xls') {
            if (!window.XLSX) throw new Error('planilhas');
            const book = XLSX.read(new Uint8Array(reader.result), { type: 'array', cellDates: false });
            const sheet = book.Sheets[book.SheetNames[0]];
            const matrix = XLSX.utils.sheet_to_json(sheet, {
              header: 1, defval: '', blankrows: false, raw: false
            });
            return resolve(toTable(matrix, file.name));
          }
          if (ext !== 'csv' && ext !== 'txt') throw new Error('formato');
          if (!window.Papa) throw new Error('csv');
          const parsed = Papa.parse(decodeBytes(reader.result), { skipEmptyLines: 'greedy' });
          if (parsed.errors.length && !parsed.data.length) throw new Error('csv');
          return resolve(toTable(parsed.data, file.name));
        } catch (error) {
          reject(error);
        }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  function normalize(value) {
    return String(value)
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^\p{L}\p{N}@._-]+/gu, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function formatLines(lines) {
    const unique = [...new Set(lines)].sort((a, b) => a - b);
    if (!unique.length) return '—';
    if (unique.length <= 6) return unique.join(', ');
    return `${unique.slice(0, 5).join(', ')} e mais ${unique.length - 5}`;
  }

  function analyze(table) {
    const out = [];
    const where = `${table.name} · `;

    table.headers.forEach((header, column) => {
      if (CATEGORY.test(header.trim())) return;
      const isEmail = /e-?mail|mail/i.test(header);
      const isPhone = isPhoneColumn(header);
      const keyFor = (raw) => compareValue(raw, header);
      const filled = table.rows.filter((row) => row.cells[column]);
      const distinct = new Set(filled.map((row) => keyFor(row.cells[column]))).size;
      if (filled.length && !isEmail && !isPhone && distinct / filled.length < 0.5) return;

      const groups = new Map();
      table.rows.forEach((row) => {
        const raw = row.cells[column];
        if (!raw) return;
        const key = keyFor(raw);
        if (!key || key.length < (isPhone ? 8 : 3) || STOP.has(key)) return;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(row);
      });

      groups.forEach((group) => {
        if (group.length < 2) return;
        const firstRow = normalize(group[0].cells.join('|'));
        if (group.every((row) => normalize(row.cells.join('|')) === firstRow)) return;
        const variants = [...new Set(group.map((row) => row.cells[column]))];
        const moreVariants = variants.length > 3 ? ` e mais ${variants.length - 3}` : '';
        const reason = variants.length > 1
          ? `Mesmo valor em ${plural(group.length, 'linha', 'linhas')}, com ${plural(variants.length, 'grafia', 'grafias')} diferentes.`
          : `Mesmo valor repetido em ${plural(group.length, 'linha', 'linhas')}.`;
        out.push({
          kind: 'Duplicidade provável',
          reason,
          evidence: `${where}${header}: ${variants.slice(0, 3).join(' · ')}${moreVariants} — linhas ${formatLines(group.map((row) => row.line))}`,
          status: 'Pendente',
          rank: 1,
          line: Math.min(...group.map((row) => row.line)),
          advice: isEmail
            ? 'Conferir se são a mesma pessoa antes de editar qualquer célula.'
            : 'Comparar os registros antes de decidir se são o mesmo item.',
          severity: 'Média',
          details: group.slice(0, 8).map((row) => ({ line: row.line, text: `${header}: ${row.cells[column]}` }))
        });
      });
    });

    table.headers.forEach((header, column) => {
      const empty = table.rows.filter((row) => !row.cells[column]);
      if (!empty.length) return;
      out.push({
        kind: 'Campo vazio',
        reason: `Coluna “${header}” sem valor em ${plural(empty.length, 'linha', 'linhas')}.`,
        evidence: `${where}Linhas ${formatLines(empty.map((row) => row.line))}`,
        status: 'Pendente',
        rank: 2,
        line: empty[0].line,
        advice: 'Preencher ou confirmar que o campo pode ficar em branco.',
        severity: 'Baixa',
        details: empty.slice(0, 8).map((row) => ({ line: row.line, text: `${header}: vazio` }))
      });
    });

    table.headers.forEach((header, column) => {
      if (!/telefone|fone|celular|phone|tel/i.test(header)) return;
      const bad = table.rows.filter((row) => {
        const raw = row.cells[column];
        if (!raw) return false;
        const digits = raw.replace(/\D/g, '');
        return digits.length < 8 || digits.length > 13 || /[A-Za-z]/.test(raw);
      });
      if (!bad.length) return;
      out.push({
        kind: 'Formato inconsistente',
        reason: `${plural(bad.length, 'valor', 'valores')} da coluna “${header}” ${bad.length === 1 ? 'não tem' : 'não têm'} forma de telefone.`,
        evidence: `${where}Linhas ${formatLines(bad.map((row) => row.line))}: ${bad.slice(0, 2).map((row) => row.cells[column]).join(' · ')}`,
        status: 'Pendente',
        rank: 3,
        line: bad[0].line,
        advice: 'Confirmar o número antes de corrigir ou preencher.',
        severity: 'Média',
        details: bad.slice(0, 8).map((row) => ({ line: row.line, text: `${header}: ${row.cells[column]}` }))
      });
    });

    table.headers.forEach((header, column) => {
      if (!/e-?mail|mail/i.test(header)) return;
      const bad = table.rows.filter((row) => row.cells[column] && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(row.cells[column]));
      if (!bad.length) return;
      out.push({
        kind: 'Formato inconsistente',
        reason: `${plural(bad.length, 'valor', 'valores')} da coluna “${header}” ${bad.length === 1 ? 'não tem' : 'não têm'} forma de e-mail.`,
        evidence: `${where}Linhas ${formatLines(bad.map((row) => row.line))}: ${bad.slice(0, 2).map((row) => row.cells[column]).join(' · ')}`,
        status: 'Pendente',
        rank: 3,
        line: bad[0].line,
        advice: 'Corrigir o endereço apenas depois de confirmar o valor correto.',
        severity: 'Média',
        details: bad.slice(0, 8).map((row) => ({ line: row.line, text: `${header}: ${row.cells[column]}` }))
      });
    });

    const rowsByValue = new Map();
    table.rows.forEach((row) => {
      const key = normalize(row.cells.join('|'));
      if (!key) return;
      if (!rowsByValue.has(key)) rowsByValue.set(key, []);
      rowsByValue.get(key).push(row);
    });
    rowsByValue.forEach((group) => {
      if (group.length < 2) return;
      out.push({
        kind: 'Linha repetida',
        reason: `Registro idêntico em ${plural(group.length, 'linha', 'linhas')}.`,
        evidence: `${where}Linhas ${formatLines(group.map((row) => row.line))}`,
        status: 'Pendente',
        rank: 1,
        line: group[0].line,
        advice: 'Verificar se a repetição é intencional antes de remover qualquer linha.',
        severity: 'Média',
        details: group.slice(0, 8).map((row) => ({ line: row.line, text: row.cells.join(' · ') }))
      });
    });

    return out.sort((a, b) => a.rank - b.rank || a.line - b.line);
  }

  function populateKeySelect(table) {
    keySelect.replaceChildren();
    table.headers.forEach((header, index) => {
      const option = document.createElement('option');
      option.value = String(index);
      option.textContent = header;
      keySelect.appendChild(option);
    });
    keyColumn = 0;
    keySelect.value = '0';
    keyPick.hidden = table.headers.length < 2;
  }

  function compareTables(first, second, key = 0) {
    const out = [];
    const leftHeader = first.headers[key];
    const found = second.headers.indexOf(leftHeader);
    const secondKey = found >= 0 ? found : key;
    const rightHeader = second.headers[secondKey];
    const ref = (rows, table) => {
      const unique = [...new Set(rows.map((row) => row.line))];
      return `${table.name}, ${unique.length === 1 ? 'linha' : 'linhas'} ${formatLines(unique)}`;
    };
    const keyOf = (row) => compareValue(row.cells[key] || '', leftHeader);
    const keyOfSecond = (row) => compareValue(row.cells[secondKey] || '', rightHeader);
    const firstMap = new Map();
    const secondMap = new Map();
    const firstEmpty = first.rows.filter((row) => !keyOf(row));
    const secondEmpty = second.rows.filter((row) => !keyOfSecond(row));

    first.rows.forEach((row) => {
      const value = keyOf(row);
      if (value && !firstMap.has(value)) firstMap.set(value, row);
    });
    second.rows.forEach((row) => {
      const value = keyOfSecond(row);
      if (value && !secondMap.has(value)) secondMap.set(value, row);
    });

    const sources = [
      { table: first, header: leftHeader, column: key, getter: keyOf, empty: firstEmpty },
      { table: second, header: rightHeader, column: secondKey, getter: keyOfSecond, empty: secondEmpty }
    ];

    sources.forEach((source) => {
      const { table, header, column, getter, empty } = source;
      if (empty.length) {
        out.push({
          kind: 'Chave vazia',
          reason: `${plural(empty.length, 'linha', 'linhas')} de ${table.name} ${empty.length === 1 ? 'está' : 'estão'} sem valor na coluna “${header}”.`,
          evidence: `${table.name} · ${header}: vazio — linhas ${formatLines(empty.map((row) => row.line))}`,
          status: 'Pendente',
          rank: 0,
          line: empty[0].line,
          advice: 'Preencher a chave ou escolher outra coluna antes de comparar.',
          severity: 'Alta',
          details: empty.slice(0, 8).map((row) => ({ line: row.line, text: `${header}: vazio` }))
        });
      }
      const groups = new Map();
      table.rows.forEach((row) => {
        const value = getter(row);
        if (!value) return;
        if (!groups.has(value)) groups.set(value, []);
        groups.get(value).push(row);
      });
      const repeated = [...groups.entries()].filter(([, group]) => group.length > 1);
      if (!repeated.length) return;
      const lines = repeated.flatMap(([, group]) => group.map((row) => row.line));
      const samples = repeated.slice(0, 5).map(([, group]) => group[0].cells[column] || '—');
      out.push({
        kind: 'Chave repetida',
        reason: `${plural(repeated.length, 'chave', 'chaves')} ${repeated.length === 1 ? 'repetida' : 'repetidas'} em ${table.name}. A comparação usa apenas a primeira ocorrência de cada chave.`,
        evidence: `${table.name} · ${header}: ${samples.join(' · ')}${repeated.length > 5 ? ' …' : ''} — linhas ${formatLines(lines)}`,
        status: 'Pendente',
        rank: 0,
        line: lines[0],
        advice: 'Escolher uma coluna com valores únicos antes de comparar.',
        severity: 'Alta',
        details: repeated.slice(0, 8).flatMap(([, group]) => group.slice(0, 2).map((row) => ({
          line: row.line,
          text: `${header}: ${row.cells[column] || 'vazio'}`
        })))
      });
    });

    const onlyFirst = first.rows.filter((row) => keyOf(row) && !secondMap.has(keyOf(row)));
    const onlySecond = second.rows.filter((row) => keyOfSecond(row) && !firstMap.has(keyOfSecond(row)));
    const changed = [];

    const firstNorm = first.headers.map(normalize);
    const secondNorm = second.headers.map(normalize);
    const columnPairs = [];
    first.headers.forEach((header, index) => {
      const rightIndex = secondNorm.indexOf(firstNorm[index]);
      columnPairs.push({
        label: header,
        rightLabel: rightIndex >= 0 ? second.headers[rightIndex] : header,
        leftIndex: index,
        rightIndex
      });
    });
    second.headers.forEach((header, index) => {
      if (firstNorm.indexOf(secondNorm[index]) < 0) {
        columnPairs.push({ label: header, rightLabel: header, leftIndex: -1, rightIndex: index });
      }
    });

    firstMap.forEach((left, value) => {
      const right = secondMap.get(value);
      if (!right) return;
      const changes = [];
      columnPairs.forEach((pair) => {
        const before = pair.leftIndex < 0 ? '' : (left.cells[pair.leftIndex] || '');
        const after = pair.rightIndex < 0 ? '' : (right.cells[pair.rightIndex] || '');
        if (compareValue(before, pair.label) !== compareValue(after, pair.rightLabel)) {
          changes.push({ label: pair.label, before, after });
        }
      });
      if (changes.length) changed.push({ left, right, keyValue: left.cells[key] || value, changes });
    });

    if (onlyFirst.length) {
      out.push({
        kind: 'Divergência entre arquivos',
        reason: `${plural(onlyFirst.length, 'linha', 'linhas')} de ${first.name} ${onlyFirst.length === 1 ? 'não aparece' : 'não aparecem'} em ${second.name}.`,
        evidence: `Chave “${leftHeader}”: ${onlyFirst.slice(0, 3).map((row) => row.cells[key]).join(' · ')} — ${ref(onlyFirst, first)}`,
        status: 'Pendente',
        rank: 1,
        line: onlyFirst[0].line,
        advice: 'Conferir se a linha foi excluída ou se pertence a outra versão.',
        severity: 'Alta',
        details: onlyFirst.slice(0, 8).map((row) => ({ line: row.line, text: `${leftHeader}: ${row.cells[key] || 'vazio'}` }))
      });
    }
    if (onlySecond.length) {
      out.push({
        kind: 'Divergência entre arquivos',
        reason: `${plural(onlySecond.length, 'linha', 'linhas')} de ${second.name} ${onlySecond.length === 1 ? 'não aparece' : 'não aparecem'} em ${first.name}.`,
        evidence: `Chave “${rightHeader}”: ${onlySecond.slice(0, 3).map((row) => row.cells[secondKey]).join(' · ')} — ${ref(onlySecond, second)}`,
        status: 'Pendente',
        rank: 1,
        line: onlySecond[0].line,
        advice: 'Conferir se a linha foi excluída ou se pertence a outra versão.',
        severity: 'Alta',
        details: onlySecond.slice(0, 8).map((row) => ({ line: row.line, text: `${rightHeader}: ${row.cells[secondKey] || 'vazio'}` }))
      });
    }
    if (changed.length) {
      const columns = [...new Set(changed.flatMap((item) => item.changes.map((change) => change.label)))];
      const examples = changed.slice(0, 3).map((item) => {
        const lines = item.left.line === item.right.line
          ? `linha ${item.left.line}`
          : `linha ${item.left.line} → ${item.right.line}`;
        const values = item.changes.map((change) => `${change.label}: antes “${change.before || 'vazio'}”, depois “${change.after || 'vazio'}”`).join(' | ');
        return `${item.keyValue} · ${lines} · ${values}`;
      });
      const more = changed.length > 3 ? ` e mais ${changed.length - 3}` : '';
      out.push({
        kind: 'Valor alterado',
        reason: `${plural(changed.length, 'registro', 'registros')} com a mesma chave ${changed.length === 1 ? 'mudou' : 'mudaram'} de valor.`,
        evidence: `${first.name} → ${second.name}. Colunas: ${columns.slice(0, 4).join(', ')}${columns.length > 4 ? ' …' : ''}. ${examples.join(' | ')}${more}`,
        status: 'Pendente',
        rank: 2,
        line: changed[0].left.line,
        advice: 'Comparar as duas versões e validar qual valor está correto.',
        severity: 'Alta',
        details: changed.slice(0, 8).map((item) => {
          const lines = item.left.line === item.right.line
            ? String(item.left.line)
            : `${item.left.line} → ${item.right.line}`;
          return {
            line: lines,
            text: `${item.keyValue} · ${item.changes.map((change) => `${change.label}: antes “${change.before || 'vazio'}”, depois “${change.after || 'vazio'}”`).join(' | ')}`
          };
        })
      });
    }

    const matched = [...firstMap.keys()].filter((value) => secondMap.has(value));
    const changedKeys = new Set(changed.map((item) => keyOf(item.left)));
    const sameKeys = matched.filter((value) => !changedKeys.has(value));
    if (sameKeys.length && (onlyFirst.length || onlySecond.length || changed.length)) {
      out.push({
        kind: 'Registros iguais',
        reason: `${plural(sameKeys.length, 'registro', 'registros')} ${sameKeys.length === 1 ? 'permaneceu igual' : 'permaneceram iguais'} nas duas planilhas.`,
        evidence: `${first.name} → ${second.name}. Chave “${leftHeader}”: ${sameKeys.slice(0, 5).map((value) => firstMap.get(value).cells[key] || value).join(' · ')}${sameKeys.length > 5 ? ' …' : ''}`,
        status: 'Resolvido',
        rank: 4,
        line: 0,
        advice: 'Nenhuma ação necessária.',
        severity: 'Baixa',
        settled: true
      });
    }
    if (!onlyFirst.length && !onlySecond.length && !changed.length) {
      out.push({
        kind: 'Sem divergência',
        reason: `As duas planilhas têm as mesmas chaves na coluna “${leftHeader}” e os mesmos valores nas colunas comparáveis.`,
        evidence: `${plural(first.rows.length, 'linha', 'linhas')} em ${first.name} · ${plural(second.rows.length, 'linha', 'linhas')} em ${second.name}`,
        status: 'Resolvido',
        rank: 4,
        line: 0,
        advice: 'Nenhuma ação necessária.',
        severity: 'Baixa',
        settled: true
      });
    }
    return out;
  }

  function updateReviewCount() {
    const issues = findings.filter((item) => !item.settled);
    if (!issues.length) {
      reportBy.textContent = 'Sem pendências';
      return;
    }
    const pending = issues.filter((item) => item.status === 'Pendente').length;
    if (pending) {
      reportBy.textContent = `${pending} de ${issues.length} aguardando revisão`;
      return;
    }
    const resolved = issues.filter((item) => item.status === 'Resolvido').length;
    const ignored = issues.filter((item) => item.status === 'Ignorado').length;
    reportBy.textContent = `Nenhuma decisão pendente · ${plural(resolved, 'resolvido', 'resolvidos')} · ${plural(ignored, 'ignorado', 'ignorados')}`;
  }

  function renderSettled(items) {
    reportSettled.replaceChildren();
    if (!items.length) {
      reportSettled.hidden = true;
      return;
    }
    reportSettled.hidden = false;
    items.forEach((item) => {
      const title = document.createElement('p');
      title.className = 'report__settled-title';
      title.textContent = item.kind;
      const text = document.createElement('p');
      text.className = 'report__settled-text';
      text.textContent = item.reason;
      const evidence = document.createElement('p');
      evidence.className = 'report__settled-evidence';
      evidence.textContent = item.evidence;
      reportSettled.append(title, text, evidence);
    });
  }

  function appendFindingRow(finding, ordinal) {
    const row = document.createElement('tr');

    const head = document.createElement('th');
    head.scope = 'row';
    head.dataset.label = 'Achado';
    head.textContent = finding.kind;
    const level = { Alta: 'alta', Média: 'media', Baixa: 'baixa' }[finding.severity] || 'baixa';
    const severity = document.createElement('span');
    severity.className = `report__severity report__severity--${level}`;
    severity.textContent = `Gravidade: ${finding.severity}`;
    head.appendChild(severity);
    const evidence = document.createElement('span');
    evidence.className = 'report__evidence';
    evidence.textContent = finding.evidence;
    head.appendChild(evidence);

    const reason = document.createElement('td');
    reason.dataset.label = 'Motivo';
    reason.textContent = finding.reason;
    if (finding.advice) {
      reason.appendChild(document.createTextNode(' '));
      const advice = document.createElement('span');
      advice.className = 'report__advice';
      advice.textContent = `Recomendação: ${finding.advice}`;
      reason.appendChild(advice);
    }

    const situation = document.createElement('td');
    situation.dataset.label = 'Situação';
    const chip = document.createElement('button');
    chip.type = 'button';
    const applyChip = () => {
      chip.className = `chip ${STATE_CLASS[finding.status]}`;
      chip.textContent = finding.status;
      chip.setAttribute('aria-pressed', finding.status !== 'Pendente' ? 'true' : 'false');
      const next = STATES[(STATES.indexOf(finding.status) + 1) % STATES.length];
      chip.setAttribute('aria-label', `Marcar achado ${ordinal} como ${next.toLowerCase()}`);
    };
    applyChip();
    chip.addEventListener('click', () => {
      finding.status = STATES[(STATES.indexOf(finding.status) + 1) % STATES.length];
      applyChip();
      render();
    });
    situation.appendChild(chip);

    row.append(head, reason, situation);
    reportBody.appendChild(row);
  }

  function orderedFindings() {
    return findings.filter((item) => !item.settled);
  }

  function moveFocus(step) {
    const ordered = orderedFindings();
    const index = ordered.indexOf(focused);
    const next = index + step;
    if (index < 0 || next < 0 || next >= ordered.length) return;
    focused = ordered[next];
    render();
  }

  function renderProof(finding) {
    if (!base) return;
    proofFigure.hidden = false;
    const hasDetails = Boolean(finding && finding.details && finding.details.length);
    proofTable.hidden = !hasDetails;
    if (!hasDetails) {
      proofReason.textContent = 'Nenhum achado pendente nesta leitura.';
      proofBody.replaceChildren();
      proofNote.textContent = `Relatório gerado no navegador a partir de ${base.name}. Nada foi enviado.`;
      return;
    }
    proofReason.textContent = finding.reason;
    proofBody.replaceChildren();
    finding.details.forEach((detail) => {
      const row = document.createElement('tr');
      const head = document.createElement('th');
      head.scope = 'row';
      head.dataset.label = 'Linha';
      const line = document.createElement('span');
      line.className = 'measured';
      line.textContent = detail.line;
      head.appendChild(line);
      const cell = document.createElement('td');
      cell.dataset.label = 'No arquivo';
      cell.textContent = detail.text;
      row.append(head, cell);
      proofBody.appendChild(row);
    });
    proofNote.textContent = finding.evidence;
  }

  function render() {
    const issues = findings.filter((item) => !item.settled);
    const ordered = orderedFindings();
    if (!ordered.includes(focused)) focused = ordered[0] || null;
    const position = focused ? ordered.indexOf(focused) : -1;

    reportBody.replaceChildren();
    renderSettled(findings.filter((item) => item.settled));

    if (focused) {
      const group = GROUPS.find((item) => item.status === focused.status);
      const header = document.createElement('tr');
      header.className = 'report__group';
      const cell = document.createElement('th');
      cell.colSpan = 3;
      cell.scope = 'colgroup';
      cell.textContent = `${group.label} (${ordered.filter((item) => item.status === focused.status).length})`;
      header.appendChild(cell);
      reportBody.appendChild(header);
      appendFindingRow(focused, position + 1);
    }

    focusBox.hidden = !focused;
    if (focused) {
      focusIndex.textContent = `${position + 1} de ${ordered.length} · ${focused.status}`;
      focusPrevious.disabled = position === 0;
      focusNext.disabled = position === ordered.length - 1;
    }
    renderProof(focused);

    reportCount.textContent = issues.length
      ? plural(issues.length, 'achado', 'achados')
      : 'Nenhum achado';
    reportTime.textContent = readTime || new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    reportFile.textContent = compared ? `${base.name} + ${compared.name}` : base.name;
    reportKey.hidden = !compared;
    if (compared) {
      reportKey.textContent = `Chave: “${base.headers[keyColumn]}” · coluna ${keyColumn + 1} de ${base.headers.length}`;
    }
    reportContent.setAttribute('aria-label', 'Relatório gerado a partir do arquivo selecionado');

    const pair = compared ? ` Comparação com ${compared.name} pela coluna “${base.headers[keyColumn]}”.` : '';
    reportNote.textContent = `Relatório gerado no navegador a partir de ${base.name}. Nenhum arquivo foi enviado.${pair}`;
    fechoNota.textContent = `Relatório gerado no navegador a partir de ${base.name}.`;
    updateReviewCount();
  }

  function buildFindings() {
    if (!base) return [];
    if (!compared) return analyze(base);
    const audit = analyze(base);
    const comparison = compareTables(base, compared, keyColumn);
    const header = base.headers[keyColumn];
    const keyIssues = comparison.filter((item) =>
      (item.kind === 'Chave repetida' || item.kind === 'Chave vazia') &&
      item.evidence.startsWith(`${base.name} ·`));
    if (!keyIssues.length) {
      return [...audit, ...comparison].sort((a, b) => a.rank - b.rank || a.line - b.line);
    }
    const filtered = audit.filter((item) => !(
      (item.kind === 'Duplicidade provável' && item.evidence.includes(`${header}:`)) ||
      (item.kind === 'Campo vazio' && item.reason.includes(`“${header}”`))
    ));
    return [...filtered, ...comparison].sort((a, b) => a.rank - b.rank || a.line - b.line);
  }

  focusPrevious.addEventListener('click', () => moveFocus(-1));
  focusNext.addEventListener('click', () => moveFocus(1));

  document.querySelectorAll('[data-pick]').forEach((button) => {
    button.addEventListener('click', () => fileInput.click());
  });

  document.querySelectorAll('[data-compare]').forEach((button) => {
    button.addEventListener('click', () => {
      if (!base) {
        setStatus('Escolha primeiro o arquivo principal.');
        fileInput.click();
        return;
      }
      compareInput.click();
    });
  });

  fileInput.addEventListener('change', async () => {
    const file = fileInput.files && fileInput.files[0];
    if (!file) return;
    setStatus(`Lendo ${file.name} no navegador…`);
    try {
      base = await readFile(file);
      compared = null;
      readTime = new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
      populateKeySelect(base);
      findings = buildFindings();
      render();
      const lidas = base.rows.length === 1 ? 'lida' : 'lidas';
      setStatus(`Arquivo selecionado: ${base.name}. ${plural(base.rows.length, 'linha', 'linhas')} ${lidas} no navegador. Nada foi enviado.`);
    } catch (_) {
      setStatus(`Não foi possível ler ${file.name}. Use um CSV ou XLSX válido.`);
    }
  });

  compareInput.addEventListener('change', async () => {
    const file = compareInput.files && compareInput.files[0];
    if (!file) return;
    if (!base) {
      setStatus('Escolha primeiro o arquivo principal.');
      return;
    }
    setStatus(`Lendo ${file.name} para comparação…`);
    try {
      compared = await readFile(file);
      keyColumn = Number(keySelect.value) || 0;
      findings = buildFindings();
      render();
      setStatus(`Comparando ${base.name} com ${compared.name} pela coluna “${base.headers[keyColumn]}”. Nada foi enviado.`);
    } catch (_) {
      setStatus(`Não foi possível ler ${file.name} para comparação.`);
    }
  });

  keySelect.addEventListener('change', () => {
    keyColumn = Number(keySelect.value) || 0;
    if (!base || !compared) return;
    findings = buildFindings();
    render();
    setStatus(`Comparando ${base.name} com ${compared.name} pela coluna “${base.headers[keyColumn]}”. Nada foi enviado.`);
  });

  document.querySelectorAll('.nav-menu__panel a').forEach((link) => {
    link.addEventListener('click', () => {
      link.closest('details').removeAttribute('open');
    });
  });
})();
