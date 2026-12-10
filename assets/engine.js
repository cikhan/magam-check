/*!
 * 마감검산 엔진 (MagamCheck engine)
 * 지점·부서 제출 엑셀 → 양식 정규화 → 이중제출 최신본 채택 → 합계 항등 검산
 * 모든 계산은 브라우저(또는 Node) 안에서만 수행한다. 외부 전송 없음.
 */
(function (root) {
  'use strict';

  /* ────────────────────────────  기준 사전  ──────────────────────────── */

  // 열 이름 동의어. 순서가 우선순위다(앞에 있는 의미가 먼저 매칭된다).
  const SYNONYMS = {
    branch: ['지점명', '지점', '부서명', '부서', '매장명', '매장', '영업점', '영업소', '지사', '사업장', '센터명', '팀명'],
    month: ['귀속월', '마감월', '기준월', '정산월', '년월', '년월일', '월'],
    item: ['세부항목', '항목', '구분', '품목', '계정', '매출구분', '분류', '내역'],
    amount: ['매출액', '판매금액', '판매액', '공급가액', '공급가', '합계금액', '실적액', '실적', '매출금액', '매출', '금액'],
    count: ['판매건수', '건수', '수량', '주문수', '객수', '건'],
    note: ['비고', '특이사항', '메모', '참고', '사유'],
    submittedAt: ['제출일시', '제출일', '보고일시', '보고일', '작성일시', '작성일']
  };

  const TOTAL_RE = /^(합\s*계|총\s*계|총\s*합|계|total|grand\s*total)$/i;
  const SUBTOTAL_RE = /^(소\s*계|중간\s*합계|sub\s*total|subtotal)$/i;
  const META_ROW_RE = /^(작성|담당|제출|문의|연락|비고\s*:|※|·)/;

  /* ────────────────────────────  유틸  ──────────────────────────── */

  const norm = (v) => String(v == null ? '' : v).replace(/[\s\u00a0]+/g, '').toLowerCase();

  // "32,500,000원" / "₩1,200" / "(1,200)" / 32500000 → 숫자
  function parseMoney(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim();
    if (!s) return null;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/^-/.test(s)) { neg = true; s = s.slice(1); }
    s = s.replace(/[₩원,\s]/g, '').replace(/[^0-9.\-]/g, '');
    if (!s || s === '-') return null;
    const n = Number(s);
    if (!isFinite(n)) return null;
    return neg ? -n : n;
  }

  function parseCount(v) {
    const n = parseMoney(v);
    return n == null ? null : Math.round(n);
  }

  // 지점명 비교 키: 공백 제거, 뒤의 '점/지점/부서/팀' 제거
  function branchKey(name) {
    return norm(name).replace(/(지점|점|부서|팀|사업장)$/u, '');
  }

  function parseMonth(value) {
    if (value == null || value === '') return null;
    if (value instanceof Date && !isNaN(value)) {
      return value.getFullYear() + '-' + String(value.getMonth() + 1).padStart(2, '0');
    }
    const s = String(value);
    let m = s.match(/(20\d{2})\s*[-.\/년]\s*(\d{1,2})/);
    if (m) return m[1] + '-' + String(Number(m[2])).padStart(2, '0');
    m = s.match(/(20\d{2})(\d{2})/);
    if (m) return m[1] + '-' + m[2];
    return null;
  }

  function parseDateTime(value) {
    if (value == null || value === '') return null;
    if (value instanceof Date && !isNaN(value)) return value.getTime();
    const s = String(value).trim();
    let m = s.match(/(20\d{2})[-.\/년]\s*(\d{1,2})[-.\/월]\s*(\d{1,2})[일]?[\sT]*(\d{1,2})?:?(\d{2})?/);
    if (m) {
      return new Date(
        Number(m[1]), Number(m[2]) - 1, Number(m[3]),
        Number(m[4] || 0), Number(m[5] || 0)
      ).getTime();
    }
    const t = Date.parse(s);
    return isNaN(t) ? null : t;
  }

  // 파일명에서 지점명 찾기(명단 기준), 없으면 파일명 앞부분
  function branchFromFileName(fileName, roster) {
    const base = String(fileName || '').replace(/\.[^.]+$/, '');
    if (roster && roster.length) {
      const hit = roster.find((r) => norm(base).includes(norm(r)));
      if (hit) return hit;
      const keyHit = roster.find((r) => branchKey(base).includes(branchKey(r)));
      if (keyHit) return keyHit;
    }
    const part = base.split(/[_\-\s(（]/)[0];
    return part || base;
  }

  function monthFromFileName(fileName) {
    const base = String(fileName || '');
    let m = base.match(/(20\d{2})[-._년\s]?(\d{1,2})(?=[^\d]|$)/);
    if (m && Number(m[2]) >= 1 && Number(m[2]) <= 12) {
      return m[1] + '-' + String(Number(m[2])).padStart(2, '0');
    }
    return null;
  }

  function fmtWon(n) {
    if (n == null) return '-';
    return Number(n).toLocaleString('ko-KR') + '원';
  }

  /* ──────────────────────  머리글(헤더) 탐지  ────────────────────── */

  // 머리글 셀 정리: 괄호·단위·공백 제거 ("매출액(원)" → "매출액")
  const cleanHeaderCell = (v) => norm(v)
    .replace(/\(.*?\)/g, '')
    .replace(/\[.*?\]/g, '')
    .replace(/단위$|원$/u, '');

  function matchField(cell) {
    const n = cleanHeaderCell(cell);
    if (!n || n.length > 12) return null;
    for (const field of Object.keys(SYNONYMS)) {
      for (const syn of SYNONYMS[field]) {
        if (n === syn) return field;
      }
    }
    // "매출액원" 같은 잔여 표기: 접두 일치(길이 3 이내 차이)
    for (const field of Object.keys(SYNONYMS)) {
      for (const syn of SYNONYMS[field]) {
        if (n.length <= syn.length + 2 && n.startsWith(syn)) return field;
      }
    }
    return null;
  }

  function detectHeader(rows) {
    let best = null;
    const limit = Math.min(rows.length, 14);
    for (let i = 0; i < limit; i++) {
      const row = rows[i] || [];
      const map = {};
      row.forEach((cell, c) => {
        const field = matchField(cell);
        if (field && map[field] == null) map[field] = c;
      });
      // 구분/항목이 지점으로 잘못 잡히는 것 방지
      if (map.branch != null && map.item != null && map.branch === map.item) {
        delete map.branch;
      }
      const score = Object.keys(map).length + (map.amount != null ? 2 : 0);
      if (map.amount != null && score >= 3 && (!best || score > best.score)) {
        best = { index: i, map, score };
      }
    }
    return best;
  }

  /* ──────────────────────  파일 1개 파싱  ────────────────────── */

  function parseWorkbook(workbook, meta) {
    meta = meta || {};
    const fileName = meta.fileName || 'workbook.xlsx';
    const roster = meta.roster || [];
    const sheetNames = workbook.SheetNames || [];
    // 데이터가 가장 많은 시트 선택
    let sheetName = sheetNames[0];
    let sheet = workbook.Sheets[sheetName];
    let rows = toRows(sheet);
    for (const sn of sheetNames.slice(1)) {
      const r = toRows(workbook.Sheets[sn]);
      if (r.length > rows.length + 2) { sheetName = sn; sheet = workbook.Sheets[sn]; rows = r; }
    }

    const sub = {
      id: 'f' + (meta.seq || 0) + '-' + fileName,
      fileName,
      fileSize: meta.fileSize || null,
      lastModified: meta.lastModified || null,
      sheetName,
      sheetCount: sheetNames.length,
      submittedAt: null,
      branch: null,
      month: null,
      rows: [],
      reportedTotal: null,
      hasTotalRow: false,
      itemSum: 0,
      countSum: 0,
      diff: null,
      headerRow: null,
      columnMap: {},
      skipped: { preamble: 0, subtotal: 0, blank: 0, noAmount: 0 },
      notes: [],
      issues: [],
      adopted: false,
      excludedReason: null
    };

    const header = detectHeader(rows);
    if (!header) {
      sub.issues.push({
        level: 'error', type: '양식 인식 실패',
        message: '머리글(지점·항목·매출액·건수)을 찾지 못했습니다. 상단 제목행 형식과 열 이름을 확인해 주세요.'
      });
      sub.headerRow = null;
      // 지점·월은 파일명에서
      sub.branch = branchFromFileName(fileName, roster);
      sub.month = monthFromFileName(fileName) || meta.month || null;
      sub.submittedAt = meta.lastModified || Date.now();
      return sub;
    }

    sub.headerRow = header.index + 1;
    sub.columnMap = header.map;
    if (header.index > 0) {
      sub.skipped.preamble = header.index;
      sub.notes.push('머리글 위 제목·안내 ' + header.index + '개 행을 건너뛰었습니다.');
    }

    const need = [
      ['branch', '지점'], ['item', '항목'], ['amount', '매출액'], ['count', '건수']
    ];
    const mappedNames = Object.keys(header.map).map((k) => ({
      branch: '지점', item: '항목', amount: '매출액', count: '건수', note: '비고',
      month: '귀속월', submittedAt: '제출일시'
    }[k]));
    const missingCols = need.filter(([k]) => header.map[k] == null).map(([, label]) => label);
    if (missingCols.length) {
      sub.notes.push('인식한 열: ' + mappedNames.join(', ') + ' / 없는 열: ' + missingCols.join(', '));
      if (header.map.amount == null) {
        sub.issues.push({ level: 'error', type: '금액 열 없음', message: '매출액(또는 판매금액·공급가) 열을 찾지 못했습니다.' });
      }
    }

    // 원본 머리글 텍스트 → 정규화 열 이름 매핑 기록(다른 이름을 쓴 경우 경고)
    const rawHeader = rows[header.index] || [];
    const colPairs = Object.entries(header.map).map(([field, c]) => ({
      field, from: String(rawHeader[c] == null ? '' : rawHeader[c]).trim()
    }));
    const canonical = { branch: '지점', month: '귀속월', item: '항목', amount: '매출액', count: '건수', note: '비고', submittedAt: '제출일시' };
    const renamed = colPairs.filter((p) => canonical[p.field] && norm(p.from) !== norm(canonical[p.field]));
    if (renamed.length) {
      sub.notes.push('열 이름 자동 매핑: ' + renamed.map((p) => p.from + '→' + canonical[p.field]).join(', '));
    }

    let lastBranch = null;
    let lastMonth = null;
    let itemIndex = 0;

    for (let r = header.index + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const cell = (f) => (header.map[f] == null ? null : row[header.map[f]]);
      const itemText = String(cell('item') == null ? '' : cell('item')).trim();
      const branchCell = cell('branch');
      const monthCell = cell('month');
      const amountRaw = cell('amount');
      const countRaw = cell('count');
      const noteRaw = cell('note');
      const atRaw = cell('submittedAt');

      // 세로 병합 셀 채우기
      if (branchCell != null && String(branchCell).trim() !== '') lastBranch = String(branchCell).trim();
      if (monthCell != null && String(monthCell).trim() !== '') lastMonth = monthCell;
      if (atRaw) {
        const t = parseDateTime(atRaw);
        if (t && (!sub.submittedAt || t > sub.submittedAt)) sub.submittedAt = t;
      }

      const amount = parseMoney(amountRaw);
      const isEmpty = !itemText && amount == null && (countRaw == null || String(countRaw).trim() === '') && !noteRaw;
      if (isEmpty) { sub.skipped.blank++; continue; }

      if (TOTAL_RE.test(itemText)) {
        sub.hasTotalRow = true;
        if (amount != null && sub.reportedTotal == null) sub.reportedTotal = amount;
        continue;
      }
      if (SUBTOTAL_RE.test(itemText)) { sub.skipped.subtotal++; continue; }

      if (amount == null) {
        if (META_ROW_RE.test(itemText)) { sub.skipped.preamble++; continue; }
        sub.skipped.noAmount++;
        sub.notes.push('금액 없는 ' + (r + 1) + '행 "' + itemText.slice(0, 20) + '" 제외');
        continue;
      }
      if (!itemText && header.map.item != null) {
        // 항목이 비었지만 금액이 있으면 '기타'로 (합계에는 포함)
        itemIndex++;
        sub.rows.push({
          item: '(항목 미기재)', amount, count: parseCount(countRaw),
          note: noteRaw == null ? '' : String(noteRaw).trim(), srcRow: r + 1
        });
        continue;
      }
      if (header.map.item == null) {
        itemIndex++;
        sub.rows.push({
          item: '(항목 열 없음 ' + (itemIndex) + ')', amount, count: parseCount(countRaw),
          note: noteRaw == null ? '' : String(noteRaw).trim(), srcRow: r + 1
        });
        continue;
      }

      sub.rows.push({
        item: itemText, amount, count: parseCount(countRaw),
        note: noteRaw == null ? '' : String(noteRaw).trim(), srcRow: r + 1
      });
    }

    sub.branch = lastBranch || branchFromFileName(fileName, roster);
    sub.month = parseMonth(lastMonth) || monthFromFileName(fileName) || meta.month || null;
    if (!sub.submittedAt) sub.submittedAt = meta.lastModified || Date.now();

    sub.itemSum = sub.rows.reduce((a, x) => a + x.amount, 0);
    sub.countSum = sub.rows.reduce((a, x) => a + (x.count || 0), 0);

    if (!sub.hasTotalRow) {
      sub.reportedTotal = sub.itemSum;
      sub.issues.push({
        level: 'warning', type: '총계 행 없음',
        message: '파일 안에 합계(총계) 행이 없어 세부 항목 합계를 총계로 사용했습니다.',
        itemSum: sub.itemSum, reportedTotal: null, diff: null
      });
    } else {
      sub.diff = sub.itemSum - sub.reportedTotal;
      if (Math.abs(sub.diff) >= 1) {
        sub.issues.push({
          level: 'error', type: '합계 불일치',
          message: '세부 항목 합계와 보고서 총계가 ' + fmtWon(sub.diff) + ' 차이납니다.',
          itemSum: sub.itemSum, reportedTotal: sub.reportedTotal, diff: sub.diff
        });
      }
    }

    if (!sub.rows.length) {
      sub.issues.push({
        level: 'error', type: '데이터 없음',
        message: '금액이 있는 데이터 행을 찾지 못했습니다.'
      });
    }
    if (sub.rows.some((x) => x.amount < 0)) {
      sub.issues.push({
        level: 'warning', type: '음수 금액',
        message: '반품·조정으로 보이는 음수 금액이 ' + sub.rows.filter((x) => x.amount < 0).length + '건 있습니다.'
      });
    }
    if (sub.rows.length && sub.countSum === 0) {
      sub.issues.push({ level: 'warning', type: '건수 누락', message: '건수 열이 비어 있습니다.' });
    }

    return sub;
  }

  function toRows(sheet) {
    if (!sheet) return [];
    return XLSX_UTILS().utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null, blankrows: true });
  }

  // 브라우저에서는 전역 XLSX, Node 테스트에서는 주입된 객체 사용
  let _xlsx = null;
  function XLSX_UTILS() {
    if (_xlsx) return _xlsx;
    if (typeof XLSX !== 'undefined') return XLSX;
    throw new Error('XLSX 라이브러리가 로드되지 않았습니다.');
  }

  /* ──────────────────────  취합·검산  ────────────────────── */

  function reconcile(submissions, opts) {
    opts = opts || {};
    const roster = (opts.roster || []).map((s) => String(s).trim()).filter(Boolean);
    const month = opts.month || null;
    const log = [];
    const at = (kind, text) => log.push({ at: new Date().toISOString(), kind, text });

    at('시작', '파일 ' + submissions.length + '개 · 기준 명단 ' + roster.length + '곳' +
      (month ? ' · 마감월 ' + month : ''));

    // 1) 같은 지점·같은 월 = 이중제출 → 최신본 채택
    const groups = new Map();
    submissions.forEach((s, i) => {
      s.seq = i;
      const key = branchKey(s.branch) + '|' + (s.month || month || '');
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(s);
    });

    const adopted = [];
    const excluded = [];
    groups.forEach((list) => {
      if (list.length === 1) { list[0].adopted = true; adopted.push(list[0]); return; }
      const sorted = list.slice().sort((a, b) => {
        const ta = a.submittedAt || 0;
        const tb = b.submittedAt || 0;
        if (tb !== ta) return tb - ta;
        const score = (s) => (/수정|최종|최근|v2|2차|재제출/i.test(s.fileName) ? 1 : 0);
        if (score(b) !== score(a)) return score(b) - score(a);
        return (b.lastModified || 0) - (a.lastModified || 0);
      });
      const win = sorted[0];
      win.adopted = true;
      adopted.push(win);
      sorted.slice(1).forEach((s) => {
        s.adopted = false;
        s.excludedReason = '이중제출 — ' + win.fileName + ' 이(가) 최신본으로 채택됨';
        excluded.push(s);
      });
      at('이중제출', win.branch + ': ' + list.length + '건 중 최신본 ' + win.fileName + ' 채택, 이전본 ' +
        sorted.slice(1).map((s) => s.fileName).join(', ') + ' 제외');
    });

    // 2) 지점별 검산 상태
    const perBranch = adopted.map((s) => {
      const hasError = s.issues.some((i) => i.level === 'error');
      const hasWarn = s.issues.some((i) => i.level === 'warning');
      return {
        branch: s.branch,
        fileName: s.fileName,
        itemSum: s.itemSum,
        reportedTotal: s.hasTotalRow ? s.reportedTotal : null,
        diff: s.hasTotalRow ? s.diff : 0,
        countSum: s.countSum,
        itemCount: s.rows.length,
        submittedAt: s.submittedAt,
        status: hasError ? 'fail' : hasWarn ? 'warn' : 'pass'
      };
    });

    // 3) 미제출 명단
    const adoptedKeys = new Set(adopted.map((s) => branchKey(s.branch)));
    const allKeys = new Set(submissions.map((s) => branchKey(s.branch)));
    const missing = roster.filter((r) => !allKeys.has(branchKey(r)));

    // 명단에 없는 지점
    const rosterKeys = new Set(roster.map(branchKey));
    const unknown = Array.from(new Set(
      submissions.filter((s) => roster.length && !rosterKeys.has(branchKey(s.branch))).map((s) => s.branch)
    ));

    // 4) 이슈 목록
    const issues = [];
    let iid = 0;
    const push = (o) => { issues.push(Object.assign({ id: 'i' + (++iid), approved: null }, o)); };

    // 채택된 파일의 이슈만 검토 대상으로 올린다. 제외된 이중제출본의 오류는
    // 이미 집계에서 빠졌으므로 '이중제출' 참고 항목으로만 남긴다.
    adopted.forEach((s) => {
      s.issues.forEach((iss) => {
        push({
          level: iss.level, type: iss.type, branch: s.branch, fileName: s.fileName,
          message: iss.message, itemSum: iss.itemSum, reportedTotal: iss.reportedTotal, diff: iss.diff
        });
      });
    });
    missing.forEach((name) => {
      push({
        level: 'missing', type: '미제출', branch: name, fileName: null,
        message: '기준 명단에 있으나 제출 파일이 없습니다. 마감표에서 제외된 상태입니다.'
      });
    });
    excluded.forEach((s) => {
      push({
        level: 'info', type: '이중제출', branch: s.branch, fileName: s.fileName,
        message: s.excludedReason + ' (통합·마감 집계에서 제외)'
      });
    });
    unknown.forEach((name) => {
      push({
        level: 'warning', type: '명단 외 지점', branch: name, fileName: null,
        message: '기준 명단에 없는 지점·부서입니다. 오타이거나 신규 지점일 수 있습니다.'
      });
    });

    const totals = {
      amount: adopted.reduce((a, s) => a + s.itemSum, 0),
      count: adopted.reduce((a, s) => a + s.countSum, 0),
      reported: adopted.reduce((a, s) => a + (s.hasTotalRow ? s.reportedTotal : s.itemSum), 0),
      rows: adopted.reduce((a, s) => a + s.rows.length, 0)
    };
    const diffSum = perBranch.reduce((a, b) => a + (b.diff || 0), 0);

    at('정규화', '채택 ' + adopted.length + '건 · 제외 ' + excluded.length + '건 · 정규화 행 ' + totals.rows + '개');
    at('검산', '합계 차액 합계 ' + fmtWon(diffSum) + ' · 오류 ' +
      issues.filter((i) => i.level === 'error').length + '건 · 경고 ' +
      issues.filter((i) => i.level === 'warning').length + '건 · 미제출 ' + missing.length + '곳');

    const result = {
      month,
      roster,
      submissions,
      adopted,
      excluded,
      perBranch,
      missing,
      unknown,
      issues,
      totals,
      diffSum,
      log,
      approvals: [],
      generatedAt: new Date().toISOString()
    };
    result.canExport = gate(result);
    return result;
  }

  // 마감본 내보내기 가능 여부: 오류·미제출이 모두 '예외 승인'되어야 통과
  function gate(result) {
    const blockers = result.issues.filter((i) => i.level === 'error' || i.level === 'missing');
    return blockers.every((i) => !!i.approved);
  }

  function blockersOf(result) {
    return result.issues.filter((i) => (i.level === 'error' || i.level === 'missing') && !i.approved);
  }

  function approve(result, issueIds, reason) {
    const ids = new Set(issueIds);
    const at = new Date().toISOString();
    const r = String(reason || '').trim() || '사유 미기재';
    result.issues.forEach((i) => {
      if (!ids.has(i.id) || i.approved) return;
      i.approved = { at, reason: r };
      result.approvals.push({ at, issueId: i.id, branch: i.branch, type: i.type, reason: r });
      result.log.push({ at, kind: '예외 승인', text: i.branch + ' · ' + i.type + ' — ' + r });
    });
    result.canExport = gate(result);
    return result;
  }

  /* ──────────────────────  결과 워크북(4시트)  ────────────────────── */

  function buildWorkbook(result, meta) {
    const XLSX = XLSX_UTILS();
    meta = meta || {};
    const draft = !!meta.draft;
    const wb = XLSX.utils.book_new();
    const eok = (n) => (n == null ? null : n);

    /* 시트 1 — 요약 마감표 */
    const s1 = [];
    s1.push(['마감 검산 요약표' + (draft ? '  [초안]' : '')]);
    s1.push(['귀속월', result.month || '-', '', '생성일시', new Date().toLocaleString('ko-KR')]);
    s1.push(['대상', result.roster.length ? result.roster.length + '곳(기준 명단)' : result.adopted.length + '곳(제출 기준)',
      '', '검산 상태', result.canExport ? '통과' : '미통과']);
    s1.push([]);
    s1.push(['지점·부서', '제출파일', '항목수', '매출 합계(원)', '건수', '보고 총계(원)', '차액(원)', '검산']);
    const approvedError = {};
    result.issues.forEach((i) => { if (i.approved && i.level === 'error') approvedError[branchKey(i.branch)] = true; });
    result.perBranch.forEach((b) => {
      s1.push([b.branch, b.fileName, b.itemCount, eok(b.itemSum), b.countSum,
        b.reportedTotal == null ? '-' : eok(b.reportedTotal), b.diff || 0,
        b.status === 'pass' ? '통과' : b.status === 'warn' ? '경고'
          : (approvedError[branchKey(b.branch)] ? '오류(승인)' : '오류')]);
    });
    result.missing.forEach((name) => {
      s1.push([name, '(미제출)', 0, 0, 0, '-', '-', '미제출']);
    });
    s1.push([]);
    s1.push(['합계', '', result.totals.rows, eok(result.totals.amount), result.totals.count,
      eok(result.totals.reported), result.diffSum, result.canExport ? '통과' : '미통과']);
    s1.push([]);
    s1.push(['검산 요약']);
    const errs = result.issues.filter((i) => i.level === 'error');
    const warns = result.issues.filter((i) => i.level === 'warning');
    s1.push(['오류', errs.length + '건', errs.map((e) => e.branch + ':' + e.type).join(' / ') || '-']);
    s1.push(['경고', warns.length + '건', warns.map((e) => e.branch + ':' + e.type).join(' / ') || '-']);
    s1.push(['미제출', result.missing.length + '곳', result.missing.join(', ') || '-']);
    s1.push(['이중제출', result.excluded.length + '건', result.excluded.map((e) => e.branch).join(', ') || '-']);
    s1.push(['예외 승인', result.approvals.length + '건',
      result.approvals.map((a) => a.branch + ':' + a.type + '(' + a.reason + ')').join(' / ') || '-']);
    if (draft) {
      s1.push([]);
      s1.push([result.canExport
        ? '※ 초안 출력본입니다. 검산은 통과했으므로 마감본으로 내려받아도 됩니다.'
        : '※ 이 파일은 초안입니다. 오류·미제출 건이 남아 있어 마감본으로 사용할 수 없습니다.']);
    }
    const ws1 = XLSX.utils.aoa_to_sheet(s1);
    ws1['!cols'] = [{ wch: 18 }, { wch: 34 }, { wch: 8 }, { wch: 15 }, { wch: 9 }, { wch: 15 }, { wch: 12 }, { wch: 10 }];
    ws1['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 7 } }];
    XLSX.utils.book_append_sheet(wb, ws1, '1_요약마감표');

    /* 시트 2 — 통합 원본 */
    const s2 = [['지점·부서', '귀속월', '항목', '매출액', '건수', '비고', '출처파일', '원본행', '제출일시']];
    result.adopted.forEach((s) => {
      s.rows.forEach((r) => {
        s2.push([s.branch, s.month || result.month || '', r.item, r.amount, r.count == null ? '' : r.count,
          r.note || '', s.fileName, r.srcRow,
          s.submittedAt ? new Date(s.submittedAt).toLocaleString('ko-KR') : '']);
      });
    });
    s2.push([]);
    s2.push(['합계', '', '', result.totals.amount, result.totals.count, '', '', '', '']);
    const ws2 = XLSX.utils.aoa_to_sheet(s2);
    ws2['!cols'] = [{ wch: 16 }, { wch: 10 }, { wch: 18 }, { wch: 15 }, { wch: 8 }, { wch: 24 }, { wch: 32 }, { wch: 8 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, ws2, '2_통합원본');

    /* 시트 3 — 검토대기·오류 */
    const s3 = [['구분', '유형', '지점·부서', '출처파일', '내용', '세부 합계', '보고 총계', '차액', '처리상태', '승인 사유', '승인일시']];
    const order = { error: 0, missing: 1, warning: 2, info: 3 };
    result.issues.slice().sort((a, b) => order[a.level] - order[b.level]).forEach((i) => {
      s3.push([
        i.level === 'error' ? '오류' : i.level === 'missing' ? '미제출' : i.level === 'warning' ? '경고' : '참고',
        i.type, i.branch, i.fileName || '', i.message,
        i.itemSum == null ? '' : i.itemSum, i.reportedTotal == null ? '' : i.reportedTotal,
        i.diff == null ? '' : i.diff,
        i.approved ? '예외 승인' : (i.level === 'error' || i.level === 'missing' ? '검토 대기' : '확인'),
        i.approved ? i.approved.reason : '',
        i.approved ? new Date(i.approved.at).toLocaleString('ko-KR') : ''
      ]);
    });
    if (!result.issues.length) s3.push(['-', '-', '-', '-', '검토할 항목이 없습니다.', '', '', '', '통과', '', '']);
    const ws3 = XLSX.utils.aoa_to_sheet(s3);
    ws3['!cols'] = [{ wch: 8 }, { wch: 16 }, { wch: 14 }, { wch: 34 }, { wch: 56 }, { wch: 14 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 30 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, ws3, '3_검토대기_오류');

    /* 시트 4 — 미제출·변경이력 로그 */
    const s4 = [['미제출 명단']];
    s4.push(['지점·부서', '상태', '비고']);
    if (result.missing.length) {
      result.missing.forEach((m) => s4.push([m, '미제출', '기준 명단에 포함 · 마감표 제외']));
    } else {
      s4.push(['(없음)', '제출 완료', '모든 지점이 제출했습니다.']);
    }
    s4.push([]);
    s4.push(['이중제출 처리']);
    s4.push(['지점·부서', '제외 파일', '채택 파일', '사유']);
    if (result.excluded.length) {
      result.excluded.forEach((e) => {
        const win = result.adopted.find((a) => branchKey(a.branch) === branchKey(e.branch));
        s4.push([e.branch, e.fileName, win ? win.fileName : '-', e.excludedReason || '']);
      });
    } else {
      s4.push(['(없음)', '-', '-', '이중 제출이 없습니다.']);
    }
    s4.push([]);
    s4.push(['변경·실행 이력 (감사 대응)']);
    s4.push(['일시', '구분', '내용']);
    result.log.forEach((l) => s4.push([new Date(l.at).toLocaleString('ko-KR'), l.kind, l.text]));
    const ws4 = XLSX.utils.aoa_to_sheet(s4);
    ws4['!cols'] = [{ wch: 20 }, { wch: 34 }, { wch: 34 }, { wch: 52 }];
    XLSX.utils.book_append_sheet(wb, ws4, '4_미제출_이력');

    return wb;
  }

  const api = {
    SYNONYMS, parseMoney, parseCount, parseMonth, parseDateTime, branchKey, branchFromFileName,
    monthFromFileName, detectHeader, parseWorkbook, reconcile, gate, blockersOf, approve,
    buildWorkbook, fmtWon,
    __setXLSX: (x) => { _xlsx = x; }
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MagamEngine = api;
})(typeof window !== 'undefined' ? window : globalThis);
