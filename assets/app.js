/* 마감검산 — 화면 동작 */
(function () {
  'use strict';
  const E = window.MagamEngine;
  const S = window.MagamSample;

  const $ = (id) => document.getElementById(id);
  const els = {
    month: $('monthInput'),
    roster: $('rosterInput'),
    drop: $('dropzone'),
    fileInput: $('fileInput'),
    sampleA: $('sampleABtn'),
    sampleB: $('sampleBBtn'),
    sampleHint: $('sampleHint'),
    downloadSamples: $('downloadSamplesBtn'),
    fileList: $('fileList'),
    fileChips: $('fileChips'),
    fileCount: $('fileCount'),
    clear: $('clearBtn'),
    run: $('runBtn'),
    runNote: $('runNote'),
    resultTag: $('resultTag'),
    empty: $('emptyState'),
    body: $('resultBody'),
    banner: $('statusBanner'),
    kpis: $('kpis'),
    issueBadge: $('issueBadge'),
    tabBranch: $('tab-branch'),
    tabRows: $('tab-rows'),
    tabIssues: $('tab-issues'),
    tabLog: $('tab-log'),
    approveBox: $('approveBox'),
    approveReason: $('approveReason'),
    approveBtn: $('approveBtn'),
    dlTitle: $('dlTitle'),
    dlSub: $('dlSub'),
    draftBtn: $('draftBtn'),
    finalBtn: $('finalBtn'),
    gateNote: $('gateNote'),
    toast: $('toast')
  };

  const state = { items: [], result: null, tab: 'branch' };

  /* ── 유틸 ── */
  const esc = (s) => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  const num = (n) => (n == null || isNaN(n) ? '—' : Number(n).toLocaleString('ko-KR'));
  const won = (n) => (n == null ? '—' : Number(n).toLocaleString('ko-KR') + '원');
  const bytes = (b) => (!b ? '' : b < 1024 ? b + 'B' : b < 1048576 ? (b / 1024).toFixed(0) + 'KB' : (b / 1048576).toFixed(1) + 'MB');
  const timeText = (t) => {
    if (!t) return '—';
    const d = new Date(t);
    if (isNaN(d)) return '—';
    const p = (x) => String(x).padStart(2, '0');
    return (d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
  };
  const dateText = (t) => {
    const d = new Date(t);
    const p = (x) => String(x).padStart(2, '0');
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
  };
  let toastTimer = null;
  function toast(msg, bad) {
    els.toast.textContent = msg;
    els.toast.className = 'toast' + (bad ? ' is-bad' : '');
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { els.toast.hidden = true; }, 3200);
  }
  const parseRoster = () => els.roster.value
    .split(/[\n,]/).map((s) => s.trim()).filter(Boolean);

  /* ── 파일 받기 ── */
  function addItems(items) {
    const seen = new Set(state.items.map((i) => i.name + '|' + i.size));
    items.forEach((it) => {
      const k = it.name + '|' + it.size;
      if (seen.has(k)) return;
      seen.add(k);
      state.items.push(it);
    });
    renderFiles();
    if (state.items.length) runCheck();
  }

  // 한국 사무실 CSV는 UTF-8과 CP949가 섞여 있다. UTF-8로 안 풀리면 EUC-KR로 다시 읽는다.
  function decodeCsv(buf) {
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(buf).replace(/^\uFEFF/, '');
    } catch (e) {
      try {
        return new TextDecoder('euc-kr').decode(buf);
      } catch (e2) {
        return new TextDecoder('utf-8').decode(buf);
      }
    }
  }

  async function readFiles(fileList) {
    const files = Array.from(fileList || []);
    const out = [];
    for (const f of files) {
      try {
        const buf = await f.arrayBuffer();
        const item = { name: f.name, size: f.size, lastModified: f.lastModified, buffer: buf };
        // CSV는 인코딩이 제각각(UTF-8 / CP949)이라 텍스트로 먼저 풀어 둔다.
        if (/\.csv$/i.test(f.name)) item.text = decodeCsv(buf);
        out.push(item);
      } catch (e) {
        toast('"' + f.name + '"을(를) 읽지 못했습니다.', true);
      }
    }
    addItems(out);
  }

  function renderFiles() {
    els.fileList.hidden = state.items.length === 0;
    els.fileCount.textContent = '파일 ' + state.items.length + '개';
    els.fileChips.innerHTML = state.items.map((it, i) =>
      '<li><span class="f-name" title="' + esc(it.name) + '">' + esc(it.name) + '</span>' +
      '<span class="f-size">' + bytes(it.size) + '</span>' +
      '<button class="f-del" type="button" data-del="' + i + '" aria-label="' + esc(it.name) + ' 제거">×</button></li>'
    ).join('');
    els.run.disabled = state.items.length === 0;
  }

  /* ── 검산 실행 ── */
  function runCheck() {
    if (!state.items.length) return;
    const roster = parseRoster();
    const month = els.month.value || null;
    const subs = state.items.map((it, i) => {
      let wb;
      try {
        // SheetJS의 type:'string'은 바이너리 문자열이라 한글이 깨진다.
        // 텍스트로 푼 CSV는 UTF-8 바이트로 되돌려 codepage 65001로 읽는다.
        wb = it.text != null
          ? XLSX.read(new TextEncoder().encode(it.text), { type: 'array', codepage: 65001, cellDates: true })
          : XLSX.read(new Uint8Array(it.buffer), { type: 'array', cellDates: true });
      } catch (e) {
        wb = { SheetNames: [], Sheets: {} };
      }
      const sub = E.parseWorkbook(wb, {
        fileName: it.name, seq: i, roster, month,
        lastModified: it.lastModified, fileSize: it.size
      });
      return sub;
    });
    state.result = E.reconcile(subs, { roster, month });
    els.empty.hidden = true;
    els.body.hidden = false;
    els.resultTag.textContent = state.result.canExport ? '검산 통과' : '검산 미통과';
    els.resultTag.className = 'panel-tag ' + (state.result.canExport ? 'is-pass' : 'is-fail');
    renderResult();
    els.runNote.textContent = '검산 완료 · ' + dateText(Date.now()) + ' · 파일은 브라우저 밖으로 나가지 않았습니다.';
    els.body.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }

  function renderResult() {
    const r = state.result;
    if (!r) return;
    renderBanner(r);
    renderKpis(r);
    renderBranch(r);
    renderRows(r);
    renderIssues(r);
    renderLog(r);
    renderDownloads(r);
    const blockers = E.blockersOf(r).length;
    els.approveBox.hidden = blockers === 0;
    els.issueBadge.textContent = String(r.issues.filter((i) => i.level === 'error' || i.level === 'missing').length);
    switchTab(state.tab);
  }

  function renderBanner(r) {
    const errs = r.issues.filter((i) => i.level === 'error');
    const warns = r.issues.filter((i) => i.level === 'warning');
    const pass = r.canExport;
    const approved = r.approvals.length;
    els.banner.className = 'status-banner ' + (pass ? 'is-pass' : 'is-fail');
    els.banner.innerHTML =
      '<span class="sb-icon" aria-hidden="true">' + (pass ? '✓' : '!') + '</span>' +
      '<div><b>' + (pass
        ? (approved ? '검산 통과 — 예외 승인 ' + approved + '건이 이력에 기록되었습니다' : '검산 통과 — 마감본을 내려받을 수 있습니다')
        : '검산 실패 — 마감본이 잠겨 있습니다') + '</b>' +
      (pass
        ? (approved
          ? '차액 0원 지점 ' + Math.max(0, r.adopted.length - errs.length) + '곳과, 사유를 남기고 승인한 ' + approved + '건으로 마감합니다.'
          : '제출 ' + r.adopted.length + '개 지점의 세부 합계와 보고 총계가 일치합니다.')
        : '오류 ' + errs.length + '건 · 미제출 ' + r.missing.length + '곳이 남아 있습니다. 검토대기 탭에서 확인하거나 예외 승인하세요.') +
      '<div class="sb-detail">' +
        '<span>채택 ' + r.adopted.length + '건</span>' +
        '<span>이중제출 제외 ' + r.excluded.length + '건</span>' +
        '<span>차액 합계 ' + (r.diffSum ? won(r.diffSum) : '0원') + '</span>' +
        '<span>경고 ' + warns.length + '건</span>' +
        '<span>정규화 ' + num(r.totals.rows) + '행</span>' +
      '</div></div>';
  }

  function renderKpis(r) {
    const targets = r.roster.length || (r.adopted.length + r.missing.length);
    const errs = r.issues.filter((i) => i.level === 'error').length;
    els.kpis.innerHTML = [
      '<div class="kpi"><span class="kpi-label">채택 지점</span><span class="kpi-value">' +
        r.adopted.length + ' / ' + targets + '</span><span class="kpi-sub">' +
        (r.excluded.length ? '이중제출 ' + r.excluded.length + '건 제외' : '중복 제출 없음') + '</span></div>',
      '<div class="kpi is-accent"><span class="kpi-label">총 매출 합계</span><span class="kpi-value">' +
        num(r.totals.amount) + '원</span><span class="kpi-sub">건수 ' + num(r.totals.count) + '건</span></div>',
      '<div class="kpi ' + (r.diffSum ? 'is-bad' : 'is-ok') + '"><span class="kpi-label">검산 차액</span><span class="kpi-value">' +
        (r.diffSum ? num(r.diffSum) + '원' : '0원') + '</span><span class="kpi-sub">오류 ' + errs + '건</span></div>',
      '<div class="kpi ' + (r.missing.length ? 'is-bad' : 'is-ok') + '"><span class="kpi-label">미제출</span><span class="kpi-value">' +
        r.missing.length + '곳</span><span class="kpi-sub">' +
        (r.missing.length ? esc(r.missing.slice(0, 2).join(', ')) + (r.missing.length > 2 ? ' 외' : '') : '모든 지점 제출') + '</span></div>'
    ].join('');
  }

  function diffCell(d) {
    if (d == null) return '<td class="num diff-zero">—</td>';
    if (Math.abs(d) < 1) return '<td class="num diff-zero">0</td>';
    return '<td class="num ' + (d < 0 ? 'diff-neg' : 'diff-pos') + '">' + (d > 0 ? '+' : '') + num(d) + '</td>';
  }

  function statusChip(s) {
    if (s === 'pass') return '<span class="chip chip-pass">통과</span>';
    if (s === 'warn') return '<span class="chip chip-warn">경고</span>';
    if (s === 'miss') return '<span class="chip chip-miss">미제출</span>';
    return '<span class="chip chip-fail">오류</span>';
  }

  function renderBranch(r) {
    const rows = r.perBranch.map((b) => {
      const file = r.adopted.find((a) => a.branch === b.branch);
      const skipped = file ? file.skipped : { preamble: 0, subtotal: 0, noAmount: 0 };
      const notes = [];
      if (skipped.subtotal) notes.push('소계행 ' + skipped.subtotal + '개 제거');
      if (file && !file.hasTotalRow) notes.push('총계행 없음');
      if (file && file.rows.length && skipped.preamble) notes.push('상단 ' + skipped.preamble + '행 스킵');
      return '<tr>' +
        '<td><b>' + esc(b.branch) + '</b>' + (notes.length ? '<div class="file-cell">' + esc(notes.join(' · ')) + '</div>' : '') + '</td>' +
        '<td class="file-cell" title="' + esc(b.fileName) + '">' + esc(b.fileName) + '</td>' +
        '<td class="num">' + b.itemCount + '</td>' +
        '<td class="num">' + num(b.itemSum) + '</td>' +
        '<td class="num">' + (b.reportedTotal == null ? '—' : num(b.reportedTotal)) + '</td>' +
        diffCell(b.diff) +
        '<td class="num">' + timeText(b.submittedAt) + '</td>' +
        '<td>' + statusChip(b.status) + '</td>' +
        '</tr>';
    });
    const miss = r.missing.map((m) =>
      '<tr><td><b>' + esc(m) + '</b><div class="file-cell">기준 명단에 포함</div></td>' +
      '<td class="file-cell">(파일 없음)</td><td class="num">—</td><td class="num">—</td><td class="num">—</td>' +
      '<td class="num diff-zero">—</td><td class="num">—</td><td>' + statusChip('miss') + '</td></tr>').join('');
    const totalRow = '<tfoot><tr><td><b>합계 (' + r.adopted.length + '개 지점)</b></td>' +
      '<td class="file-cell">이중제출 제외 ' + r.excluded.length + '건</td>' +
      '<td class="num">' + num(r.totals.rows) + '</td>' +
      '<td class="num">' + num(r.totals.amount) + '</td>' +
      '<td class="num">' + num(r.totals.reported) + '</td>' +
      diffCell(r.diffSum) +
      '<td class="num">—</td><td>' + (r.canExport ? '<span class="chip chip-pass">마감 가능</span>' : '<span class="chip chip-fail">잠김</span>') + '</td></tr></tfoot>';
    els.tabBranch.innerHTML =
      '<div class="table-wrap"><table><thead><tr>' +
      '<th>지점·부서</th><th>제출 파일</th><th class="num">항목</th><th class="num">매출 합계(원)</th>' +
      '<th class="num">보고 총계(원)</th><th class="num">차액(원)</th><th class="num">제출</th><th>판정</th>' +
      '</tr></thead><tbody>' + rows.join('') + miss + '</tbody>' + totalRow + '</table></div>';
  }

  function renderRows(r) {
    const all = [];
    r.adopted.forEach((s) => s.rows.forEach((row) => all.push({ s, row })));
    const LIMIT = 300;
    const body = all.slice(0, LIMIT).map(({ s, row }) =>
      '<tr><td>' + esc(s.branch) + '</td><td>' + esc(row.item) + '</td>' +
      '<td class="num">' + num(row.amount) + '</td>' +
      '<td class="num">' + (row.count == null ? '—' : num(row.count)) + '</td>' +
      '<td class="file-cell">' + esc(row.note || '') + '</td>' +
      '<td class="file-cell" title="' + esc(s.fileName) + '">' + esc(s.fileName) + ' · ' + row.srcRow + '행</td></tr>').join('');
    const more = all.length > LIMIT
      ? '<p class="hint">화면에는 앞 ' + LIMIT + '행만 표시합니다. 전체 ' + num(all.length) + '행은 내려받는 <b>2_통합원본</b> 시트에 있습니다.</p>'
      : '';
    els.tabRows.innerHTML =
      '<div class="table-wrap"><table><thead><tr><th>지점·부서</th><th>항목</th><th class="num">매출액(원)</th>' +
      '<th class="num">건수</th><th>비고</th><th>출처(파일·원본행)</th></tr></thead><tbody>' +
      (body || '<tr><td colspan="6" class="branch-empty">정규화된 행이 없습니다.</td></tr>') +
      '</tbody><tfoot><tr><td colspan="2"><b>합계</b></td><td class="num">' + num(r.totals.amount) +
      '</td><td class="num">' + num(r.totals.count) + '</td><td colspan="2"></td></tr></tfoot></table></div>' + more;
  }

  function renderIssues(r) {
    if (!r.issues.length) {
      els.tabIssues.innerHTML = '<div class="branch-empty">검토할 항목이 없습니다. 모든 지점이 제출되었고 합계가 일치합니다.</div>';
      return;
    }
    const order = { error: 0, missing: 1, warning: 2, info: 3 };
    const list = r.issues.slice().sort((a, b) => order[a.level] - order[b.level]);
    const body = list.map((i) => {
      const blocker = i.level === 'error' || i.level === 'missing';
      const cls = i.approved ? 'is-approved' : blocker ? 'is-blocked' : '';
      const label = i.level === 'error' ? '<span class="chip chip-fail">오류</span>'
        : i.level === 'missing' ? '<span class="chip chip-miss">미제출</span>'
        : i.level === 'warning' ? '<span class="chip chip-warn">경고</span>'
        : '<span class="chip chip-info">참고</span>';
      const stateText = i.approved
        ? '<span class="chip chip-pass">승인됨</span><div class="file-cell">' + esc(i.approved.reason) + '</div>'
        : blocker ? '<span class="chip chip-fail">검토 대기</span>' : '<span class="file-cell">확인</span>';
      return '<tr class="' + cls + '">' +
        '<td>' + (blocker && !i.approved
          ? '<input class="check" type="checkbox" data-issue="' + i.id + '" aria-label="' + esc(i.branch) + ' ' + esc(i.type) + ' 승인 대상 선택">'
          : '') + '</td>' +
        '<td>' + label + '</td>' +
        '<td>' + esc(i.type) + '</td>' +
        '<td><b>' + esc(i.branch || '—') + '</b></td>' +
        '<td class="it-msg">' + esc(i.message) + (i.fileName ? '<div class="file-cell" title="' + esc(i.fileName) + '">' + esc(i.fileName) + '</div>' : '') + '</td>' +
        '<td class="num">' + (i.diff == null ? '—' : num(i.diff)) + '</td>' +
        '<td>' + stateText + '</td></tr>';
    }).join('');
    els.tabIssues.innerHTML =
      '<div class="table-wrap"><table class="issue-table"><thead><tr><th></th><th>구분</th><th>유형</th><th>지점·부서</th>' +
      '<th>내용</th><th class="num">차액(원)</th><th>처리</th></tr></thead><tbody>' + body + '</tbody></table></div>';
  }

  function renderLog(r) {
    const miss = r.missing.length
      ? '<div class="miss-list">' + r.missing.map((m) => '<span class="chip chip-miss">' + esc(m) + '</span>').join('') + '</div>'
      : '<p class="muted" style="font-size:12.5px">미제출 없음 — 기준 명단의 모든 지점이 제출했습니다.</p>';

    const dup = r.excluded.length
      ? '<div class="table-wrap" style="max-height:170px"><table><thead><tr><th>지점</th><th>제외 파일</th><th>채택 파일</th><th>사유</th></tr></thead><tbody>' +
        r.excluded.map((e) => {
          const win = r.adopted.find((a) => E.branchKey(a.branch) === E.branchKey(e.branch));
          return '<tr><td><b>' + esc(e.branch) + '</b></td><td class="file-cell">' + esc(e.fileName) + '</td>' +
            '<td class="file-cell">' + esc(win ? win.fileName : '—') + '</td><td class="file-cell">' + esc(e.excludedReason || '') + '</td></tr>';
        }).join('') + '</tbody></table></div>'
      : '<p class="muted" style="font-size:12.5px">이중 제출 없음</p>';

    const logs = r.log.slice().reverse().map((l) =>
      '<li><span class="log-time">' + dateText(l.at) + '</span><span class="log-kind">' + esc(l.kind) + '</span>' +
      '<span class="log-text">' + esc(l.text) + '</span></li>').join('');

    els.tabLog.innerHTML =
      '<div class="log-block"><h4>미제출 명단 (' + r.missing.length + '곳)</h4>' + miss + '</div>' +
      '<div class="log-block"><h4>이중제출 처리 (' + r.excluded.length + '건)</h4>' + dup + '</div>' +
      '<div class="log-block"><h4>변경·실행 이력</h4><ul class="log-list">' + logs + '</ul></div>';
  }

  function renderDownloads(r) {
    const blockers = E.blockersOf(r).length;
    if (r.canExport) {
      els.dlTitle.textContent = '마감본 내려받기 가능';
      els.dlSub.textContent = '4시트(요약마감표 · 통합원본 · 검토대기_오류 · 미제출_이력)로 저장됩니다.';
      els.finalBtn.disabled = false;
      els.gateNote.className = 'gate-note';
      els.gateNote.textContent = r.approvals.length
        ? '예외 승인 ' + r.approvals.length + '건이 4_미제출_이력 시트에 사유와 함께 기록됩니다.'
        : '검산을 통과했으므로 마감본으로 내보낼 수 있습니다.';
    } else {
      els.dlTitle.textContent = '마감본 잠김';
      els.dlSub.textContent = '오류·미제출 ' + blockers + '건이 남아 있습니다. 초안으로 먼저 확인하세요.';
      els.finalBtn.disabled = true;
      els.gateNote.className = 'gate-note is-fail';
      els.gateNote.textContent = '검산을 통과하지 못한 결과는 마감본으로 내보낼 수 없습니다. 검토대기 탭에서 확인 후 예외 승인(사유 필수)하면 열립니다.';
    }
  }

  /* ── 탭 ── */
  function switchTab(name) {
    state.tab = name;
    document.querySelectorAll('.tab').forEach((t) => {
      const on = t.dataset.tab === name;
      t.classList.toggle('is-active', on);
      t.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    ['branch', 'rows', 'issues', 'log'].forEach((k) => {
      const el = $('tab-' + k);
      if (el) el.hidden = k !== name;
    });
  }

  /* ── 다운로드 ── */
  function fileBase() {
    const m = state.result && state.result.month ? state.result.month : (els.month.value || '마감');
    return '마감검산_' + m;
  }
  function download(draft) {
    if (!state.result) return;
    try {
      const wb = E.buildWorkbook(state.result, { draft });
      XLSX.writeFile(wb, fileBase() + (draft ? '_초안.xlsx' : '_마감본.xlsx'), { compression: true });
      toast(draft ? '초안 4시트를 내려받았습니다.' : '마감본 4시트를 내려받았습니다.');
    } catch (e) {
      console.error(e);
      toast('엑셀 생성에 실패했습니다: ' + e.message, true);
    }
  }

  /* ── 샘플 ── */
  function loadSample(key) {
    try {
      const sample = S.build(XLSX, key);
      els.month.value = sample.month;
      els.roster.value = sample.roster.join('\n');
      els.sampleHint.textContent = sample.label + ' — ' + sample.hint;
      state.items = sample.files.map((f) => ({
        name: f.name,
        size: 0,
        lastModified: f.lastModified,
        buffer: XLSX.write(f.wb, { type: 'array', bookType: 'xlsx' })
      }));
      // byte size 표시
      state.items.forEach((it) => { it.size = it.buffer.byteLength || 0; });
      state.result = null;
      renderFiles();
      runCheck();
    } catch (e) {
      console.error(e);
      toast('샘플을 만드는 중 오류: ' + e.message, true);
    }
  }

  function saveBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  // 여러 파일은 브라우저가 연속 다운로드를 막으므로 ZIP 하나로 묶어 내려받는다.
  function downloadSampleFiles() {
    try {
      const sample = S.build(XLSX, 'A');
      const files = sample.files.map((f) => ({
        name: f.name,
        data: new Uint8Array(XLSX.write(f.wb, { type: 'array', bookType: 'xlsx', compression: true }))
      }));
      const zip = window.MagamZip.createZip(files);
      saveBlob(new Blob([zip], { type: 'application/zip' }), '마감검산_샘플제출파일_5개.zip');
      toast('샘플 엑셀 5개를 ZIP 하나로 내려받았습니다. 압축을 풀어 끌어다 놓으세요.');
    } catch (e) {
      console.error(e);
      toast('샘플 압축 생성 실패: ' + e.message, true);
    }
  }

  /* ── 이벤트 ── */
  els.drop.addEventListener('click', () => els.fileInput.click());
  els.drop.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); els.fileInput.click(); }
  });
  els.fileInput.addEventListener('change', (e) => { readFiles(e.target.files); e.target.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => els.drop.addEventListener(ev, (e) => {
    e.preventDefault(); els.drop.classList.add('is-over');
  }));
  ['dragleave', 'drop'].forEach((ev) => els.drop.addEventListener(ev, (e) => {
    e.preventDefault(); els.drop.classList.remove('is-over');
  }));
  els.drop.addEventListener('drop', (e) => {
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) readFiles(e.dataTransfer.files);
  });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => {
    if (e.target.closest && e.target.closest('#dropzone')) return;
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      e.preventDefault();
      readFiles(e.dataTransfer.files);
    }
  });

  els.sampleA.addEventListener('click', () => loadSample('A'));
  els.sampleB.addEventListener('click', () => loadSample('B'));
  els.downloadSamples.addEventListener('click', downloadSampleFiles);
  els.run.addEventListener('click', runCheck);
  els.clear.addEventListener('click', () => {
    state.items = []; state.result = null;
    renderFiles();
    els.body.hidden = true; els.empty.hidden = false;
    els.resultTag.textContent = '대기'; els.resultTag.className = 'panel-tag';
    els.runNote.textContent = '파일을 올리면 검산이 시작됩니다. 계산은 이 브라우저 안에서만 이루어집니다.';
  });
  els.fileChips.addEventListener('click', (e) => {
    const b = e.target.closest('[data-del]');
    if (!b) return;
    state.items.splice(Number(b.dataset.del), 1);
    renderFiles();
    if (state.items.length) runCheck();
    else els.clear.click();
  });
  document.querySelectorAll('.tab').forEach((t) => t.addEventListener('click', () => switchTab(t.dataset.tab)));

  els.draftBtn.addEventListener('click', () => download(true));
  els.finalBtn.addEventListener('click', () => download(false));

  els.approveBtn.addEventListener('click', () => {
    const checked = Array.from(els.tabIssues.querySelectorAll('.check:checked')).map((c) => c.dataset.issue);
    if (!checked.length) { toast('승인할 항목을 먼저 선택하세요.', true); return; }
    const reason = els.approveReason.value.trim();
    if (reason.length < 4) { toast('승인 사유를 4자 이상 적어 주세요. (이력에 남습니다)', true); els.approveReason.focus(); return; }
    E.approve(state.result, checked, reason);
    els.approveReason.value = '';
    els.resultTag.textContent = state.result.canExport ? '검산 통과' : '검산 미통과';
    els.resultTag.className = 'panel-tag ' + (state.result.canExport ? 'is-pass' : 'is-fail');
    renderResult();
    toast(state.result.canExport ? '승인 완료 — 마감본을 내려받을 수 있습니다.' : '승인 ' + checked.length + '건 기록. 남은 항목을 확인하세요.');
  });

  els.roster.addEventListener('change', () => { if (state.result) runCheck(); });
  els.month.addEventListener('change', () => { if (state.result) runCheck(); });

  renderFiles();
})();
