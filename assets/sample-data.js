/*!
 * 마감검산 — 샘플 제출 파일 생성기
 * 실제 지점 마감 파일처럼 "양식이 조금씩 다른" 엑셀을 브라우저 안에서 만든다.
 * (서버에 아무것도 올리지 않는다)
 */
(function (root) {
  'use strict';

  const ROSTER = ['강남점', '부산점', '대구점', '대전점', '본사영업', '온라인몰'];

  function sheet(XLSX, rows, opts) {
    opts = opts || {};
    const ws = XLSX.utils.aoa_to_sheet(rows);
    if (opts.merges) ws['!merges'] = opts.merges;
    ws['!cols'] = opts.cols || [{ wch: 14 }, { wch: 16 }, { wch: 15 }, { wch: 9 }, { wch: 22 }];
    return ws;
  }

  function book(XLSX, name, ws) {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, name);
    return wb;
  }

  const TS = {
    nov30: new Date('2026-11-30T17:42:00+09:00').getTime(),
    nov30b: new Date('2026-11-30T18:10:00+09:00').getTime(),
    dec01: new Date('2026-12-01T09:20:00+09:00').getTime(),
    dec02: new Date('2026-12-02T09:05:00+09:00').getTime(),
    dec02b: new Date('2026-12-02T10:31:00+09:00').getTime(),
    dec02c: new Date('2026-12-02T14:02:00+09:00').getTime()
  };

  /* ── 강남점: 제목·안내행이 있는 표준 양식, 합계 일치 ── */
  function gangnam(XLSX) {
    const rows = [
      ['2026년 11월 매출 마감 보고 (강남점)'],
      ['작성: 김서무   제출: 2026-11-30 17:42'],
      [],
      ['항목', '매출액', '건수', '비고'],
      ['매장식음', 32500000, 812, ''],
      ['포장', 8240000, 431, '포장용기 비용 별도'],
      ['배달', 5120000, 268, '11월 신규'],
      ['굿즈', 1010000, 42, ''],
      ['합계', 46870000, 1553, '']
    ];
    const ws = sheet(XLSX, rows, { cols: [{ wch: 20 }, { wch: 16 }, { wch: 9 }, { wch: 24 }] });
    return book(XLSX, '마감보고', ws);
  }

  /* ── 부산점: 같은 지점이 두 번 제출(1차 / 수정본) ── */
  function busan(XLSX, revised) {
    const at = revised ? '2026-12-02 09:05' : '2026-11-30 18:10';
    const pack = revised ? 4175000 : 4120000;
    const total = revised ? 25925000 : 25870000;
    const cnt = revised ? 864 : 862;
    const rows = [
      ['지점', '항목', '매출액', '건수', '제출일시'],
      ['부산점', '매장식음', 18900000, 486, at],
      ['부산점', '포장', pack, revised ? 214 : 212, at],
      ['부산점', '배달', 2850000, 164, at],
      ['부산점', '합계', total, cnt, at]
    ];
    const ws = sheet(XLSX, rows);
    return book(XLSX, 'Sheet1', ws);
  }

  /* ── 대구점: 열 이름이 다르고(판매금액·판매건수), 세로 병합 셀 + 중간 소계행 ── */
  function daegu(XLSX, consistent) {
    const total = consistent ? 19150000 : 19162000;
    const rows = [
      ['지점', '구분', '판매금액', '판매건수', '비고'],
      ['대구점', '매장식음', 12400000, 301, ''],
      [null, '포장', 3150000, 88, ''],
      [null, '배달', 2980000, 64, ''],
      [null, '소계', 18530000, 453, '식음·포장·배달 소계'],
      [null, '굿즈', 620000, 21, '포장 재사용'],
      [null, '합계', total, 474, '']
    ];
    const ws = sheet(XLSX, rows, {
      merges: [{ s: { r: 1, c: 0 }, e: { r: 6, c: 0 } }],
      cols: [{ wch: 12 }, { wch: 14 }, { wch: 16 }, { wch: 10 }, { wch: 22 }]
    });
    return book(XLSX, '마감', ws);
  }

  /* ── 본사영업: 상단 4행이 안내문, 합계 행 없음 ── */
  function hq(XLSX) {
    const rows = [
      ['본사 영업부 월간 실적'],
      ['2026년 11월'],
      ['담당: 이영업 / 문의: 내선 2214'],
      [],
      ['부서', '항목', '공급가액', '건수'],
      ['본사영업', '직판', 6500000, 37],
      ['본사영업', '대리점', 9200000, 54],
      ['본사영업', '온라인B2B', 1800000, 9]
    ];
    const ws = sheet(XLSX, rows, { cols: [{ wch: 12 }, { wch: 16 }, { wch: 15 }, { wch: 9 }] });
    return book(XLSX, '실적', ws);
  }

  /* ── 대전점: 깔끔한 표준 양식 ── */
  function daejeon(XLSX) {
    const rows = [
      ['지점', '항목', '매출액', '건수', '비고'],
      ['대전점', '매장식음', 5200000, 168, ''],
      ['대전점', '포장', 1930000, 71, ''],
      ['대전점', '배달', 1300000, 44, ''],
      ['대전점', '합계', 8430000, 283, '']
    ];
    const ws = sheet(XLSX, rows);
    return book(XLSX, 'Sheet1', ws);
  }

  /* ── 온라인몰: 귀속월 열이 있는 양식 ── */
  function online(XLSX) {
    const rows = [
      ['지점', '귀속월', '항목', '매출액', '건수'],
      ['온라인몰', '2026-11', '정기구독', 21400000, 1872],
      ['온라인몰', '2026-11', '단건구매', 9840000, 4310],
      ['온라인몰', '2026-11', '합계', 31240000, 6182]
    ];
    const ws = sheet(XLSX, rows, { cols: [{ wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 16 }, { wch: 9 }] });
    return book(XLSX, '온라인', ws);
  }

  /* 샘플 A — 문제가 있는 4개 지점(5개 파일): 이중제출·합계 불일치·미제출 */
  function sampleA(XLSX) {
    return {
      key: 'A',
      label: '샘플 A · 문제 있는 제출본',
      hint: '이중제출 1건, 합계 12,000원 불일치 1건, 미제출 2곳',
      roster: ROSTER,
      month: '2026-11',
      files: [
        { name: '강남점_2026-11_마감보고.xlsx', wb: gangnam(XLSX), lastModified: TS.nov30 },
        { name: '부산점_2026-11_마감(1차).xlsx', wb: busan(XLSX, false), lastModified: TS.nov30b },
        { name: '부산점_2026-11_마감(수정_최종).xlsx', wb: busan(XLSX, true), lastModified: TS.dec02 },
        { name: '대구점_2026-11_마감.xlsx', wb: daegu(XLSX, false), lastModified: TS.dec01 },
        { name: '본사영업_2026-11_월마감.xlsx', wb: hq(XLSX), lastModified: TS.dec02b }
      ]
    };
  }

  /* 샘플 B — 정상 6개 지점(7개 파일): 경고 1건만 있고 검산 통과 */
  function sampleB(XLSX) {
    return {
      key: 'B',
      label: '샘플 B · 정상 제출본',
      hint: '모든 지점 제출, 합계 일치 → 마감본 내보내기 가능',
      roster: ROSTER,
      month: '2026-11',
      files: [
        { name: '강남점_2026-11_마감보고.xlsx', wb: gangnam(XLSX), lastModified: TS.nov30 },
        { name: '부산점_2026-11_마감(1차).xlsx', wb: busan(XLSX, false), lastModified: TS.nov30b },
        { name: '부산점_2026-11_마감(수정_최종).xlsx', wb: busan(XLSX, true), lastModified: TS.dec02 },
        { name: '대구점_2026-11_마감.xlsx', wb: daegu(XLSX, true), lastModified: TS.dec01 },
        { name: '대전점_2026-11_마감.xlsx', wb: daejeon(XLSX), lastModified: TS.dec02b },
        { name: '본사영업_2026-11_월마감.xlsx', wb: hq(XLSX), lastModified: TS.dec02c },
        { name: '온라인몰_2026-11_마감.xlsx', wb: online(XLSX), lastModified: TS.dec02c }
      ]
    };
  }

  const api = { ROSTER, sampleA, sampleB, build: (XLSX, key) => (key === 'B' ? sampleB(XLSX) : sampleA(XLSX)) };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MagamSample = api;
})(typeof window !== 'undefined' ? window : globalThis);
