/* =========================================================
   결산한장 — app.js
   통장 내역(.xlsx / .csv / 붙여넣기) → 회계결산 보고서
   100% 클라이언트 사이드. 서버 전송 없음.

   ▸ 앞부분은 DOM 없이도 돌아가는 순수 로직(파싱·분류·집계)이며
     node에서 그대로 require 해 테스트할 수 있다.
   ▸ 뒷부분은 브라우저 UI 초기화 코드다.
   ========================================================= */
(function (root) {
  'use strict';

  /* -------------------------------------------------------
     0. 사이트 설정 (배포 전에 채워 넣는 값)
     ------------------------------------------------------- */
  var SITE = {
    contactEmail: '', // 예: 'hello@gyeolsanhanjang.kr' — 비어 있으면 '준비 중'으로 표시
    donateUrl: '',    // 예: 'https://ko-fi.com/...' — 비어 있으면 '준비 중'으로 표시
    adContactEmail: '' // 예: 'ads@gyeolsanhanjang.kr'
  };

  /* -------------------------------------------------------
     1. 기본 분류 규칙
     ------------------------------------------------------- */
  var DEFAULT_CATEGORIES = [
    {
      id: 'dues', name: '회비·헌금', color: '#2f5fe0',
      keywords: ['회비', '헌금', '찬조', '십일조', '감사헌금', '특별헌금', '건축헌금', '선교헌금',
        '후원금', '회원비', '참가비', '수강료', '이월금', '납부', '회비입금']
    },
    {
      id: 'grant', name: '지원금', color: '#12946f',
      keywords: ['지원금', '보조금', '장학금', '협조금', '교회지원', '청년회지원', '단체지원', '지원사업']
    },
    {
      id: 'food', name: '식비', color: '#e8721c',
      keywords: ['식당', '식대', '식사', '김밥', '국수', '고기', '삼겹', '치킨', '피자', '배달',
        '배민', '쿠팡이츠', '요기요', '한식', '중식', '일식', '뷔페', '도시락', '분식', '떡볶이',
        '햄버거', '롯데리아', '맥도날드', '급식', '반점', '횟집', '고깃집', '갈비', '족발', '보쌈']
    },
    {
      id: 'snack', name: '간식·카페', color: '#d99a06',
      keywords: ['카페', '커피', '스타벅스', '투썸', '메가커피', '컴포즈', '이디야', '베이커리', '빵',
        '디저트', '아이스크림', '편의점', 'gs25', 'cu', '세븐일레븐', '이마트24', '과자', '음료',
        '다과', '간식', '파리바게뜨', '뚜레쥬르', '던킨', '배스킨', '샌드위치']
    },
    {
      id: 'supply', name: '비품·물품', color: '#7b5cf0',
      keywords: ['다이소', '문구', '오피스', '쿠팡', '마트', '이마트', '홈플러스', '롯데마트',
        '코스트코', '소모품', '프린트', '출력', '인쇄', '복사', '상품', '물품', '구입', '구매',
        '생활용품', '청소용품', '화장지', '세제', '사무용품', '현수막', '제작', '알림판', '상패']
    },
    {
      id: 'transport', name: '주차·교통', color: '#0e93c4',
      keywords: ['주차', '주차장', '택시', '카카오t', '카카오택시', '지하철', '버스', '티머니',
        '교통', '주유', 'gs칼텍스', 'sk에너지', '하이패스', '통행료', '고속도로', 'ktx', 'srt',
        '기차', '렌트', '주유소', '충전소']
    },
    {
      id: 'venue', name: '장소대관', color: '#d64a8b',
      keywords: ['대관', '대관료', '대관비', '강당', '회의실', '스터디룸', '공간', '연습실',
        '세미나실', '장소', '대여', '숙박', '펜션', '게스트하우스', '북카페']
    },
    { id: 'etc', name: '기타', color: '#8595ad', keywords: [] }
  ];

  /* -------------------------------------------------------
     2. 샘플 데이터 (교회 청년회 11월 결산, 15건)
        잔액 열까지 실제로 맞아떨어지는 데이터
     ------------------------------------------------------- */
  var SAMPLE_ROWS = [
    ['거래일시', '적요', '거래처', '입금액', '출금액', '거래후잔액'],
    ['2026-11-01 10:05', '이월금', '', 1284000, '', 1284000],
    ['2026-11-02 11:23', '11월 회비', '김하늘', 20000, '', 1304000],
    ['2026-11-02 11:25', '11월 회비', '박서준', 20000, '', 1324000],
    ['2026-11-03 09:40', '청년회 지원금', '성수교회', 300000, '', 1624000],
    ['2026-11-05 12:31', '스타벅스 수원역점', '', '', 34500, 1589500],
    ['2026-11-09 18:02', '김밥천국 천천점', '', '', 42000, 1547500],
    ['2026-11-09 18:05', 'GS25 수원행궁점', '', '', 12800, 1534700],
    ['2026-11-12 13:15', '다이소 수원점', '', '', 27000, 1507700],
    ['2026-11-16 09:50', '주차장 수원성균관', '', '', 6000, 1501700],
    ['2026-11-16 14:20', '배달의민족', '', '', 58000, 1443700],
    ['2026-11-19 19:40', '교회 강당 대관료', '', '', 100000, 1343700],
    ['2026-11-23 10:02', '11월 헌금', '', 150000, '', 1493700],
    ['2026-11-23 12:30', '이마트24 매산점', '', '', 9900, 1483800],
    ['2026-11-27 15:00', '인쇄비', '우리동네문구', '', 15000, 1468800],
    ['2026-11-30 16:45', '카페 어니언', '', '', 21000, 1447800]
  ];

  /* -------------------------------------------------------
     3. 헤더 별칭 (은행마다 이름이 다름)
     ------------------------------------------------------- */
  var HEADER_ALIASES = {
    date: ['거래일시', '거래일자', '거래일', '거래년월일', '거래날짜', '일시', '날짜', '일자',
      '이용일자', '이용일', '승인일자', '승인일', '거래년월'],
    time: ['거래시간', '거래시각', '시간'],
    desc: ['적요', '내용', '거래내용', '내역', '사용내역', '거래기록사항', '기록내용', '상세내용',
      '적요내용', '거래적요', '사용처', '가맹점명', '가맹점'],
    counterparty: ['거래처', '입금자', '입금자명', '보낸분', '보내는분', '받는분', '예금주',
      '상대계좌예금주명', '입금의뢰인', '상대방', '거래상대방', '수취인'],
    deposit: ['입금액', '입금', '맡긴금액', '맡긴돈', '예금액', '입금금액', '수입', '수입액'],
    withdrawal: ['출금액', '출금', '찾은금액', '찾은돈', '지급액', '출금금액', '지출', '지출액'],
    amount: ['거래금액', '금액', '승인금액', '사용금액', '결제금액', '이용금액', '거래액', '정산금액'],
    type: ['입출금구분', '입출구분', '입출금', '거래구분', '구분', '입출'],
    balance: ['거래후잔액', '잔액', '남은금액', '잔고', '거래후잔고'],
    memo: ['메모', '비고', '참고', '적요메모']
  };

  /* -------------------------------------------------------
     4. 순수 유틸
     ------------------------------------------------------- */
  function str(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/\u00a0/g, ' ').trim();
  }

  function isEmptyRow(row) {
    if (!row || !row.length) return true;
    for (var i = 0; i < row.length; i++) {
      if (str(row[i]) !== '') return false;
    }
    return true;
  }

  // 숫자 파싱: '1,234', '1,234원', '(12,000)', '△500', -500, 1234.5
  function parseAmount(value) {
    if (value === null || value === undefined || value === '') return null;
    if (typeof value === 'number') return isFinite(value) ? value : null;

    var s = String(value).trim();
    if (!s) return null;

    var negative = false;
    if (/^\(.*\)$/.test(s)) {
      negative = true;
      s = s.slice(1, -1);
    }
    s = s.replace(/[₩￦원\s]/g, '');
    if (/^[△▲\-−–]/.test(s)) {
      negative = true;
      s = s.replace(/^[△▲\-−–]+/, '');
    }
    s = s.replace(/[△▲]/g, '');
    if (!s) return null;

    if (s.indexOf(',') !== -1) {
      s = s.replace(/,/g, '');
    } else if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
      // 1.234 처럼 마침표를 천 단위로 쓴 경우
      s = s.replace(/\./g, '');
    }
    s = s.replace(/[^\d.\-]/g, '');
    if (!s || !/^\d*\.?\d+$/.test(s)) return null;

    var n = parseFloat(s);
    if (!isFinite(n)) return null;
    return negative ? -n : n;
  }

  function toDate(y, m, d, hh, mm, ss) {
    if (!(m >= 1 && m <= 12) || !(d >= 1 && d <= 31)) return null;
    var dt = new Date(y, m - 1, d, hh || 0, mm || 0, ss || 0);
    if (isNaN(dt.getTime()) || dt.getMonth() !== m - 1 || dt.getDate() !== d) return null;
    return dt;
  }

  // 엑셀 일련번호 / '2026-11-03 14:22' / '2026.11.03' / '26.11.03' / '20261103'
  function parseDateValue(value) {
    if (value instanceof Date) return isNaN(value.getTime()) ? null : value;

    if (typeof value === 'number') {
      if (value >= 20000000 && value <= 21000000) return parseDateValue(String(value));
      if (value >= 20000 && value <= 80000) {
        var ms = Math.round((value - 25569) * 86400000);
        var utc = new Date(ms);
        if (isNaN(utc.getTime())) return null;
        return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate(),
          utc.getUTCHours(), utc.getUTCMinutes(), utc.getUTCSeconds());
      }
      return null;
    }

    var s = str(value);
    if (!s) return null;
    var m;

    // 2026-11-03 14:22(:10) · 2026.11.03 · 2026년 11월 3일
    m = s.match(/^(\d{4})[.\-\/\s년]+(\d{1,2})[.\-\/\s월]+(\d{1,2})일?(?:[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) return toDate(+m[1], +m[2], +m[3], m[4] && +m[4], m[5] && +m[5], m[6] && +m[6]);

    // 26.11.03
    m = s.match(/^(\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})(?:[\s]+(\d{1,2}):(\d{2}))?/);
    if (m) {
      var yy = +m[1];
      return toDate(yy > 50 ? 1900 + yy : 2000 + yy, +m[2], +m[3], m[4] && +m[4], m[5] && +m[5], 0);
    }

    // 20261103
    if (/^\d{8}$/.test(s)) return toDate(+s.slice(0, 4), +s.slice(4, 6), +s.slice(6, 8), 0, 0, 0);
    // 261103
    if (/^\d{6}$/.test(s)) {
      var y2 = +s.slice(0, 2);
      return toDate(y2 > 50 ? 1900 + y2 : 2000 + y2, +s.slice(2, 4), +s.slice(4, 6), 0, 0, 0);
    }
    // 14:22 (시간만)
    return null;
  }

  function parseTimeValue(value) {
    var s = str(value);
    var m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
    if (!m) return null;
    return { h: +m[1], m: +m[2], s: m[3] ? +m[3] : 0 };
  }

  function hasTimePart(d) {
    return !!(d && (d.getHours() || d.getMinutes() || d.getSeconds()));
  }

  /* ---------- 텍스트(붙여넣기/CSV) 파싱 ---------- */
  function detectDelimiter(text) {
    var lines = String(text).split(/\r?\n/).filter(function (l) { return l.trim() !== ''; }).slice(0, 6);
    var tabs = 0, commas = 0, semis = 0;
    lines.forEach(function (l) {
      tabs += (l.match(/\t/g) || []).length;
      commas += (l.match(/,/g) || []).length;
      semis += (l.match(/;/g) || []).length;
    });
    if (tabs > 0 && tabs >= commas && tabs >= semis) return '\t';
    if (semis > commas) return ';';
    return ',';
  }

  function parseDelimitedText(text, delimiter) {
    var delim = delimiter || detectDelimiter(text);
    var src = String(text).replace(/^\uFEFF/, '');
    var rows = [], row = [], field = '', inQuotes = false;

    for (var i = 0; i < src.length; i++) {
      var ch = src.charAt(i);
      if (inQuotes) {
        if (ch === '"') {
          if (src.charAt(i + 1) === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else {
          field += ch;
        }
        continue;
      }
      if (ch === '"' && field === '') { inQuotes = true; }
      else if (ch === delim) { row.push(field); field = ''; }
      else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
      else if (ch === '\r') { /* skip */ }
      else field += ch;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }

    return rows.filter(function (r) {
      return r.some(function (c) { return str(c) !== ''; });
    });
  }

  /* ---------- 헤더 인식 ---------- */
  function normHeader(value) {
    return String(value === null || value === undefined ? '' : value)
      .toLowerCase()
      .replace(/\([^)]*\)|\[[^\]]*\]/g, '')
      .replace(/\s+/g, '')
      .replace(/[:：·]/g, '')
      .replace(/원$/, '')
      .replace(/krw$/, '');
  }

  function aliasScore(normalized, field) {
    var aliases = HEADER_ALIASES[field];
    if (!normalized) return 0;
    for (var i = 0; i < aliases.length; i++) if (normalized === aliases[i]) return 3;
    for (var j = 0; j < aliases.length; j++) if (normalized.indexOf(aliases[j]) === 0) return 2;
    for (var k = 0; k < aliases.length; k++) if (normalized.indexOf(aliases[k]) !== -1) return 1;
    return 0;
  }

  // 한 행을 열 이름 → 열 번호 맵으로
  function mapHeaderRow(row) {
    var best = {}; // field -> {index, score}
    (row || []).forEach(function (cell, index) {
      var n = normHeader(cell);
      if (!n) return;
      var winner = { field: null, score: 0 };
      Object.keys(HEADER_ALIASES).forEach(function (field) {
        var s = aliasScore(n, field);
        if (s > winner.score) winner = { field: field, score: s };
      });
      if (!winner.field || winner.score < 2) return;
      var prev = best[winner.field];
      if (!prev || winner.score > prev.score) best[winner.field] = { index: index, score: winner.score };
    });

    var map = {};
    Object.keys(best).forEach(function (f) { map[f] = best[f].index; });

    // 여러 열이 같은 필드로 몰리지 않게 중복 제거 (점수가 높은 쪽 유지)
    var used = {};
    var ordered = Object.keys(best).sort(function (a, b) { return best[b].score - best[a].score; });
    var clean = {};
    ordered.forEach(function (f) {
      var idx = best[f].index;
      if (used[idx]) return;
      used[idx] = true;
      clean[f] = idx;
    });
    return clean;
  }

  function findHeaderRow(rows) {
    var limit = Math.min(rows.length, 25);
    var bestRow = -1, bestMap = null, bestScore = 0;

    for (var i = 0; i < limit; i++) {
      var map = mapHeaderRow(rows[i]);
      var hasDate = map.date !== undefined;
      var hasMoney = map.deposit !== undefined || map.withdrawal !== undefined || map.amount !== undefined;
      if (!hasDate || !hasMoney) continue;
      var score = Object.keys(map).length + (hasMoney ? 2 : 0);
      if (score > bestScore) { bestScore = score; bestRow = i; bestMap = map; }
    }
    return bestRow === -1 ? null : { index: bestRow, map: bestMap };
  }

  /* ---------- 행 → 거래 ---------- */
  function cell(row, index) {
    if (index === undefined || index === null) return '';
    return row[index];
  }

  function rowsToTransactions(rows, categories) {
    var result = { ok: false, transactions: [], warnings: [], error: '', headerIndex: -1 };
    if (!rows || !rows.length) {
      result.error = '읽을 수 있는 행이 없습니다. 파일 형식을 확인해 주세요.';
      return result;
    }

    var head = findHeaderRow(rows);
    if (!head) {
      result.error = '거래 내역 표를 찾지 못했습니다. 첫 줄에 “거래일시 / 적요 / 입금액 / 출금액” 같은 열 이름이 있어야 합니다.';
      return result;
    }

    var map = head.map;
    var txs = [];
    var skipped = 0;
    var carriedDate = null;
    var carriedTime = null;

    for (var i = head.index + 1; i < rows.length; i++) {
      var row = rows[i];
      if (isEmptyRow(row)) continue;

      var dateRaw = cell(row, map.date);
      var date = parseDateValue(dateRaw);

      // 합계·총계 같은 요약 줄은 거래가 아님 (날짜가 있는 줄은 제외)
      if (!date) {
        var label = str(dateRaw) || str(row[0]);
        if (/^(합계|총계|소계|계좌|조회결과|위와\s*같이|총\s*합계|계$)/.test(label)) { skipped++; continue; }
      }

      var timeRaw = map.time !== undefined ? cell(row, map.time) : '';
      var time = parseTimeValue(timeRaw);

      if (!date && carriedDate) {
        // 날짜가 비어 있는 이어지는 행은 직전 날짜를 사용
        date = carriedDate;
      } else if (date) {
        carriedDate = date;
      }
      if (date && time) {
        date = new Date(date.getFullYear(), date.getMonth(), date.getDate(), time.h, time.m, time.s);
      } else if (date && carriedTime) {
        date = new Date(date.getFullYear(), date.getMonth(), date.getDate(),
          carriedTime.h, carriedTime.m, carriedTime.s);
      }
      if (time) carriedTime = time;

      var desc = str(cell(row, map.desc));
      // 적요가 '합계' 같은 요약어인 줄은 집계 줄로 본다
      if (/^(합\s*계|총\s*계|소\s*계|total)$/i.test(desc)) { skipped++; continue; }
      var counterparty = map.counterparty !== undefined && map.counterparty !== map.desc
        ? str(cell(row, map.counterparty)) : '';
      var memo = map.memo !== undefined ? str(cell(row, map.memo)) : '';

      var deposit = map.deposit !== undefined ? parseAmount(cell(row, map.deposit)) : null;
      var withdrawal = map.withdrawal !== undefined ? parseAmount(cell(row, map.withdrawal)) : null;
      var amount = null;
      var direction = null;

      if ((deposit !== null && deposit !== 0) || (withdrawal !== null && withdrawal !== 0)) {
        if (deposit !== null && deposit !== 0) { direction = 'in'; amount = Math.abs(deposit); }
        else { direction = 'out'; amount = Math.abs(withdrawal); }
      } else if (map.amount !== undefined) {
        var raw = parseAmount(cell(row, map.amount));
        if (raw === null) raw = 0;
        var typeText = map.type !== undefined ? str(cell(row, map.type)) : '';
        if (/입금|수입|대변|매입|받/.test(typeText)) direction = 'in';
        else if (/출금|지출|차변|매출|보냄|송금/.test(typeText)) direction = 'out';
        else if (raw < 0) direction = 'out';
        else if (raw > 0) direction = 'in';
        amount = Math.abs(raw);
      }

      if (amount === null || amount === 0) {
        if (!desc && !counterparty) continue;
        skipped++;
        continue;
      }

      var balance = map.balance !== undefined ? parseAmount(cell(row, map.balance)) : null;

      txs.push({
        id: 't' + i,
        rawIndex: i,
        date: date,
        hasTime: hasTimePart(date),
        desc: desc || counterparty || '(적요 없음)',
        counterparty: counterparty,
        memo: memo,
        direction: direction,
        amount: amount,
        balance: balance,
        category: 'etc',
        manual: false
      });
    }

    if (!txs.length) {
      result.error = '거래 행을 읽지 못했습니다. 열 이름과 금액 형식을 확인해 주세요.';
      return result;
    }

    if (skipped > 0) {
      result.warnings.push('금액을 읽지 못한 ' + skipped + '개 행은 제외했습니다.');
    }
    var noDate = txs.filter(function (t) { return !t.date; }).length;
    if (noDate > 0) {
      result.warnings.push('날짜를 읽지 못한 ' + noDate + '건은 목록 맨 아래에 표시됩니다.');
    }

    var sorted = sortByDate(txs);
    sorted = applyRules(sorted, categories || DEFAULT_CATEGORIES);

    result.ok = true;
    result.transactions = sorted;
    result.headerIndex = head.index;
    return result;
  }

  function sortByDate(txs) {
    return txs.slice().sort(function (a, b) {
      if (a.date && b.date) return (a.date - b.date) || (a.rawIndex - b.rawIndex);
      if (a.date && !b.date) return -1;
      if (!a.date && b.date) return 1;
      return a.rawIndex - b.rawIndex;
    });
  }

  /* ---------- 자동 분류 ---------- */
  function categorize(tx, categories) {
    var cats = categories || DEFAULT_CATEGORIES;
    var text = [tx.desc, tx.counterparty, tx.memo]
      .filter(Boolean).join(' ')
      .toLowerCase()
      .replace(/\s+/g, '');
    if (!text) return 'etc';

    var bestId = 'etc', bestLen = 0;
    cats.forEach(function (cat) {
      (cat.keywords || []).forEach(function (kw) {
        var k = String(kw).toLowerCase().replace(/\s+/g, '');
        if (!k || k.length <= bestLen) return;
        if (text.indexOf(k) !== -1) { bestId = cat.id; bestLen = k.length; }
      });
    });
    return bestId;
  }

  function applyRules(txs, categories, options) {
    var keepManual = options && options.keepManual;
    return txs.map(function (tx) {
      if (keepManual && tx.manual) return tx;
      var copy = Object.assign({}, tx, { category: categorize(tx, categories), manual: false });
      return copy;
    });
  }

  /* ---------- 집계 ---------- */
  function summarize(txs) {
    var income = 0, expense = 0, inCount = 0, outCount = 0;
    txs.forEach(function (t) {
      if (t.direction === 'in') { income += t.amount; inCount++; }
      else { expense += t.amount; outCount++; }
    });
    income = Math.round(income * 100) / 100;
    expense = Math.round(expense * 100) / 100;

    var balance = null;
    for (var i = txs.length - 1; i >= 0; i--) {
      if (typeof txs[i].balance === 'number' && isFinite(txs[i].balance)) { balance = txs[i].balance; break; }
    }

    return {
      income: income,
      expense: expense,
      net: Math.round((income - expense) * 100) / 100,
      count: txs.length,
      inCount: inCount,
      outCount: outCount,
      balance: balance,
      hasBalance: balance !== null,
      finalBalance: balance !== null ? balance : Math.round((income - expense) * 100) / 100
    };
  }

  function categoryBreakdown(txs, categories) {
    var cats = categories || DEFAULT_CATEGORIES;
    var buckets = {};
    cats.forEach(function (c) {
      buckets[c.id] = { id: c.id, name: c.name, color: c.color, count: 0, income: 0, expense: 0 };
    });

    txs.forEach(function (t) {
      var b = buckets[t.category] || buckets.etc;
      b.count++;
      if (t.direction === 'in') b.income += t.amount;
      else b.expense += t.amount;
    });

    var list = Object.keys(buckets).map(function (k) {
      var b = buckets[k];
      b.income = Math.round(b.income * 100) / 100;
      b.expense = Math.round(b.expense * 100) / 100;
      b.net = Math.round((b.income - b.expense) * 100) / 100;
      b.total = b.income + b.expense;
      return b;
    }).filter(function (b) { return b.count > 0; });

    var grand = list.reduce(function (sum, b) { return sum + b.total; }, 0);

    // 비중은 반올림 오차 없이 합이 100이 되도록 (최대 나머지법)
    if (grand > 0 && list.length) {
      var raw = list.map(function (b) { return (b.total / grand) * 100; });
      var floors = raw.map(function (v) { return Math.floor(v); });
      var left = 100 - floors.reduce(function (a, b) { return a + b; }, 0);
      var order = raw.map(function (v, i) { return { i: i, frac: v - floors[i] }; })
        .sort(function (a, b) { return b.frac - a.frac; });
      for (var k = 0; k < order.length && left > 0; k++) { floors[order[k].i] += 1; left--; }
      list.forEach(function (b, i) { b.share = floors[i]; });
    } else {
      list.forEach(function (b) { b.share = 0; });
    }

    list.sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name, 'ko'); });
    return { list: list, total: grand };
  }

  /* ---------- 보고서 데이터 ---------- */
  function buildReportAOA(input) {
    var summary = input.summary;
    var breakdown = input.breakdown || [];
    var rows = [];

    rows.push(['회계결산 보고서']);
    rows.push([]);
    rows.push(['모임·단체', input.org || '']);
    rows.push(['결산 기간', input.period || '']);
    rows.push(['작성일', input.written || '']);
    rows.push(['거래 건수', summary.count, '건']);
    rows.push([]);
    rows.push(['구분', '금액(원)']);
    rows.push(['총수입', summary.income]);
    rows.push(['총지출', summary.expense]);
    rows.push([summary.hasBalance ? '기말 잔액' : '차액(수입−지출)', summary.finalBalance]);
    rows.push([]);
    rows.push(['분류', '건수', '수입(원)', '지출(원)', '순액(원)', '비중(%)']);
    breakdown.forEach(function (b) {
      rows.push([b.name, b.count, b.income, b.expense, b.net, b.share]);
    });
    rows.push(['합계', summary.count, summary.income, summary.expense, summary.net, 100]);
    rows.push([]);
    rows.push(['※ 모든 금액은 원(KRW) 단위입니다.']);
    rows.push(['※ 결산한장에서 생성했습니다. 통장 내역은 서버로 전송되지 않고 브라우저에서만 처리되었습니다.']);
    return rows;
  }

  function buildDetailAOA(txs, categories) {
    var nameById = {};
    (categories || DEFAULT_CATEGORIES).forEach(function (c) { nameById[c.id] = c.name; });

    var rows = [['연번', '거래일시', '적요', '거래처', '메모', '입금(원)', '출금(원)', '잔액(원)', '분류']];
    txs.forEach(function (t, i) {
      rows.push([
        i + 1,
        formatDateTime(t.date),
        t.desc || '',
        t.counterparty || '',
        t.memo || '',
        t.direction === 'in' ? t.amount : '',
        t.direction === 'out' ? t.amount : '',
        typeof t.balance === 'number' ? t.balance : '',
        nameById[t.category] || '기타'
      ]);
    });
    return rows;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function formatDateDot(d) {
    if (!d) return '';
    return d.getFullYear() + '.' + pad2(d.getMonth() + 1) + '.' + pad2(d.getDate());
  }

  function formatDateTime(d) {
    if (!d) return '';
    var base = formatDateDot(d);
    if (hasTimePart(d)) base += ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
    return base;
  }

  function buildSampleRows() {
    return SAMPLE_ROWS.map(function (r) { return r.slice(); });
  }

  /* -------------------------------------------------------
     5. 내보내기용 순수 코어 노출 (node 테스트)
     ------------------------------------------------------- */
  var CORE = {
    SITE: SITE,
    DEFAULT_CATEGORIES: DEFAULT_CATEGORIES,
    SAMPLE_ROWS: SAMPLE_ROWS,
    HEADER_ALIASES: HEADER_ALIASES,
    str: str,
    parseAmount: parseAmount,
    parseDateValue: parseDateValue,
    parseTimeValue: parseTimeValue,
    detectDelimiter: detectDelimiter,
    parseDelimitedText: parseDelimitedText,
    normHeader: normHeader,
    mapHeaderRow: mapHeaderRow,
    findHeaderRow: findHeaderRow,
    rowsToTransactions: rowsToTransactions,
    sortByDate: sortByDate,
    categorize: categorize,
    applyRules: applyRules,
    summarize: summarize,
    categoryBreakdown: categoryBreakdown,
    buildReportAOA: buildReportAOA,
    buildDetailAOA: buildDetailAOA,
    buildSampleRows: buildSampleRows,
    formatDateDot: formatDateDot,
    formatDateTime: formatDateTime
  };

  /* -------------------------------------------------------
     6. 브라우저 UI
     ------------------------------------------------------- */
  function init() {
    var $ = function (id) { return document.getElementById(id); };

    var dom = {
      fileInput: $('fileInput'), dropZone: $('dropZone'),
      tabFile: $('tabFile'), tabPaste: $('tabPaste'),
      panelFile: $('panelFile'), panelPaste: $('panelPaste'),
      pasteArea: $('pasteArea'), pasteParseBtn: $('pasteParseBtn'),
      sampleBtn: $('sampleBtn'), heroSampleBtn: $('heroSampleBtn'),
      noticeBar: $('noticeBar'),
      workspace: $('workspace'), sourceLine: $('sourceLine'),
      orgInput: $('orgInput'), periodInput: $('periodInput'),
      sumIncome: $('sumIncome'), sumIncomeNote: $('sumIncomeNote'),
      sumExpense: $('sumExpense'), sumExpenseNote: $('sumExpenseNote'),
      sumBalance: $('sumBalance'), sumBalanceNote: $('sumBalanceNote'), sumBalanceLabel: $('sumBalanceLabel'),
      sumCount: $('sumCount'), sumCountNote: $('sumCountNote'),
      breakdownBody: $('breakdownBody'), breakdownFoot: $('breakdownFoot'),
      chartList: $('chartList'),
      rulesPanel: $('rulesPanel'), rulesList: $('rulesList'),
      reapplyBtn: $('reapplyBtn'), resetRulesBtn: $('resetRulesBtn'),
      tableBody: $('tableBody'), rowCount: $('rowCount'),
      searchInput: $('searchInput'), filterChip: $('filterChip'), filterChipLabel: $('filterChipLabel'),
      exportXlsxBtn: $('exportXlsxBtn'), printBtn: $('printBtn'),
      resetBtn: $('resetBtn'), printReport: $('printReport'),
      toastHost: $('toastHost'), footYear: $('footYear'),
      donateBtn: $('donateBtn'), contactBtn: $('contactBtn'), adBtn: $('adBtn')
    };

    var state = {
      txs: [],
      categories: loadCategories(),
      org: loadOrg(),
      period: '',
      periodTouched: false,
      source: '',
      filterCat: null,
      query: '',
      lastDeleted: null
    };

    /* -------- 저장/불러오기 -------- */
    function safeStorage() {
      try { return window.localStorage; } catch (e) { return null; }
    }
    function loadCategories() {
      var base = DEFAULT_CATEGORIES.map(function (c) {
        return { id: c.id, name: c.name, color: c.color, keywords: c.keywords.slice() };
      });
      var store = safeStorage();
      if (!store) return base;
      try {
        var saved = JSON.parse(store.getItem('gyeolsan.categories.v1') || 'null');
        if (!saved) return base;
        base.forEach(function (c) {
          if (Array.isArray(saved[c.id])) c.keywords = saved[c.id].map(String);
        });
      } catch (e) { /* 무시 */ }
      return base;
    }
    function saveCategories() {
      var store = safeStorage();
      if (!store) return;
      var out = {};
      state.categories.forEach(function (c) { out[c.id] = c.keywords; });
      try { store.setItem('gyeolsan.categories.v1', JSON.stringify(out)); } catch (e) { /* 무시 */ }
    }
    function loadOrg() {
      var store = safeStorage();
      if (!store) return '';
      try { return store.getItem('gyeolsan.org.v1') || ''; } catch (e) { return ''; }
    }
    function saveOrg() {
      var store = safeStorage();
      if (!store) return;
      try { store.setItem('gyeolsan.org.v1', state.org); } catch (e) { /* 무시 */ }
    }

    /* -------- 숫자/텍스트 포맷 -------- */
    var nf = new Intl.NumberFormat('ko-KR');
    function fmtNum(n) {
      if (typeof n !== 'number' || !isFinite(n)) return '0';
      return nf.format(Math.round(n));
    }
    function fmtWon(n) { return fmtNum(n) + '원'; }
    function esc(s) {
      return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) {
        return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
      });
    }
    function catById(id) {
      for (var i = 0; i < state.categories.length; i++) if (state.categories[i].id === id) return state.categories[i];
      return state.categories[state.categories.length - 1];
    }

    /* -------- 토스트 -------- */
    function toast(message, options) {
      var opts = options || {};
      var el = document.createElement('div');
      el.className = 'toast' + (opts.error ? ' is-error' : '');
      var span = document.createElement('span');
      span.textContent = message;
      el.appendChild(span);

      if (opts.actionLabel && typeof opts.onAction === 'function') {
        var btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'toast-action';
        btn.textContent = opts.actionLabel;
        btn.addEventListener('click', function () {
          opts.onAction();
          remove();
        });
        el.appendChild(btn);
      }
      dom.toastHost.appendChild(el);
      var timer = setTimeout(remove, opts.actionLabel ? 7000 : 3600);
      function remove() {
        clearTimeout(timer);
        if (el.parentNode) el.parentNode.removeChild(el);
      }
    }

    /* -------- 안내 문구 -------- */
    function showNotice(text, isError) {
      if (!text) { dom.noticeBar.classList.add('is-hidden'); dom.noticeBar.textContent = ''; return; }
      dom.noticeBar.classList.remove('is-hidden');
      dom.noticeBar.classList.toggle('is-error', !!isError);
      dom.noticeBar.textContent = text;
    }

    /* -------- 파일 읽기 -------- */
    function decodeBytes(buffer) {
      var bytes = new Uint8Array(buffer);
      if (bytes.length >= 3 && bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
        return new TextDecoder('utf-8').decode(bytes.subarray(3));
      }
      if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
        return new TextDecoder('utf-16le').decode(bytes.subarray(2));
      }
      if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
        return new TextDecoder('utf-16be').decode(bytes.subarray(2));
      }
      try {
        return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
      } catch (e) {
        try { return new TextDecoder('euc-kr').decode(bytes); }
        catch (e2) { return new TextDecoder('utf-8').decode(bytes); }
      }
    }

    function rowsFromHtml(text) {
      if (typeof DOMParser === 'undefined') return null;
      try {
        var doc = new DOMParser().parseFromString(text, 'text/html');
        var table = doc.querySelector('table');
        if (!table) return null;
        return Array.prototype.map.call(table.rows, function (tr) {
          return Array.prototype.map.call(tr.cells, function (td) {
            return (td.innerText || td.textContent || '').trim();
          });
        });
      } catch (e) { return null; }
    }

    function readFile(file) {
      return file.arrayBuffer().then(function (buffer) {
        var b = new Uint8Array(buffer);
        var isZip = b[0] === 0x50 && b[1] === 0x4B;
        var isOle = b[0] === 0xD0 && b[1] === 0xCF && b[2] === 0x11 && b[3] === 0xE0;

        if (isZip || isOle) {
          if (typeof XLSX === 'undefined') {
            throw new Error('엑셀 라이브러리를 불러오지 못했습니다. 인터넷 연결을 확인하시거나, 엑셀에서 CSV로 저장해 붙여넣어 주세요.');
          }
          var wb = XLSX.read(b, { type: 'array', cellDates: true });
          var name = wb.SheetNames[0];
          for (var i = 0; i < wb.SheetNames.length; i++) {
            var ws0 = wb.Sheets[wb.SheetNames[i]];
            if (ws0 && ws0['!ref'] && XLSX.utils.decode_range(ws0['!ref']).e.r > 1) { name = wb.SheetNames[i]; break; }
          }
          var ws = wb.Sheets[name];
          if (!ws) throw new Error('시트를 읽지 못했습니다.');
          return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: false });
        }

        var text = decodeBytes(buffer);
        if (/<table[\s>]/i.test(text)) {
          var htmlRows = rowsFromHtml(text);
          if (htmlRows && htmlRows.length) return htmlRows;
        }
        return parseDelimitedText(text);
      });
    }

    /* -------- 데이터 적용 -------- */
    function applyParsed(parsed, sourceLabel, options) {
      if (!parsed.ok) {
        showNotice(parsed.error, true);
        return false;
      }
      state.txs = parsed.transactions;
      state.source = sourceLabel;
      state.filterCat = null;
      state.query = '';
      dom.searchInput.value = '';

      var dates = state.txs.map(function (t) { return t.date; }).filter(Boolean);
      state.period = dates.length
        ? formatDateDot(new Date(Math.min.apply(null, dates))) + ' ~ ' + formatDateDot(new Date(Math.max.apply(null, dates)))
        : '';
      state.periodTouched = false;

      if (options && options.org && !state.org) {
        state.org = options.org;
        saveOrg();
      }

      showNotice(parsed.warnings.length ? parsed.warnings.join(' ') : '');
      render();
      dom.workspace.classList.remove('is-hidden');
      if (!options || options.scroll !== false) {
        dom.workspace.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      toast(state.txs.length + '건을 불러왔습니다.');
      return true;
    }

    function handleFile(file) {
      if (!file) return;
      if (file.size > 5 * 1024 * 1024) {
        toast('5MB 이하 파일만 올릴 수 있습니다.', { error: true });
        return;
      }
      readFile(file).then(function (rows) {
        var parsed = rowsToTransactions(rows, state.categories);
        if (parsed.ok) applyParsed(parsed, file.name);
        else showNotice(parsed.error, true);
      }).catch(function (err) {
        showNotice(err && err.message ? err.message : '파일을 읽지 못했습니다.', true);
      });
    }

    function loadSample() {
      var parsed = rowsToTransactions(buildSampleRows(), state.categories);
      applyParsed(parsed, '샘플 데이터 (교회 청년회 11월)', { org: state.org || '성수교회 청년회' });
    }

    /* -------- 렌더 -------- */
    function render() {
      if (!state.txs.length) {
        dom.workspace.classList.add('is-hidden');
        renderPrint();
        return;
      }
      var summary = summarize(state.txs);
      var breakdown = categoryBreakdown(state.txs, state.categories);

      dom.sourceLine.textContent = state.source + ' · ' + state.txs.length + '건';
      if (document.activeElement !== dom.orgInput) dom.orgInput.value = state.org;
      if (!state.periodTouched && document.activeElement !== dom.periodInput) {
        dom.periodInput.value = state.period;
      }

      dom.sumIncome.textContent = fmtWon(summary.income);
      dom.sumIncomeNote.textContent = summary.inCount + '건';
      dom.sumExpense.textContent = fmtWon(summary.expense);
      dom.sumExpenseNote.textContent = summary.outCount + '건';
      dom.sumBalanceLabel.textContent = summary.hasBalance ? '기말 잔액' : '차액';
      dom.sumBalance.textContent = fmtWon(summary.finalBalance);
      dom.sumBalanceNote.textContent = summary.hasBalance ? '통장 거래후잔액 기준' : '총수입 − 총지출';
      dom.sumCount.textContent = summary.count + '건';
      dom.sumCountNote.textContent = '수입 ' + summary.inCount + ' · 지출 ' + summary.outCount;

      renderBreakdown(breakdown);
      renderChart(breakdown);
      renderRules();
      renderTable();
      renderPrint();
    }

    function renderBreakdown(breakdown) {
      var html = '';
      breakdown.list.forEach(function (b) {
        html += '<tr class="is-clickable" data-cat="' + esc(b.id) + '">' +
          '<td><span class="cat-name"><span class="cat-dot" style="background:' + esc(b.color) + '"></span>' + esc(b.name) + '</span></td>' +
          '<td class="num">' + b.count + '</td>' +
          '<td class="num ' + (b.income ? 'amt-in' : 'amt-zero') + '">' + (b.income ? fmtNum(b.income) : '—') + '</td>' +
          '<td class="num ' + (b.expense ? 'amt-out' : 'amt-zero') + '">' + (b.expense ? fmtNum(b.expense) : '—') + '</td>' +
          '<td class="num ' + (b.net > 0 ? 'amt-in' : b.net < 0 ? 'amt-out' : 'amt-zero') + '">' + (b.net ? fmtNum(b.net) : '—') + '</td>' +
          '</tr>';
      });
      dom.breakdownBody.innerHTML = html;

      var s = summarize(state.txs);
      dom.breakdownFoot.innerHTML = '<tr>' +
        '<td>합계</td><td class="num">' + s.count + '</td>' +
        '<td class="num amt-in">' + fmtNum(s.income) + '</td>' +
        '<td class="num amt-out">' + fmtNum(s.expense) + '</td>' +
        '<td class="num">' + fmtNum(s.net) + '</td></tr>';
    }

    function renderChart(breakdown) {
      var max = breakdown.list.reduce(function (m, b) { return Math.max(m, b.total); }, 0);
      var html = breakdown.list.map(function (b) {
        var width = max > 0 ? Math.max(2, Math.round((b.total / max) * 100)) : 0;
        return '<li class="chart-row">' +
          '<div class="chart-head">' +
          '<span class="chart-name"><span class="cat-dot" style="background:' + esc(b.color) + '"></span>' + esc(b.name) + '</span>' +
          '<span class="chart-val">' + fmtNum(b.total) + '원 · ' + b.share + '%</span>' +
          '</div>' +
          '<div class="chart-track"><span class="chart-bar" style="width:' + width + '%;background:' + esc(b.color) + '"></span></div>' +
          '</li>';
      }).join('');
      dom.chartList.innerHTML = html || '<li class="hint">표시할 내역이 없습니다.</li>';
    }

    function renderRules() {
      dom.rulesList.innerHTML = state.categories.map(function (c) {
        var isEtc = c.id === 'etc';
        return '<div class="rule-row">' +
          '<span class="rule-name"><span class="cat-dot" style="background:' + esc(c.color) + '"></span>' + esc(c.name) + '</span>' +
          '<input type="text" data-cat="' + esc(c.id) + '" value="' + esc(c.keywords.join(', ')) + '"' +
          (isEtc ? ' disabled placeholder="자동 분류에서 남은 내역"' : ' placeholder="키워드를 쉼표로 구분"') + ' />' +
          '</div>';
      }).join('');
    }

    function visibleTxs() {
      var q = state.query.trim().toLowerCase();
      return state.txs.filter(function (t) {
        if (state.filterCat && t.category !== state.filterCat) return false;
        if (!q) return true;
        var hay = (t.desc + ' ' + t.counterparty + ' ' + t.memo + ' ' + catById(t.category).name).toLowerCase();
        return hay.indexOf(q) !== -1;
      });
    }

    function dateLabel(d) {
      if (!d) return '—';
      var spansYears = state.txs.some(function (t) {
        return t.date && t.date.getFullYear() !== (state.txs[0].date ? state.txs[0].date.getFullYear() : d.getFullYear());
      });
      if (spansYears) return formatDateDot(d);
      return pad2(d.getMonth() + 1) + '.' + pad2(d.getDate());
    }

    function renderTable() {
      var list = visibleTxs();
      var html = list.map(function (t) {
        var cat = catById(t.category);
        var sub = [t.desc !== t.counterparty ? t.counterparty : '', t.memo].filter(Boolean).join(' · ');
        var options = state.categories.map(function (c) {
          return '<option value="' + esc(c.id) + '"' + (c.id === t.category ? ' selected' : '') + '>' + esc(c.name) + '</option>';
        }).join('');

        return '<tr data-id="' + esc(t.id) + '">' +
          '<td><span class="row-date" title="' + esc(formatDateTime(t.date)) + '">' +
          '<span class="d">' + esc(dateLabel(t.date)) + '</span>' +
          (t.hasTime ? '<span class="t">' + pad2(t.date.getHours()) + ':' + pad2(t.date.getMinutes()) + '</span>' : '') +
          '</span></td>' +
          '<td><span class="row-desc"><span class="main">' + esc(t.desc) + '</span>' +
          (sub ? '<span class="sub">' + esc(sub) + '</span>' : '') + '</span></td>' +
          '<td class="num ' + (t.direction === 'in' ? 'amt-in' : 'amt-zero') + '">' +
          (t.direction === 'in' ? fmtNum(t.amount) : '—') + '</td>' +
          '<td class="num ' + (t.direction === 'out' ? 'amt-out' : 'amt-zero') + '">' +
          (t.direction === 'out' ? fmtNum(t.amount) : '—') + '</td>' +
          '<td class="num col-bal">' + (typeof t.balance === 'number' ? fmtNum(t.balance) : '—') + '</td>' +
          '<td><span class="cat-cell"><span class="cat-dot" style="background:' + esc(cat.color) + '"></span>' +
          '<select class="cat-select" aria-label="분류 변경: ' + esc(t.desc) + '">' + options + '</select></span></td>' +
          '<td><button type="button" class="row-del" aria-label="이 내역 삭제" title="삭제">×</button></td>' +
          '</tr>';
      }).join('');

      if (!list.length) {
        html = '<tr class="empty-row"><td colspan="7">조건에 맞는 내역이 없습니다.</td></tr>';
      }
      dom.tableBody.innerHTML = html;

      var total = state.txs.length;
      dom.rowCount.textContent = list.length === total
        ? total + '건'
        : list.length + '건 표시 / 전체 ' + total + '건';

      if (state.filterCat) {
        dom.filterChip.classList.remove('is-hidden');
        dom.filterChipLabel.textContent = catById(state.filterCat).name;
      } else {
        dom.filterChip.classList.add('is-hidden');
      }
    }

    /* -------- 인쇄 보고서 -------- */
    function renderPrint() {
      if (!state.txs.length) { dom.printReport.innerHTML = ''; return; }
      var s = summarize(state.txs);
      var bd = categoryBreakdown(state.txs, state.categories);
      var org = state.org || dom.orgInput.value || '○○ 모임';
      var period = dom.periodInput.value || state.period;
      var written = formatDateDot(new Date());

      var summaryHtml = '<div class="pr-summary-grid">' +
        '<div class="pr-summary-box"><span>총수입</span><strong>' + fmtWon(s.income) + '</strong></div>' +
        '<div class="pr-summary-box"><span>총지출</span><strong>' + fmtWon(s.expense) + '</strong></div>' +
        '<div class="pr-summary-box"><span>' + (s.hasBalance ? '기말 잔액' : '차액') + '</span><strong>' + fmtWon(s.finalBalance) + '</strong></div>' +
        '<div class="pr-summary-box"><span>거래 건수</span><strong>' + s.count + '건</strong></div>' +
        '</div>';

      var bdRows = bd.list.map(function (b) {
        return '<tr><td>' + esc(b.name) + '</td><td class="num">' + b.count + '</td>' +
          '<td class="num">' + (b.income ? fmtNum(b.income) : '—') + '</td>' +
          '<td class="num">' + (b.expense ? fmtNum(b.expense) : '—') + '</td>' +
          '<td class="num">' + (b.net ? fmtNum(b.net) : '—') + '</td>' +
          '<td class="num">' + b.share + '%</td></tr>';
      }).join('');
      bdRows += '<tr class="pr-total"><td>합계</td><td class="num">' + s.count + '</td>' +
        '<td class="num">' + fmtNum(s.income) + '</td><td class="num">' + fmtNum(s.expense) + '</td>' +
        '<td class="num">' + fmtNum(s.net) + '</td><td class="num">100%</td></tr>';

      var detailRows = state.txs.map(function (t, i) {
        return '<tr><td class="num">' + (i + 1) + '</td>' +
          '<td>' + esc(formatDateTime(t.date)) + '</td>' +
          '<td>' + esc(t.desc) + (t.counterparty && t.counterparty !== t.desc ? ' <span style="color:#777">(' + esc(t.counterparty) + ')</span>' : '') + '</td>' +
          '<td class="num">' + (t.direction === 'in' ? fmtNum(t.amount) : '') + '</td>' +
          '<td class="num">' + (t.direction === 'out' ? fmtNum(t.amount) : '') + '</td>' +
          '<td class="num">' + (typeof t.balance === 'number' ? fmtNum(t.balance) : '') + '</td>' +
          '<td>' + esc(catById(t.category).name) + '</td></tr>';
      }).join('');

      dom.printReport.innerHTML =
        '<div class="print-report">' +
        '<header class="pr-head">' +
        '<p class="pr-kicker">회계결산 보고서</p>' +
        '<h1 class="pr-title">' + esc(org) + '</h1>' +
        '<p class="pr-period">' + esc(period || '기간 미지정') + '</p>' +
        '<p class="pr-meta">작성일 ' + written + ' · 거래 ' + s.count + '건 · 결산한장</p>' +
        '</header>' +
        '<section class="pr-section"><h2>1. 수입·지출 요약</h2>' + summaryHtml +
        '<p class="pr-note" style="border:0;margin-top:6px;padding-top:0">' +
        (s.hasBalance ? '※ 잔액은 통장 거래후잔액 기준입니다.' : '※ 잔액은 총수입에서 총지출을 뺀 금액입니다.') +
        '</p></section>' +
        '<section class="pr-section"><h2>2. 분류별 집계</h2>' +
        '<table class="pr-table"><thead><tr><th>분류</th><th class="num">건수</th><th class="num">수입</th>' +
        '<th class="num">지출</th><th class="num">순액</th><th class="num">비중</th></tr></thead><tbody>' +
        bdRows + '</tbody></table></section>' +
        '<section class="pr-section"><h2>3. 거래 상세</h2>' +
        '<table class="pr-table"><thead><tr><th class="num">No</th><th>거래일시</th><th>적요</th>' +
        '<th class="num">입금</th><th class="num">출금</th><th class="num">잔액</th><th>분류</th></tr></thead><tbody>' +
        detailRows + '</tbody></table></section>' +
        '<p class="pr-note">※ 모든 금액은 원(KRW) 단위입니다. 본 보고서는 이용자의 브라우저에서 생성되었으며, 통장 내역은 서버로 전송되지 않았습니다.</p>' +
        '<div class="pr-sign"><span>작성자 ______________</span><span>확인자 ______________</span></div>' +
        '</div>';
    }

    /* -------- 엑셀 내보내기 -------- */
    function setNumberFormats(ws, aoa, skipCols) {
      aoa.forEach(function (row, r) {
        row.forEach(function (v, c) {
          if (typeof v !== 'number') return;
          if (skipCols && skipCols.indexOf(c) !== -1) return;
          var addr = XLSX.utils.encode_cell({ r: r, c: c });
          if (ws[addr]) ws[addr].z = '#,##0';
        });
      });
    }

    function exportXlsx() {
      if (!state.txs.length) { toast('내보낼 내역이 없습니다.', { error: true }); return; }
      if (typeof XLSX === 'undefined') {
        toast('엑셀 기능을 불러오지 못했습니다. 인터넷 연결을 확인해 주세요.', { error: true });
        return;
      }

      try {
        var s = summarize(state.txs);
        var bd = categoryBreakdown(state.txs, state.categories);
        var org = state.org || dom.orgInput.value || '모임';
        var period = dom.periodInput.value || state.period;

        var wb = XLSX.utils.book_new();

        var reportAoa = buildReportAOA({
          org: org, period: period, written: formatDateDot(new Date()),
          summary: s, breakdown: bd.list
        });
        var wsReport = XLSX.utils.aoa_to_sheet(reportAoa);
        wsReport['!cols'] = [{ wch: 16 }, { wch: 22 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 10 }];
        wsReport['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 5 } }];
        setNumberFormats(wsReport, reportAoa);
        XLSX.utils.book_append_sheet(wb, wsReport, '회계보고');

        var detailAoa = buildDetailAOA(state.txs, state.categories);
        var wsDetail = XLSX.utils.aoa_to_sheet(detailAoa);
        wsDetail['!cols'] = [{ wch: 6 }, { wch: 18 }, { wch: 32 }, { wch: 18 }, { wch: 16 },
          { wch: 12 }, { wch: 12 }, { wch: 14 }, { wch: 12 }];
        setNumberFormats(wsDetail, detailAoa);
        XLSX.utils.book_append_sheet(wb, wsDetail, '상세내역');

        var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        var url = URL.createObjectURL(blob);
        var a = document.createElement('a');
        a.href = url;
        a.download = fileName(org, period);
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 5000);
        toast('엑셀 보고서를 내려받았습니다.');
      } catch (err) {
        toast('엑셀 파일을 만들지 못했습니다: ' + (err && err.message ? err.message : '알 수 없는 오류'), { error: true });
      }
    }

    function fileName(org, period) {
      var base = '결산보고_' + (org || '모임') + (period ? '_' + period.replace(/\s*~\s*/, '-') : '');
      return base.replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, '_') + '.xlsx';
    }

    /* -------- 이벤트 -------- */
    // 탭
    function setTab(which) {
      var isFile = which === 'file';
      dom.tabFile.classList.toggle('is-active', isFile);
      dom.tabPaste.classList.toggle('is-active', !isFile);
      dom.tabFile.setAttribute('aria-selected', String(isFile));
      dom.tabPaste.setAttribute('aria-selected', String(!isFile));
      dom.panelFile.classList.toggle('is-hidden', !isFile);
      dom.panelPaste.classList.toggle('is-hidden', isFile);
    }
    dom.tabFile.addEventListener('click', function () { setTab('file'); });
    dom.tabPaste.addEventListener('click', function () { setTab('paste'); });

    // 파일 선택 / 드래그
    dom.dropZone.addEventListener('click', function (e) {
      if (e.target.closest('button')) return;
      dom.fileInput.click();
    });
    dom.dropZone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); dom.fileInput.click(); }
    });
    dom.fileInput.addEventListener('change', function () {
      handleFile(dom.fileInput.files && dom.fileInput.files[0]);
      dom.fileInput.value = '';
    });
    ['dragenter', 'dragover'].forEach(function (type) {
      dom.dropZone.addEventListener(type, function (e) {
        e.preventDefault();
        dom.dropZone.classList.add('is-drag');
      });
    });
    ['dragleave', 'drop'].forEach(function (type) {
      dom.dropZone.addEventListener(type, function (e) {
        e.preventDefault();
        dom.dropZone.classList.remove('is-drag');
      });
    });
    dom.dropZone.addEventListener('drop', function (e) {
      var file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      handleFile(file);
    });
    // 페이지 전체 drop 방지
    window.addEventListener('dragover', function (e) { e.preventDefault(); });
    window.addEventListener('drop', function (e) { e.preventDefault(); });

    // 붙여넣기
    dom.pasteParseBtn.addEventListener('click', function () {
      var text = dom.pasteArea.value;
      if (!text.trim()) { toast('붙여넣은 내용이 없습니다.', { error: true }); return; }
      var rows = parseDelimitedText(text);
      var parsed = rowsToTransactions(rows, state.categories);
      applyParsed(parsed, '붙여넣은 표');
    });

    // 샘플
    dom.sampleBtn.addEventListener('click', loadSample);
    dom.heroSampleBtn.addEventListener('click', loadSample);

    // 메타 입력
    dom.orgInput.addEventListener('input', function () {
      state.org = dom.orgInput.value;
      saveOrg();
      renderPrint();
    });
    dom.orgInput.addEventListener('change', saveOrg);
    dom.periodInput.addEventListener('input', function () {
      state.periodTouched = true;
      state.period = dom.periodInput.value;
      renderPrint();
    });

    // 내역 비우기
    dom.resetBtn.addEventListener('click', function () {
      state.txs = [];
      state.source = '';
      state.filterCat = null;
      state.query = '';
      dom.searchInput.value = '';
      dom.pasteArea.value = '';
      showNotice('');
      render();
      toast('내역을 비웠습니다.');
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });

    // 분류 집계 클릭 → 필터
    dom.breakdownBody.addEventListener('click', function (e) {
      var tr = e.target.closest('tr[data-cat]');
      if (!tr) return;
      state.filterCat = state.filterCat === tr.dataset.cat ? null : tr.dataset.cat;
      renderTable();
    });
    dom.filterChip.addEventListener('click', function () {
      state.filterCat = null;
      renderTable();
    });

    // 검색
    dom.searchInput.addEventListener('input', function () {
      state.query = dom.searchInput.value;
      renderTable();
    });

    // 분류 변경 / 삭제
    dom.tableBody.addEventListener('change', function (e) {
      var sel = e.target.closest('.cat-select');
      if (!sel) return;
      var tr = sel.closest('tr');
      var tx = state.txs.filter(function (t) { return t.id === tr.dataset.id; })[0];
      if (!tx) return;
      tx.category = sel.value;
      tx.manual = true;
      var dot = tr.querySelector('.cat-dot');
      if (dot) dot.style.background = catById(sel.value).color;
      var s = summarize(state.txs);
      var bd = categoryBreakdown(state.txs, state.categories);
      renderSummaryOnly(s);
      renderBreakdown(bd);
      renderChart(bd);
      renderPrint();
      if (state.filterCat) renderTable();
    });

    dom.tableBody.addEventListener('click', function (e) {
      var btn = e.target.closest('.row-del');
      if (!btn) return;
      var tr = btn.closest('tr');
      var id = tr.dataset.id;
      var index = -1;
      for (var i = 0; i < state.txs.length; i++) if (state.txs[i].id === id) { index = i; break; }
      if (index === -1) return;
      var removed = state.txs.splice(index, 1)[0];
      state.lastDeleted = { tx: removed, index: index };
      render();
      toast('1건을 삭제했습니다.', {
        actionLabel: '되돌리기',
        onAction: function () {
          if (!state.lastDeleted) return;
          var d = state.lastDeleted;
          state.txs.splice(Math.min(d.index, state.txs.length), 0, d.tx);
          state.lastDeleted = null;
          render();
          toast('삭제를 취소했습니다.');
        }
      });
    });

    function renderSummaryOnly(s) {
      dom.sumIncome.textContent = fmtWon(s.income);
      dom.sumIncomeNote.textContent = s.inCount + '건';
      dom.sumExpense.textContent = fmtWon(s.expense);
      dom.sumExpenseNote.textContent = s.outCount + '건';
      dom.sumBalanceLabel.textContent = s.hasBalance ? '기말 잔액' : '차액';
      dom.sumBalance.textContent = fmtWon(s.finalBalance);
      dom.sumBalanceNote.textContent = s.hasBalance ? '통장 거래후잔액 기준' : '총수입 − 총지출';
      dom.sumCount.textContent = s.count + '건';
      dom.sumCountNote.textContent = '수입 ' + s.inCount + ' · 지출 ' + s.outCount;
    }

    // 규칙 편집
    var ruleTimer = null;
    dom.rulesList.addEventListener('input', function (e) {
      var input = e.target.closest('input[data-cat]');
      if (!input) return;
      var id = input.dataset.cat;
      var keywords = input.value.split(',').map(function (k) { return k.trim(); }).filter(Boolean);
      state.categories.forEach(function (c) { if (c.id === id) c.keywords = keywords; });

      clearTimeout(ruleTimer);
      ruleTimer = setTimeout(function () {
        saveCategories();
        state.txs = applyRules(state.txs, state.categories, { keepManual: true });
        render();
      }, 500);
    });

    dom.reapplyBtn.addEventListener('click', function () {
      state.txs = applyRules(state.txs, state.categories, { keepManual: false });
      render();
      toast('규칙으로 전체 내역을 다시 분류했습니다.');
    });

    dom.resetRulesBtn.addEventListener('click', function () {
      state.categories = DEFAULT_CATEGORIES.map(function (c) {
        return { id: c.id, name: c.name, color: c.color, keywords: c.keywords.slice() };
      });
      saveCategories();
      state.txs = applyRules(state.txs, state.categories, { keepManual: false });
      render();
      toast('분류 규칙을 기본값으로 되돌렸습니다.');
    });

    // 내보내기 / 인쇄
    dom.exportXlsxBtn.addEventListener('click', exportXlsx);
    dom.printBtn.addEventListener('click', function () {
      if (!state.txs.length) return;
      renderPrint();
      setTimeout(function () { window.print(); }, 60);
    });

    // 후원·문의 링크 (설정값이 없으면 준비 중)
    function setupSupportLink(el, href, label) {
      if (!el) return;
      if (href) {
        el.href = href;
        if (/^https?:/.test(href)) { el.target = '_blank'; el.rel = 'noopener'; }
        if (/^mailto:/.test(href)) el.removeAttribute('target');
      } else {
        el.href = '#support';
        el.setAttribute('aria-disabled', 'true');
        el.classList.add('is-pending');
        el.title = '준비 중입니다';
        el.addEventListener('click', function (e) {
          e.preventDefault();
          toast('아직 준비 중입니다. 조금만 기다려 주세요!');
        });
      }
    }
    setupSupportLink(dom.donateBtn, SITE.donateUrl);
    setupSupportLink(dom.contactBtn, SITE.contactEmail ? 'mailto:' + SITE.contactEmail : '');
    setupSupportLink(dom.adBtn, SITE.adContactEmail ? 'mailto:' + SITE.adContactEmail : '');

    var supportNote = $('supportNote');
    if (supportNote && (SITE.donateUrl || SITE.contactEmail || SITE.adContactEmail)) {
      supportNote.classList.add('is-hidden');
    }

    // 연도
    if (dom.footYear) dom.footYear.textContent = String(new Date().getFullYear());

    // 시작 상태
    if (state.org && dom.orgInput) dom.orgInput.value = state.org;
    dom.workspace.classList.add('is-hidden');
  }

  /* -------------------------------------------------------
     7. 노출
     ------------------------------------------------------- */
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = CORE;
  } else {
    root.SettlementApp = { core: CORE, SITE: SITE };
  }

  if (typeof document !== 'undefined') {
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
    else init();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
