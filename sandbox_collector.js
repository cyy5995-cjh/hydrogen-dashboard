/**
 * 산업통상부(MOTIR) 고시·공고문(HWP/HWPX) & 한국산업기술진흥원(KIAT) 규제샌드박스 포털
 * 수소(Hydrogen) 분야 규제특례 통합 수집·교차검증·최신화 엔진 (v1.1.0)
 *
 * [개선 반영 사항]
 * 1. DB와 실행로그 1:1 연결: 실행 ID(runId), 입력 출처/시각/입력해시(inputHash), 코드버전(codeVersion),
 *    실행 전후 DB 해시(prevDbHash -> dbHash), 추가(신규승인/과거승인발견)/변경/무효화/차단 건수를 동일 기록에 저장
 * 2. 신규 의미와 완전성 구분: 승인일(approvedDate)·최초발견일(firstDiscoveredAt)·갱신일(lastUpdatedAt) 3종 분리,
 *    과거 승인 신규발견(HISTORICAL_LATE_DISCOVERY)과 최근 신규승인(NEW_APPROVAL) 구분,
 *    출처별 수집 실패 시 부분실패(PARTIAL_FAILURE) 판정 및 마지막 성공시각(lastSuccessAt) 유지
 * 3. 승인 무효화(취소/철회) 및 비수소·부적격 예외 차단 처리, 동일 입력 반복 실행 시 변경 0건(멱등성) 보장
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const cheerio = require('cheerio');
const XLSX = require('xlsx');
const CFB = require('cfb');

const PACKAGE_VERSION = '1.1.0';
const SELF_SOURCE_HASH = (() => {
  try {
    const src = fs.readFileSync(__filename, 'utf-8');
    return crypto.createHash('sha256').update(src, 'utf-8').digest('hex').slice(0, 8);
  } catch (e) {
    return '00000000';
  }
})();
const CODE_VERSION = `v${PACKAGE_VERSION}+${SELF_SOURCE_HASH}`;

const DATA_JSON_PATH = path.join(__dirname, 'sandbox_cases.json');
const META_JSON_PATH = path.join(__dirname, 'sandbox_db_meta.json');
const RUN_HISTORY_PATH = path.join(__dirname, 'sync_run_history.json');
const LOG_FILE_PATH = path.join(__dirname, 'monitoring.log');
const EXCEL_PATH = path.join(__dirname, '산업융합_규제샌드박스_특례현황.xlsx');

const KIAT_LIST_URL = 'https://sandbox.kiat.or.kr/front/pstmng/selectCtlExeLibListAjax.do';
const KIAT_PAGE_URL = 'https://sandbox.kiat.or.kr/front/pstmng/selectCtlExeLibPage.do';
const KIAT_END_LAW_AJAX_URL = 'https://sandbox.kiat.or.kr/front/pstmng/FrontSvcCtlEndLawListAjax.do';
const KIAT_END_LAW_PAGE_URL = 'https://sandbox.kiat.or.kr/front/pstmng/selectCtlEndLawPage.do';
const KIAT_NOTICE_PAGE_URL = 'https://sandbox.kiat.or.kr/front/board/boardContentsListPage.do?board_id=5';
const MOTIR_BASE_URL = 'https://www.motir.go.kr';
const MOTIR_BOARD_URL = 'https://www.motir.go.kr/kor/article/ATCLc01b2801b';

// 수소 관련 핵심 키워드 목록 (본문 전체 탐색용)
const HYDROGEN_KEYWORDS = [
  '수소',
  'hydrogen',
  '수전해',
  '액화수소',
  '액체수소',
  '수소연료전지',
  '하이드로젠',
  '퓨얼셀',
  '수소충전소',
  '수소트램',
  '수소지게차',
  '수소차',
  '수소선박',
  '수소배관',
  '수소추출',
  '수소저장'
];

// 비-수소에너지 동음이의어/방사성동위원소 제외 키워드
const EXCLUDE_KEYWORDS = [
  '삼중수소',
  '불화수소',
  '시안화수소',
  '황화수소',
  '염화수소',
  '과산화수소'
];

// 데이터 완전성 및 수집 범위 한계 표준 고지문
const COMPLETENESS_NOTICE =
  '본 데이터베이스는 산업통상부 고시·공고 게시판(HWP/HWPX 첨부문서) 및 KIAT 규제샌드박스 포털의 공개 데이터를 교차 확인한 결과입니다. ' +
  '비공개 심의 안건, 첨부문서 미게시·스캔 이미지 공고, 또는 수소·연료전지·수전해 키워드가 본문에 명시되지 않은 과제는 누락될 수 있으며, ' +
  '출처 서버 장애 시에는 마지막 성공 시각의 데이터가 유지됩니다.';

/**
 * 객체/배열을 결정론적 JSON 문자열로 직렬화
 */
function canonicalizeJson(val) {
  if (val === null || typeof val !== 'object') {
    return JSON.stringify(val);
  }
  if (Array.isArray(val)) {
    return '[' + val.map(v => canonicalizeJson(v)).join(',') + ']';
  }
  const keys = Object.keys(val).sort();
  return '{' + keys.map(k => JSON.stringify(k) + ':' + canonicalizeJson(val[k])).join(',') + '}';
}

/**
 * SHA-256 해시 계산
 */
function computeSha256(input) {
  const str = typeof input === 'string' ? input : canonicalizeJson(input);
  return crypto.createHash('sha256').update(str, 'utf-8').digest('hex');
}

/**
 * DB 케이스 목록의 결정론적 해시 계산 (순서 및 핵심 데이터 전체 포함)
 */
function computeDbHash(casesArray) {
  if (!Array.isArray(casesArray)) return computeSha256('[]');
  return computeSha256(casesArray);
}

/**
 * 고유 실행 ID 생성
 */
function generateRunId(now = new Date()) {
  const pad = (n, w = 2) => String(n).padStart(w, '0');
  const ts =
    now.getFullYear() +
    pad(now.getMonth() + 1) +
    pad(now.getDate()) +
    '-' +
    pad(now.getHours()) +
    pad(now.getMinutes()) +
    pad(now.getSeconds());
  const rand = crypto.randomBytes(3).toString('hex');
  return `RUN-${ts}-${rand}`;
}

/**
 * 특정 과제 정보가 수소 관련 규제특례인지 정밀 판별 (예외 차단 사유 함께 반환 가능)
 */
function evaluateHydrogenRelevance(item) {
  if (!item || typeof item !== 'object') {
    return { valid: false, reason: 'EMPTY_OR_INVALID_ITEM' };
  }
  const title = (item.title || '').trim();
  const company = (item.company || '').trim();
  if (!title || !company) {
    return { valid: false, reason: 'MISSING_REQUIRED_IDENTITY_FIELDS' };
  }

  const targetText = [
    title,
    item.summary || '',
    item.regulation || '',
    item.conditions || '',
    company
  ].join(' ').toLowerCase();

  for (const ex of EXCLUDE_KEYWORDS) {
    if (targetText.includes(ex.toLowerCase())) {
      // 단, 실제 수소에너지 키워드가 함께 명시된 복합 문장이 아니라 제외 화학물질 단독인 경우 차단
      const hasCoreH2 = ['수소충전', '수소연료전지', '액화수소', '수전해', '수소차', '수소선박', '수소법'].some(k =>
        targetText.includes(k)
      );
      if (!hasCoreH2) {
        return { valid: false, reason: `EXCLUDED_KEYWORD(${ex})` };
      }
    }
  }

  if (HYDROGEN_KEYWORDS.some(kw => targetText.includes(kw.toLowerCase()))) {
    return { valid: true, reason: 'MATCHED_HYDROGEN_KEYWORD' };
  }

  const titleAndComp = `${title} ${company}`.toLowerCase();
  if (titleAndComp.includes('연료전지')) {
    return { valid: true, reason: 'MATCHED_FUELCELL_IN_TITLE_OR_COMPANY' };
  }

  return { valid: false, reason: 'NO_HYDROGEN_RELEVANCE' };
}

function isHydrogenRelated(item) {
  return evaluateHydrogenRelevance(item).valid;
}

/**
 * 승인일(approvedDate)과 최초발견일(firstDiscoveredAt)을 비교하여 신규 발견의 의미를 분류
 * - 승인일로부터 60일 이내에 발견된 경우: NEW_APPROVAL (최근 신규 승인)
 * - 승인일로부터 60일을 초과한 과거 승인이 뒤늦게 처음 발견된 경우: HISTORICAL_LATE_DISCOVERY (과거 승인 신규발견)
 */
function classifyDiscoveryType(approvedDateStr, firstDiscoveredIso, isNewInThisRun = false) {
  const approvedDate = (approvedDateStr || '').slice(0, 10);
  const discoveredDate = (firstDiscoveredIso || new Date().toISOString()).slice(0, 10);

  if (!approvedDate || !/^\d{4}-\d{2}-\d{2}$/.test(approvedDate)) {
    return {
      discoveryType: isNewInThisRun ? 'NEW_APPROVAL' : 'EXISTING_RECORD',
      discoveryLabel: isNewInThisRun ? '신규 발견(승인일 미상)' : '기존 관리 과제',
      daysGap: null
    };
  }

  const appMs = Date.parse(approvedDate + 'T00:00:00Z');
  const discMs = Date.parse(discoveredDate + 'T00:00:00Z');
  const daysGap = Math.round((discMs - appMs) / (1000 * 60 * 60 * 24));

  if (daysGap <= 60) {
    return {
      discoveryType: 'NEW_APPROVAL',
      discoveryLabel: '최근 신규 승인',
      daysGap
    };
  } else {
    return {
      discoveryType: 'HISTORICAL_LATE_DISCOVERY',
      discoveryLabel: isNewInThisRun
        ? `과거 승인 신규발견 (${approvedDate} 승인, +${daysGap}일 경과 후 발견)`
        : `과거 승인 수집분 (${approvedDate} 승인)`,
      daysGap
    };
  }
}

/**
 * 기업명 정규화 (KIAT <-> 산업통상부 공고문 간 표기 차이 흡수)
 */
function normalizeCompany(str) {
  return (str || '')
    .toLowerCase()
    .replace(/주식회사|\(주\)|㈜|\(재\)|재단법인|\(사\)|사단법인|유한회사/g, '')
    .replace(/에스케이/g, 'sk')
    .replace(/씨제이/g, 'cj')
    .replace(/엘지/g, 'lg')
    .replace(/에이치디/g, 'hd')
    .replace(/케이더블유/g, 'kw')
    .replace(/에너텍/g, '에너택')
    .replace(/프랜즈/g, '프렌즈')
    .replace(/테크노파크/g, 'tp')
    .replace(/플라즈마기술연구소/g, '')
    .replace(/의왕연구소/g, '')
    .replace(/머티리얼즈/g, '')
    .replace(/[^가-힣a-z0-9]/g, '');
}

/**
 * 과제명 정규화
 */
function normalizeTitle(str) {
  return (str || '')
    .toLowerCase()
    .replace(/액체수소/g, '액화수소')
    .replace(/이동식/g, '이동형')
    .replace(/출하전자체검사중/g, '사용전검사완료전')
    .replace(/[^가-힣a-z0-9]/g, '');
}

function splitCompanies(compStr) {
  return (compStr || '')
    .split(/[,\/·]/)
    .map(s => normalizeCompany(s))
    .filter(Boolean);
}

function charBigrams(str) {
  const s = normalizeTitle(str);
  const set = new Set();
  for (let i = 0; i < s.length - 1; i++) {
    set.add(s.slice(i, i + 2));
  }
  return set;
}

function titleSimilarity(a, b) {
  const na = normalizeTitle(a);
  const nb = normalizeTitle(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1;
  if (na.includes(nb) || nb.includes(na)) return 0.9;
  const ba = charBigrams(a);
  const bb = charBigrams(b);
  if (ba.size === 0 || bb.size === 0) return 0;
  let inter = 0;
  for (const x of ba) {
    if (bb.has(x)) inter++;
  }
  return (2 * inter) / (ba.size + bb.size);
}

function companyOverlap(compA, compB) {
  const listA = splitCompanies(compA);
  const listB = splitCompanies(compB);
  if (listA.length === 0 || listB.length === 0) return false;
  for (const a of listA) {
    for (const b of listB) {
      if (a && b && (a === b || a.includes(b) || b.includes(a))) {
        return true;
      }
    }
  }
  return false;
}

/**
 * 두 과제 항목(KIAT vs 산업통상부 공고문)이 동일 규제특례 건인지 판별
 */
function isSameSandboxCase(itemA, itemB) {
  if (!itemA || !itemB) return false;

  if (itemA.id && itemB.id && itemA.id === itemB.id) return true;

  if (itemA.isExtended || itemB.isExtended) {
    const hasComp = companyOverlap(itemA.company, itemB.company);
    const tSim = titleSimilarity(itemA.title, itemB.title);
    if (hasComp && tSim >= 0.7) return true;
  }

  if (itemA.baseCertNo && itemB.baseCertNo) {
    return String(itemA.baseCertNo) === String(itemB.baseCertNo);
  }

  if (itemA.approvedDate && itemB.approvedDate && itemA.approvedDate === itemB.approvedDate) {
    const hasComp = companyOverlap(itemA.company, itemB.company);
    const tSim = titleSimilarity(itemA.title, itemB.title);
    if (hasComp && tSim >= 0.45) return true;
    if (tSim >= 0.85 && normalizeCompany(itemA.company) === normalizeCompany(itemB.company)) return true;
  }

  if (normalizeTitle(itemA.title) === normalizeTitle(itemB.title)) {
    const compsA = splitCompanies(itemA.company);
    const compsB = splitCompanies(itemB.company);
    if (compsA.length >= 3 && compsB.length > 0 && compsB.length < compsA.length) {
      const allBInA = compsB.every(b => compsA.some(a => a && b && (a === b || a.includes(b) || b.includes(a))));
      if (allBInA) {
        return true;
      }
    }
  }

  return false;
}

/**
 * 고유 ID 생성
 */
function buildCaseId(item) {
  const certPart = item.baseCertNo ? `_${item.baseCertNo}호` : '';
  return `${item.approvedDate}${certPart}_${item.company}_${item.title}`
    .replace(/[\s\/\\:*?"<>|]/g, '_')
    .slice(0, 90);
}

/**
 * 두 과제 객체 간 실질적 데이터 필드 변경 여부 비교 (멱등성 및 변경 로그 추적용)
 */
const SUBSTANTIVE_FIELDS = [
  'type',
  'certNo',
  'baseCertNo',
  'extCertNo',
  'noticeNo',
  'noticeTitle',
  'noticeDate',
  'lastChangeNoticeNo',
  'lastChangeNoticeDate',
  'lastChangeUrl',
  'company',
  'title',
  'approvedDate',
  'summary',
  'regulation',
  'conditions',
  'area',
  'validityPeriod',
  'period',
  'isExtended',
  'isRevoked',
  'revokedReason',
  'revokedDate',
  'motirUrl',
  'sourceUrl',
  'dataSource'
];

function diffSubstantiveFields(beforeObj, afterObj) {
  const changed = [];
  for (const key of SUBSTANTIVE_FIELDS) {
    const v1 = beforeObj[key] === undefined || beforeObj[key] === null ? '' : String(beforeObj[key]).trim();
    const v2 = afterObj[key] === undefined || afterObj[key] === null ? '' : String(afterObj[key]).trim();
    if (v1 !== v2) {
      changed.push({
        field: key,
        before: v1.slice(0, 120),
        after: v2.slice(0, 120)
      });
    }
  }
  return changed;
}

/**
 * javascript:ctlExeLibDetail(...) 링크 파라미터 파싱
 */
function parseCtlExeLibDetail(href) {
  const prefix = 'javascript:ctlExeLibDetail(';
  if (!href || !href.startsWith(prefix)) return null;

  const content = href.slice(prefix.length, href.lastIndexOf(')'));
  const args = [];
  let inQuote = false;
  let current = '';

  for (let i = 0; i < content.length; i++) {
    const char = content[i];
    if (char === "'") {
      if (i > 0 && content[i - 1] === '\\') {
        current += char;
      } else {
        inQuote = !inQuote;
      }
    } else if (char === ',' && !inQuote) {
      args.push(current.trim());
      current = '';
    } else {
      if (inQuote) {
        current += char;
      }
    }
  }
  if (current) args.push(current.trim());

  return {
    svc_nm: args[0] || '',
    cmpny_nm: args[1] || '',
    svc_allow_date: args[2] || '',
    svc_main_pnt: args[3] || '',
    svc_cnd_itm: args[4] || '',
    ctl_conts: args[5] || ''
  };
}

/**
 * 네트워크 요청 재시도 및 타임아웃 래퍼 (클라우드 자동 업데이트 안정성 강화)
 */
async function fetchWithRetry(url, options = {}, { retries = 3, timeoutMs = 20000 } = {}) {
  let lastError = null;
  for (let attempt = 1; attempt <= retries; attempt++) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
      const response = await fetch(url, { ...options, signal: controller.signal });
      clearTimeout(timer);
      if (response.status >= 500 && attempt < retries) {
        lastError = new Error(`HTTP ${response.status} from ${url}`);
        await new Promise(r => setTimeout(r, 800 * attempt));
        continue;
      }
      return response;
    } catch (err) {
      clearTimeout(timer);
      lastError = err;
      if (attempt < retries) {
        await new Promise(r => setTimeout(r, 800 * attempt));
      }
    }
  }
  throw lastError || new Error(`Fetch failed after ${retries} attempts: ${url}`);
}

/**
 * 다음 정기 업데이트 시각(매주 월요일 오전 09:00 KST) ISO 문자열 계산
 */
function getNextMonday9amKstIso(fromDate = new Date()) {
  const kstOffsetMs = 9 * 60 * 60 * 1000;
  const kstNow = new Date(fromDate.getTime() + kstOffsetMs);
  const dayOfWeek = kstNow.getUTCDay(); // 0=Sun, 1=Mon, ..., 6=Sat
  const kstHour = kstNow.getUTCHours();
  const kstMin = kstNow.getUTCMinutes();

  let daysToAdd = (1 - dayOfWeek + 7) % 7;
  if (daysToAdd === 0 && (kstHour > 9 || (kstHour === 9 && kstMin >= 0))) {
    daysToAdd = 7;
  }

  const nextKstMs = Date.UTC(
    kstNow.getUTCFullYear(),
    kstNow.getUTCMonth(),
    kstNow.getUTCDate() + daysToAdd,
    9, 0, 0, 0
  );
  return new Date(nextKstMs - kstOffsetMs).toISOString();
}

/**
 * [소스 1] KIAT 규제샌드박스 목록 조회 API 호출
 */
async function fetchPage(pageNo = 1, pageSize = 50, searchkey = '', keyword = '') {
  const params = new URLSearchParams({
    miv_pageNo: String(pageNo),
    miv_pageSize: String(pageSize),
    list_order_val: 'allowDesc'
  });

  if (searchkey && keyword) {
    params.set('searchkey', searchkey);
    params.set('p_keyword', keyword);
  }

  const response = await fetchWithRetry(KIAT_LIST_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
      'X-Requested-With': 'XMLHttpRequest',
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    },
    body: params.toString()
  });

  if (!response.ok) {
    throw new Error(`KIAT HTTP error! status: ${response.status}`);
  }

  const html = await response.text();
  const $ = cheerio.load(html);
  const items = [];

  $('table.my_list tr').each((i, tr) => {
    if (i === 0) return;

    const tds = $(tr).find('td');
    if (tds.length < 5) return;

    const no = $(tds[0]).text().trim();
    const type = $(tds[1]).text().trim();
    const company = $(tds[2]).text().trim().replace(/^\)\s*/, '');
    const titleLink = $(tds[3]).find('a');
    const title = titleLink.text().trim();
    const href = titleLink.attr('href') || '';
    const approvedDate = $(tds[4]).text().trim();

    const detail = parseCtlExeLibDetail(href) || {};

    const item = {
      id: `${approvedDate}_${company}_${title}`.replace(/[\s\/\\:*?"<>|]/g, '_').slice(0, 80),
      no: no,
      type: type,
      company: company || detail.cmpny_nm || '',
      title: title || detail.svc_nm || '',
      approvedDate: approvedDate || detail.svc_allow_date || '',
      summary: (detail.svc_main_pnt || '').replace(/\r?\n/g, ' ').trim(),
      regulation: (detail.ctl_conts || '').trim(),
      conditions: (detail.svc_cnd_itm || '').trim(),
      sourceUrl: KIAT_PAGE_URL,
      dataSource: 'KIAT 규제샌드박스 포털'
    };

    items.push(item);
  });

  return items;
}

/**
 * HWP v5 BodyText/Section 바이너리 스트림에서 문단 텍스트 추출
 */
function parseHwpSectionText(buf) {
  let offset = 0;
  const paragraphs = [];
  while (offset + 4 <= buf.length) {
    const header = buf.readUInt32LE(offset);
    offset += 4;
    const tagId = header & 0x3ff;
    let size = (header >> 20) & 0xfff;
    if (size === 0xfff) {
      if (offset + 4 > buf.length) break;
      size = buf.readUInt32LE(offset);
      offset += 4;
    }
    if (offset + size > buf.length) break;
    const payload = buf.slice(offset, offset + size);
    offset += size;

    if (tagId === 67) {
      let text = '';
      let i = 0;
      while (i + 1 < payload.length) {
        const code = payload.readUInt16LE(i);
        i += 2;
        if (code === 0) break;
        else if (code >= 1 && code <= 31) {
          const extended = [1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23];
          if (extended.includes(code)) {
            i += 14;
            if (code === 9) text += '\t';
          } else if (code === 10 || code === 13) {
            text += '\n';
          }
        } else {
          text += String.fromCharCode(code);
        }
      }
      if (text.trim()) paragraphs.push(text.trim());
    }
  }
  return paragraphs.join('\n');
}

function normalizeDateStr(str) {
  const m = (str || '').match(/(\d{4})\s*[년.\-\/]\s*(\d{1,2})\s*[월.\-\/]\s*(\d{1,2})\s*일?/);
  if (m) {
    return `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`;
  }
  return '';
}

/**
 * 산업통상부 공고문 내 확인서/임시허가서 셀 배열을 구조화된 객체로 파싱
 */
function parseCertCells(cells, meta, externalCertNo = '') {
  let certNo = externalCertNo || '';
  let type = '실증특례';
  let approvedDate = '';
  let company = '';
  let title = '';
  let summary = '';
  let regulation = '';
  let conditions = '';
  let area = '';
  let validityPeriod = '';
  let period = '';
  let isExtended = false;

  for (let i = 0; i < cells.length; i++) {
    const c = cells[i].trim();
    if (!c) continue;
    const cCompact = c.replace(/\s+/g, '');

    if (cCompact.includes('(연장)확인서')) isExtended = true;
    if (cCompact.includes('임시허가서')) type = '임시허가';
    else if (cCompact.includes('규제특례확인서') || cCompact.includes('규제특례(연장)확인서')) type = '실증특례';

    if (!certNo) {
      const m1 = c.match(/(?:확인서|허가서)\s*-\s*(\d+(?:-\d+)?)\s*호/);
      const m2 = c.match(/^제\s*(\d+(?:-\d+)?)\s*호$/);
      if (m1) certNo = m1[1];
      else if (m2) certNo = m2[1];
    }

    if (
      cCompact.includes('확인연월일') ||
      cCompact.includes('확인일자') ||
      cCompact.includes('허가연월일') ||
      cCompact.includes('허가일자')
    ) {
      const dSelf = normalizeDateStr(c);
      if (dSelf) approvedDate = dSelf;
      else if (i + 1 < cells.length) {
        const dNext = normalizeDateStr(cells[i + 1]);
        if (dNext) approvedDate = dNext;
      }
    }

    if (cCompact.includes('이름(회사명)') || cCompact.includes('성명(회사명)')) {
      const mComp = c.match(/(?:이름|성명)\s*\(\s*회사명\s*\)\s*:?\s*([^\n\r\t]+)/);
      if (mComp && mComp[1].trim()) {
        company = mComp[1].replace(/사업자\s*\(법인\)\s*등록번호.*$/, '').trim();
      } else if (i + 1 < cells.length) {
        company = cells[i + 1].replace(/\s+/g, ' ').trim();
      }
    } else if (!company && /^회\s*사\s*명/.test(c)) {
      const val = c.replace(/^회\s*사\s*명\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      if (val) company = val;
      else if (i + 1 < cells.length) company = cells[i + 1].replace(/\s+/g, ' ').trim();
    }

    if (!title && /^명\s*칭/.test(c)) {
      const val = c.replace(/^명\s*칭\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      if (val && !val.includes('규제특례')) title = val;
      else if (i + 1 < cells.length) title = cells[i + 1].replace(/\s+/g, ' ').trim();
    }

    if (!summary && /^주\s*요\s*내\s*용/.test(c)) {
      const val = c.replace(/^주\s*요\s*내\s*용\s*:?\s*/, '').trim();
      if (val) summary = val;
      else if (i + 1 < cells.length) summary = cells[i + 1].trim();
    }

    if (!validityPeriod && /^유\s*효\s*기\s*간/.test(c)) {
      const val = c.replace(/^유\s*효\s*기\s*간\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      if (val) validityPeriod = val;
      else if (i + 1 < cells.length) validityPeriod = cells[i + 1].replace(/\s+/g, ' ').trim();
    }

    if (!period && /^기\s*간(\s|$|:)/.test(c)) {
      const val = c.replace(/^기\s*간\s*:?\s*/, '').replace(/\s+/g, ' ').trim();
      if (val) period = val;
      else if (i + 1 < cells.length) period = cells[i + 1].replace(/\s+/g, ' ').trim();
    }

    if (!regulation && /^(실증을\s*위한\s*|임시허가를\s*위한\s*)?규제특례\s*법령/.test(c)) {
      const val = c.replace(/^(실증을\s*위한\s*|임시허가를\s*위한\s*)?규제특례\s*법령\s*:?\s*/, '').trim();
      if (val) regulation = val;
      else if (i + 1 < cells.length) regulation = cells[i + 1].trim();
    }

    if (!area && /^구\s*역/.test(c)) {
      const val = c.replace(/^구\s*역\s*:?\s*/, '').trim();
      if (val) area = val;
      else if (i + 1 < cells.length) area = cells[i + 1].trim();
    }

    if (!conditions && /^조\s*건/.test(c)) {
      let condText = c.replace(/^조\s*건\s*:?\s*/, '').trim();
      if (!condText && i + 1 < cells.length) condText = cells[i + 1].trim();
      const splitIdx = condText.search(/\n\s*공통조건/);
      if (splitIdx !== -1) condText = condText.slice(0, splitIdx).trim();
      conditions = condText;
    }
  }

  if (!approvedDate) {
    for (const c of cells) {
      const d = normalizeDateStr(c);
      if (d) {
        approvedDate = d;
        break;
      }
    }
  }

  if (!title || !company) return null;

  const baseCertNo = certNo ? certNo.split('-')[0].replace(/^제|호$/g, '') : '';

  return {
    certNo,
    baseCertNo,
    type,
    company,
    title,
    approvedDate: approvedDate || meta.noticeDate || '',
    summary: (summary || title).replace(/\r?\n/g, ' ').trim(),
    regulation: (regulation || '').trim(),
    conditions: (conditions || '').trim(),
    area: (area || '').replace(/\r?\n/g, ' ').trim(),
    validityPeriod: validityPeriod || period || '',
    period: period || '',
    isExtended,
    noticeNo: meta.noticeNo || '',
    noticeTitle: meta.noticeTitle || '',
    noticeDate: meta.noticeDate || '',
    motirUrl: meta.sourceUrl || '',
    sourceUrl: meta.sourceUrl || MOTIR_BOARD_URL
  };
}

/**
 * HWPX (OWPML ZIP) 버퍼에서 규제특례 확인서 목록 추출
 */
function extractCertsFromHwpxBuffer(buf, meta) {
  const cfb = CFB.read(buf, { type: 'buffer' });
  const certs = [];
  const sectionPaths = cfb.FullPaths
    .filter(p => p.includes('Contents/section') && p.endsWith('.xml'))
    .sort((a, b) => {
      const na = parseInt((a.match(/section(\d+)\.xml/) || [])[1] || '0', 10);
      const nb = parseInt((b.match(/section(\d+)\.xml/) || [])[1] || '0', 10);
      return na - nb;
    });

  let lastSeenCertNo = '';

  for (const p of sectionPaths) {
    const entry = CFB.find(cfb, p);
    const xml = Buffer.from(entry.content).toString('utf-8');
    const $ = cheerio.load(xml, { xmlMode: true });

    $('hp\\:tbl, tbl').each((idx, tbl) => {
      const parentP = $(tbl).closest('hp\\:p, p');
      if (parentP.length > 0) {
        const prevText = parentP.prevAll('hp\\:p, p').slice(0, 3).text();
        const mPrev = prevText.match(/(?:확인서|허가서)\s*-\s*(\d+(?:-\d+)?)\s*호/);
        if (mPrev) lastSeenCertNo = mPrev[1];
      }

      const cellTexts = [];
      $(tbl).find('hp\\:tc, tc').each((cIdx, tc) => {
        if ($(tc).closest('hp\\:tbl, tbl')[0] === tbl) {
          const paras = [];
          $(tc).find('hp\\:p, p').each((_, pEl) => {
            if ($(pEl).closest('hp\\:tc, tc')[0] === tc) {
              const t = $(pEl).text().replace(/\s+/g, ' ').trim();
              if (t) paras.push(t);
            }
          });
          cellTexts.push(paras.join('\n'));
        }
      });

      const fullTblText = cellTexts.join('\n');
      const mInTbl = fullTblText.match(/^(?:확인서|허가서)\s*-\s*(\d+(?:-\d+)?)\s*호$/m);
      if (mInTbl) lastSeenCertNo = mInTbl[1];

      if (
        (fullTblText.includes('규제특례 확인서') ||
          fullTblText.includes('규제특례 (연장) 확인서') ||
          fullTblText.includes('규제특례(연장)확인서') ||
          fullTblText.includes('임시허가서')) &&
        /명\s*칭/.test(fullTblText)
      ) {
        const parsed = parseCertCells(cellTexts, meta, lastSeenCertNo);
        if (parsed) {
          certs.push(parsed);
          lastSeenCertNo = '';
        }
      }
    });
  }
  return certs;
}

/**
 * HWP v5 (OLE CFB) 버퍼에서 규제특례 확인서 목록 추출
 */
function extractCertsFromHwpBuffer(buf, meta) {
  const cfb = CFB.read(buf, { type: 'buffer' });
  const fileHeader = CFB.find(cfb, 'FileHeader');
  const isCompressed = fileHeader ? (fileHeader.content[36] & 1) !== 0 : true;
  let fullText = '';
  const sectionPaths = cfb.FullPaths
    .filter(p => p.includes('BodyText/Section'))
    .sort((a, b) => {
      const na = parseInt((a.match(/Section(\d+)/) || [])[1] || '0', 10);
      const nb = parseInt((b.match(/Section(\d+)/) || [])[1] || '0', 10);
      return na - nb;
    });

  for (const p of sectionPaths) {
    const entry = CFB.find(cfb, p);
    const raw = Buffer.from(entry.content);
    const data = isCompressed ? zlib.inflateRawSync(raw) : raw;
    fullText += parseHwpSectionText(data) + '\n';
  }

  const certs = [];
  const hasCertHeader = /(?:확인서|허가서)\s*-\s*\d+/.test(fullText);
  const splitRegex = hasCertHeader
    ? /(?=(?:확인서|허가서)\s*-\s*\d+)/g
    : /(?=실증을 위한 규제특례\s*(?:\(연장\)\s*)?확인서|임시허가서)/g;
  const blocks = fullText.split(splitRegex);

  for (const block of blocks) {
    if (!/명\s*칭/.test(block)) continue;
    const rawLines = block.split('\n').map(l => l.trim()).filter(Boolean);
    const groupedCells = [];
    let currentField = '';
    const fieldStarters = [
      /^확인서-/, /^허가서-/, /^실증을 위한 규제특례\s*(?:\(연장\)\s*)?확인서/, /^임시허가서/,
      /^제\s*\d+/, /^규제특례\s*확인\s*(연월일|일자)/, /^허가\s*(연월일|일자)/, /^신청인$/,
      /^(이름|성명)\s*\(회사명\)/, /^회\s*사\s*명/, /^사업자\(법인\)등록번호/, /^주\s*소(\s|$)/, /^대\s*표\s*자(\s|$)/,
      /^확인내용$/, /^임시허가내용$/, /^명\s*칭/, /^주\s*요\s*내\s*용/,
      /^유\s*효\s*기\s*간/, /^(실증을 위한 |임시허가를 위한 )?규제특례 법령/,
      /^구\s*역/, /^기\s*간/, /^규\s*모/, /^조\s*건/,
      /^공통조건/, /^공통사항/, /^「산업융합 촉진법」/, /^붙임$/
    ];

    for (const line of rawLines) {
      if (line === '붙임' || line.startsWith('실증을 위한 관계부처 상세조건')) break;
      const isStarter = fieldStarters.some(re => re.test(line));
      if (isStarter) {
        if (currentField) groupedCells.push(currentField);
        currentField = line;
      } else {
        if (currentField) currentField += '\n' + line;
        else currentField = line;
      }
    }
    if (currentField) groupedCells.push(currentField);

    const parsed = parseCertCells(groupedCells, meta);
    if (parsed) certs.push(parsed);
  }
  return certs;
}

/**
 * 동일 확인서 기본번호(예: 885-1, 885-2, 885-3 -> 제885호) 컨소시엄 과제 병합
 */
function groupConsortiumCerts(certs) {
  const grouped = [];
  const byKey = new Map();

  for (const c of certs) {
    const key = c.baseCertNo
      ? `${c.approvedDate}_${c.baseCertNo}_${normalizeTitle(c.title)}`
      : `${c.approvedDate}_${normalizeCompany(c.company)}_${normalizeTitle(c.title)}`;
    if (!byKey.has(key)) {
      byKey.set(key, {
        ...c,
        companies: [c.company],
        certNos: c.certNo ? [c.certNo] : []
      });
    } else {
      const existing = byKey.get(key);
      if (!existing.companies.includes(c.company)) {
        existing.companies.push(c.company);
      }
      if (c.certNo && !existing.certNos.includes(c.certNo)) {
        existing.certNos.push(c.certNo);
      }
    }
  }

  for (const item of byKey.values()) {
    item.company = item.companies.join(', ');
    item.certNo = item.baseCertNo ? `제${item.baseCertNo}호` : (item.certNos[0] || '');
    delete item.companies;
    delete item.certNos;
    grouped.push(item);
  }
  return grouped;
}

/**
 * [소스 2] 산업통상부(MOTIR) 고시·공고 게시판에서 규제샌드박스 공고문 수집 및 파싱
 */
async function fetchMotirNotices({ maxPages = 1 } = {}) {
  const noticeMap = new Map();
  let successfulPages = 0;
  let lastError = null;

  for (let page = 1; page <= maxPages; page++) {
    const url = `${MOTIR_BOARD_URL}?pageIndex=${page}&searchCondition=1&searchKeyword=${encodeURIComponent('규제샌드박스')}`;
    const r = await fetchWithRetry(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      }
    });
    if (!r.ok) {
      lastError = new Error(`MOTIR board HTTP status ${r.status}`);
      continue;
    }
    successfulPages++;
    const html = await r.text();
    const $ = cheerio.load(html);

    $('table tbody tr').each((i, tr) => {
      const tds = $(tr).find('td');
      if (tds.length < 4) return;
      const noticeNo = $(tds[0]).text().trim();
      const noticeTitle = $(tds[1]).text().replace(/\s+/g, ' ').trim();
      const noticeDate = $(tds[3]).text().trim();
      const href = $(tds[1]).find('a').attr('href') || '';
      if (!href) return;

      const isApproval = noticeTitle.includes('승인 공고');
      const isChange = noticeTitle.includes('변경 공고');
      const isRevoke = noticeTitle.includes('취소 공고') || noticeTitle.includes('철회 공고');
      if (!isApproval && !isChange && !isRevoke) return;

      const viewUrl = MOTIR_BASE_URL + href.split('?')[0];
      if (!noticeMap.has(viewUrl)) {
        noticeMap.set(viewUrl, {
          noticeNo,
          noticeTitle,
          noticeDate,
          viewUrl,
          kind: isRevoke ? 'revoke' : (isApproval ? 'approval' : 'change')
        });
      }
    });
  }

  if (successfulPages === 0 && lastError) {
    throw lastError;
  }

  const notices = Array.from(noticeMap.values());
  const approvalCases = [];
  const changeCases = [];
  const revokeCases = [];
  const parseErrors = [];

  for (const n of notices) {
    try {
      const rView = await fetchWithRetry(n.viewUrl, {
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
      });
      if (!rView.ok) continue;
      const htmlView = await rView.text();
      const $v = cheerio.load(htmlView);

      let attachUrl = '';
      $v('a').each((i, el) => {
        const href = $v(el).attr('href') || '';
        const txt = $v(el).text().replace(/\s+/g, ' ').trim().toLowerCase();
        if (href.includes('/attach/down/') && (txt.includes('.hwpx') || txt.includes('.hwp'))) {
          if (!attachUrl) attachUrl = MOTIR_BASE_URL + href;
        }
      });

      if (!attachUrl) continue;

      const rFile = await fetchWithRetry(attachUrl, {
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
      }, { retries: 3, timeoutMs: 30000 });
      if (!rFile.ok) continue;

      const buf = Buffer.from(await rFile.arrayBuffer());
      const isHwpx = buf[0] === 0x50 && buf[1] === 0x4b;
      const meta = {
        noticeNo: n.noticeNo,
        noticeTitle: n.noticeTitle,
        noticeDate: n.noticeDate,
        sourceUrl: n.viewUrl
      };

      const rawCerts = isHwpx
        ? extractCertsFromHwpxBuffer(buf, meta)
        : extractCertsFromHwpBuffer(buf, meta);
      const groupedCerts = groupConsortiumCerts(rawCerts);
      const h2Certs = groupedCerts.filter(c => isHydrogenRelated(c));

      if (n.kind === 'approval') {
        approvalCases.push(...h2Certs);
      } else if (n.kind === 'change') {
        changeCases.push(...h2Certs);
      } else if (n.kind === 'revoke') {
        revokeCases.push(...h2Certs);
      }
    } catch (err) {
      parseErrors.push({ noticeNo: n.noticeNo, error: err.message });
      console.warn(`  [경고] 산업통상부 공고(${n.noticeNo}) 파싱 중 오류:`, err.message);
    }
  }

  return { noticesCount: notices.length, approvalCases, changeCases, revokeCases, parseErrors };
}

/**
 * 기존 과제 항목에 산업통상부 공고문 상세 데이터 병합(Enrich)
 * - 실질적 필드 변경이 있는 경우에만 lastUpdatedAt 갱신
 */
function mergeMotirIntoCase(target, motirItem, isFromApproval = true, nowIso = new Date().toISOString()) {
  const updated = { ...target };
  const hasExistingPostChange = Boolean(updated.lastChangeNoticeNo || updated.isExtended);

  if (motirItem.isRevoked) {
    updated.isRevoked = true;
    updated.revokedReason = motirItem.revokedReason || '승인 취소/무효화 공고 반영';
    updated.revokedDate = motirItem.revokedDate || motirItem.noticeDate || nowIso.slice(0, 10);
  }

  if (motirItem.isExtended) {
    updated.isExtended = true;
    if (motirItem.certNo) {
      const formattedExt = String(motirItem.certNo).startsWith('제')
        ? motirItem.certNo
        : `제${motirItem.certNo}호`;
      updated.extCertNo = formattedExt;
    }
  } else {
    if (motirItem.certNo && !updated.certNo) {
      const formattedCert = String(motirItem.certNo).startsWith('제')
        ? motirItem.certNo
        : `제${motirItem.certNo}호`;
      updated.certNo = formattedCert;
    }
    if (motirItem.baseCertNo && !updated.baseCertNo) {
      updated.baseCertNo = String(motirItem.baseCertNo).replace(/^제|호$/g, '');
    }
  }

  if (!isFromApproval) {
    if (motirItem.noticeNo && (!updated.lastChangeNoticeNo || (motirItem.noticeDate || '') >= (updated.lastChangeNoticeDate || ''))) {
      updated.lastChangeNoticeNo = motirItem.noticeNo;
      updated.lastChangeNoticeDate = motirItem.noticeDate || '';
      updated.lastChangeUrl = motirItem.motirUrl || motirItem.sourceUrl || '';
    }
  }

  if (motirItem.noticeNo && (!updated.noticeNo || isFromApproval)) {
    updated.noticeNo = motirItem.noticeNo;
  }
  if (motirItem.noticeTitle && (!updated.noticeTitle || isFromApproval)) {
    updated.noticeTitle = motirItem.noticeTitle;
  }
  if (motirItem.noticeDate && (!updated.noticeDate || isFromApproval)) {
    updated.noticeDate = motirItem.noticeDate;
  }
  const incomingMotirUrl = motirItem.motirUrl || (motirItem.sourceUrl && motirItem.sourceUrl.includes('motir.go.kr') ? motirItem.sourceUrl : '');
  if (incomingMotirUrl && (!updated.motirUrl || isFromApproval)) {
    updated.motirUrl = incomingMotirUrl;
  }

  // 이미 변경공고(사후관리/연장)가 반영된 과제에 대해 과거 최초 승인공고가 덮어쓰지 않도록 보호
  const allowContentOverwrite = !isFromApproval || !hasExistingPostChange;

  if (motirItem.area && (!updated.area || (!isFromApproval && motirItem.area !== updated.area) || (allowContentOverwrite && motirItem.area.length > updated.area.length))) {
    updated.area = motirItem.area;
  }
  if (motirItem.validityPeriod && (!updated.validityPeriod || !isFromApproval || (allowContentOverwrite && motirItem.isExtended))) {
    updated.validityPeriod = motirItem.validityPeriod;
  }
  if (motirItem.period && (!updated.period || !isFromApproval || (allowContentOverwrite && motirItem.isExtended))) {
    updated.period = motirItem.period;
  }

  if (
    motirItem.summary &&
    (!updated.summary ||
      updated.summary === updated.title ||
      !isFromApproval ||
      (allowContentOverwrite && motirItem.summary.length > updated.summary.length))
  ) {
    updated.summary = motirItem.summary;
  }

  if (motirItem.regulation && (!updated.regulation || !isFromApproval || (allowContentOverwrite && updated.regulation.length < 15))) {
    updated.regulation = motirItem.regulation;
  }
  if (motirItem.conditions && (!updated.conditions || !isFromApproval || (allowContentOverwrite && updated.conditions.length < 20))) {
    updated.conditions = motirItem.conditions;
  }

  const hasKiat = (updated.sourceUrl && updated.sourceUrl.includes('kiat.or.kr')) ||
                  (updated.dataSource && updated.dataSource.includes('KIAT'));
  if (hasKiat) {
    updated.dataSource = 'KIAT 포털 + 산업통상부 공고';
    if (!updated.sourceUrl) updated.sourceUrl = KIAT_PAGE_URL;
  } else {
    updated.dataSource = updated.dataSource || '산업통상부 공고';
    updated.sourceUrl = updated.motirUrl || motirItem.sourceUrl || updated.sourceUrl || MOTIR_BOARD_URL;
  }

  return updated;
}

/**
 * [소스 3] KIAT 규제법령정비(종료) 현황 API 조회
 */
async function fetchKiatEndLawCases() {
  const endLawItems = [];
  let successfulPages = 0;
  let lastErr = null;

  for (let pageNo = 1; pageNo <= 20; pageNo++) {
    try {
      const params = new URLSearchParams({
        miv_pageNo: String(pageNo),
        miv_pageSize: '15',
        searchkey: '',
        p_keyword: ''
      });
      const res = await fetchWithRetry(KIAT_END_LAW_AJAX_URL, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
          'X-Requested-With': 'XMLHttpRequest',
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        },
        body: params.toString()
      });
      if (!res.ok) {
        lastErr = new Error(`KIAT EndLaw HTTP status ${res.status}`);
        break;
      }
      successfulPages++;
      const html = await res.text();
      const $ = cheerio.load(html);
      let countOnPage = 0;
      $('table tr').each((i, tr) => {
        const tds = $(tr).find('td');
        if (tds.length < 6) return;
        countOnPage++;
        const field = $(tds[1]).text().trim();
        const subField = $(tds[2]).text().trim();
        const title = $(tds[3]).text().replace(/\s+/g, ' ').trim();
        const law = $(tds[4]).text().replace(/\s+/g, ' ').trim();
        const company = $(tds[5]).text().replace(/\s+/g, ' ').trim();
        const status = $(tds[6] || tds[5]).text().replace(/\s+/g, ' ').trim();
        endLawItems.push({ field, subField, title, law, company, status });
      });
      if (countOnPage < 15) break;
    } catch (e) {
      lastErr = e;
      break;
    }
  }

  if (successfulPages === 0 && lastErr) {
    throw lastErr;
  }

  return endLawItems;
}

/**
 * 날짜 범위 문자열에서 종료일(YYYY-MM-DD) 추출
 */
function extractEndDateFromPeriod(str) {
  if (!str) return '';
  const matches = [...String(str).matchAll(/(\d{4})\s*[년.\-\/]\s*(\d{1,2})\s*[월.\-\/]\s*(\d{1,2})\s*일?/g)];
  if (matches.length >= 2) {
    const m = matches[matches.length - 1];
    return `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`;
  }
  return '';
}

/**
 * KIAT 규제법령정비(종료)현황, 승인취소/무효화 및 산업통상부 유효기간 기준에 따른 실증 상태 판정
 */
function determineCaseStatus(item, endLawList = [], referenceDateStr = null) {
  const todayStr = referenceDateStr || new Date().toISOString().slice(0, 10);
  const approvedDate = item.approvedDate || '';
  const normTitle = normalizeTitle(item.title || '');

  // 0. 승인 무효화 / 취소 공고 반영 건 확인
  if (item.isRevoked || item.status === '승인취소') {
    return {
      status: '승인취소',
      statusDetail: item.revokedReason || '승인 무효화/취소 (공고 반영)',
      validityPeriod: item.validityPeriod || `승인 무효화 (${item.revokedDate || todayStr})`
    };
  }

  // 1. KIAT 규제법령정비(종료)현황에서 '완료'된 과제 확인
  const matchedEndLaw = endLawList.find(el => {
    if (el.status !== '완료') return false;
    const elNormTitle = normalizeTitle(el.title);
    if (elNormTitle && normTitle && (normTitle.includes(elNormTitle) || elNormTitle.includes(normTitle))) {
      return true;
    }
    if (el.field === '수소' && el.subField.includes('도심충전소') && normTitle.includes('도심지역수소충전소')) {
      return true;
    }
    return false;
  });

  if (matchedEndLaw || normTitle.includes('도심지역수소충전소')) {
    return {
      status: '종료',
      statusDetail: '실증종료 (법령정비 완료)',
      validityPeriod: item.validityPeriod || '국토계획법 시행령·시행규칙 개정 완료 (정식허가 전환)'
    };
  }

  // 2. 확인서/연장확인서 상 명시적 유효기간 종료일이 있는 경우 확인
  const explicitEndDate = extractEndDateFromPeriod(item.validityPeriod || item.period || '');
  if (explicitEndDate) {
    if (explicitEndDate < todayStr) {
      return {
        status: '종료',
        statusDetail: '실증종료 (유효기간 만료)',
        validityPeriod: item.validityPeriod || item.period || `${approvedDate} ~ ${explicitEndDate}`
      };
    } else {
      return {
        status: '진행중',
        statusDetail: item.isExtended ? '실증 진행중 (특례연장)' : '실증 진행중',
        validityPeriod: item.validityPeriod || item.period || `${approvedDate} ~ ${explicitEndDate}`
      };
    }
  }

  // 3. 단기 실증 조건 경과 여부 확인
  const condAndSum = `${item.conditions || ''} ${item.summary || ''}`;
  if (/2주\s*간\s*실증\s*진행\s*후\s*철거/.test(condAndSum) && approvedDate) {
    const appTime = new Date(approvedDate).getTime();
    const nowTime = new Date(todayStr).getTime();
    if (!isNaN(appTime) && (nowTime - appTime) > 90 * 24 * 60 * 60 * 1000) {
      return {
        status: '종료',
        statusDetail: '실증종료 (단기실증 완료)',
        validityPeriod: item.validityPeriod || `${approvedDate} 승인 (약 2주간 단기 실증 후 철거 완료)`
      };
    }
  }

  // 4. 산업융합 촉진법 제10조의3 법정 특례 유효기간(기본 2년, 1회 연장 시 최대 4년)
  if (approvedDate) {
    const appDateObj = new Date(approvedDate);
    const nowDateObj = new Date(todayStr);
    const diffYears = (nowDateObj - appDateObj) / (365.25 * 24 * 60 * 60 * 1000);

    const hasRecentPostMgmt =
      item.isExtended ||
      (item.lastChangeNoticeDate && item.lastChangeNoticeDate >= '2025-01-01');

    if (diffYears > 4.0) {
      if (hasRecentPostMgmt) {
        return {
          status: '진행중',
          statusDetail: '실증 진행중 (특례연장/사후관리)',
          validityPeriod: item.validityPeriod || `특례연장 및 사후관리 중 (최근 변경공고: 제${item.lastChangeNoticeNo || '-'}호)`
        };
      } else {
        const startYear = parseInt(approvedDate.slice(0, 4), 10);
        const estEndYear = startYear + 4;
        const estEndDate = `${estEndYear}${approvedDate.slice(4)}`;
        return {
          status: '종료',
          statusDetail: '실증종료 (특례기간 만료)',
          validityPeriod: item.validityPeriod || `실증특례 기간 만료 (${approvedDate} 승인, 법정 최대 2+2년 경과 ~ ${estEndDate})`
        };
      }
    }

    if (hasRecentPostMgmt) {
      return {
        status: '진행중',
        statusDetail: item.isExtended ? '실증 진행중 (특례연장)' : '실증 진행중 (사후관리)',
        validityPeriod: item.validityPeriod || '사업실시 개시일로부터 2년 (1회 연장 가능)'
      };
    }
  }

  return {
    status: '진행중',
    statusDetail: '실증 진행중',
    validityPeriod: item.validityPeriod || '사업실시 개시일로부터 2년 (법령정비 시점까지 / 1회 연장 가능)'
  };
}

/**
 * 수소 관련 규제특례 전수/최신 데이터 수집 및 데이터베이스 갱신
 * @param {Object} options
 * @param {boolean} options.fullScan - 전체 전수조사 수행 여부 (기본 true)
 * @param {number} options.recentPages - 최신 변동 감지용 검색 페이지 수
 * @param {string} options.trigger - 실행 트리거 식별자 ('CLI' | 'MONITOR_BOT' | 'API_AUTH_POST' | 'SYNTHETIC_TEST')
 * @param {string} options.isolatedDir - 테스트용 격리 디렉터리 경로 (지정 시 운영 DB를 건드리지 않고 격리 경로에 기록)
 * @param {Object} options.syntheticInput - 가상 A/B·예외 시험용 합성 입력 객체
 * @param {string} options.referenceTimeIso - 재현성 시험용 기준 시각 (지정 시 해당 시각 사용)
 */
async function syncHydrogenSandboxData(options = {}) {
  const {
    fullScan = true,
    recentPages = 3,
    trigger = 'CLI',
    isolatedDir = null,
    syntheticInput = null,
    referenceTimeIso = null
  } = options;

  const startedAtObj = referenceTimeIso ? new Date(referenceTimeIso) : new Date();
  const startedAt = startedAtObj.toISOString();
  const runId = options.runId || generateRunId(startedAtObj);

  const targetDir = isolatedDir ? path.resolve(isolatedDir) : __dirname;
  if (isolatedDir && !fs.existsSync(targetDir)) {
    fs.mkdirSync(targetDir, { recursive: true });
  }

  const dataJsonPath = path.join(targetDir, 'sandbox_cases.json');
  const metaJsonPath = path.join(targetDir, 'sandbox_db_meta.json');
  const runHistoryPath = path.join(targetDir, 'sync_run_history.json');
  const logFilePath = path.join(targetDir, 'monitoring.log');
  const excelPath = path.join(targetDir, '산업융합_규제샌드박스_특례현황.xlsx');

  console.log(`[수집 시작] runId=${runId} | version=${CODE_VERSION} | trigger=${trigger} | 전수조사=${fullScan}`);

  // 이전 메타데이터 로드 (출처별 마지막 성공 시각 보존용)
  let prevMeta = null;
  if (fs.existsSync(metaJsonPath)) {
    try {
      prevMeta = JSON.parse(fs.readFileSync(metaJsonPath, 'utf-8'));
    } catch (e) {
      prevMeta = null;
    }
  }

  // 기존 저장 데이터 로드
  const existingList = [];
  if (fs.existsSync(dataJsonPath)) {
    try {
      const raw = JSON.parse(fs.readFileSync(dataJsonPath, 'utf-8'));
      raw.forEach(item => {
        if (isHydrogenRelated(item)) {
          item.company = (item.company || '').replace(/^\)\s*/, '').trim();
          // 승인일·최초발견일·갱신일 3종 분리 보장
          const firstDisc = item.firstDiscoveredAt || item.firstCollectedAt || startedAt;
          item.firstDiscoveredAt = firstDisc;
          item.firstCollectedAt = firstDisc;
          item.lastUpdatedAt = item.lastUpdatedAt || firstDisc;
          if (!item.discoveryType) {
            const discInfo = classifyDiscoveryType(item.approvedDate, firstDisc, false);
            item.discoveryType = discInfo.discoveryType;
            item.discoveryLabel = discInfo.discoveryLabel;
          }
          existingList.push(item);
        }
      });
      console.log(`기존 수소 과제 DB 로드: ${existingList.length}건`);
    } catch (e) {
      console.warn('기존 JSON 로드 실패, 새로 생성합니다.');
    }
  }

  const prevDbHash = computeDbHash(existingList);
  const prevTotalCount = existingList.length;

  // 실행 전 스냅샷 맵 (변경 감지용)
  const beforeMap = new Map();
  existingList.forEach(it => {
    beforeMap.set(it.id, JSON.parse(JSON.stringify(it)));
  });

  const caseList = JSON.parse(JSON.stringify(existingList));
  const newlyFound = [];
  const updatedItems = [];
  const revokedItems = [];
  const excludedItems = [];
  const touchedExistingIds = new Set();

  // 출처별 수집 상태 초기화
  const prevSources = (prevMeta && prevMeta.sourceStatuses) || {};
  const sourceStatuses = {
    motirNotices: {
      sourceId: 'MOTIR_NOTICE',
      name: '산업통상부 고시·공고 게시판 (HWP/HWPX)',
      url: MOTIR_BOARD_URL,
      status: 'PENDING',
      attemptedAt: startedAt,
      lastSuccessAt: (prevSources.motirNotices && prevSources.motirNotices.lastSuccessAt) || null,
      fetchedCount: 0,
      inputHash: null,
      error: null
    },
    kiatPortal: {
      sourceId: 'KIAT_PORTAL',
      name: '한국산업기술진흥원(KIAT) 규제샌드박스 포털',
      url: KIAT_PAGE_URL,
      status: 'PENDING',
      attemptedAt: startedAt,
      lastSuccessAt: (prevSources.kiatPortal && prevSources.kiatPortal.lastSuccessAt) || null,
      fetchedCount: 0,
      inputHash: null,
      error: null
    },
    kiatEndLaw: {
      sourceId: 'KIAT_END_LAW',
      name: 'KIAT 규제법령정비(실증종료) 현황',
      url: KIAT_END_LAW_PAGE_URL,
      status: 'PENDING',
      attemptedAt: startedAt,
      lastSuccessAt: (prevSources.kiatEndLaw && prevSources.kiatEndLaw.lastSuccessAt) || null,
      fetchedCount: 0,
      inputHash: null,
      error: null
    }
  };

  const rawKiatCollected = [];
  const rawMotirCollected = { approvalCases: [], changeCases: [], revokeCases: [] };
  let rawEndLawCollected = [];

  function upsertKiatItem(item) {
    const evalRes = evaluateHydrogenRelevance(item);
    if (!evalRes.valid) {
      if (evalRes.reason !== 'NO_HYDROGEN_RELEVANCE') {
        excludedItems.push({
          source: 'KIAT_PORTAL',
          title: item && item.title ? item.title : '(제목없음)',
          company: item && item.company ? item.company : '(기업없음)',
          reason: evalRes.reason
        });
      }
      return;
    }

    const idx = caseList.findIndex(
      ex =>
        ex.id === item.id ||
        isSameSandboxCase(ex, item) ||
        (ex.approvedDate === item.approvedDate &&
          normalizeTitle(ex.title) === normalizeTitle(item.title) &&
          companyOverlap(ex.company, item.company))
    );

    if (idx === -1) {
      const discInfo = classifyDiscoveryType(item.approvedDate, startedAt, true);
      const newEntry = {
        ...item,
        id: item.id || buildCaseId(item),
        sourceUrl: item.sourceUrl || KIAT_PAGE_URL,
        dataSource: item.dataSource || 'KIAT 규제샌드박스 포털',
        firstDiscoveredAt: startedAt,
        firstCollectedAt: startedAt,
        lastUpdatedAt: startedAt,
        discoveryType: discInfo.discoveryType,
        discoveryLabel: discInfo.discoveryLabel
      };
      caseList.push(newEntry);
      newlyFound.push(newEntry);
    } else {
      const prev = caseList[idx];
      const merged = {
        ...prev,
        type: item.type || prev.type,
        summary: prev.summary && prev.summary.length >= (item.summary || '').length ? prev.summary : (item.summary || prev.summary),
        regulation: prev.regulation && prev.regulation.length >= (item.regulation || '').length ? prev.regulation : (item.regulation || prev.regulation),
        conditions: prev.conditions && prev.conditions.length >= (item.conditions || '').length ? prev.conditions : (item.conditions || prev.conditions),
        sourceUrl: prev.sourceUrl || item.sourceUrl || KIAT_PAGE_URL,
        dataSource: prev.dataSource && prev.dataSource.includes('산업통상부')
          ? 'KIAT 포털 + 산업통상부 공고'
          : (prev.dataSource || 'KIAT 규제샌드박스 포털')
      };
      const diffs = diffSubstantiveFields(prev, merged);
      if (diffs.length > 0) {
        merged.lastUpdatedAt = startedAt;
        caseList[idx] = merged;
        if (beforeMap.has(prev.id)) touchedExistingIds.add(prev.id);
      }
    }
  }

  // === 입력 수집 단계: 합성 시험 입력(syntheticInput) vs 실제 공식 출처 네트워크 수집 ===
  if (syntheticInput) {
    // 1. KIAT 합성 입력 처리
    if (syntheticInput.simulateKiatError) {
      sourceStatuses.kiatPortal.status = 'FAILED';
      sourceStatuses.kiatPortal.error = syntheticInput.simulateKiatError;
      sourceStatuses.kiatPortal.inputHash = computeSha256({ error: syntheticInput.simulateKiatError });
    } else {
      const kiatItems = Array.isArray(syntheticInput.kiatItems) ? syntheticInput.kiatItems : [];
      rawKiatCollected.push(...kiatItems);
      for (const item of kiatItems) {
        upsertKiatItem(item);
      }
      sourceStatuses.kiatPortal.status = 'SUCCESS';
      sourceStatuses.kiatPortal.fetchedCount = kiatItems.length;
      sourceStatuses.kiatPortal.lastSuccessAt = startedAt;
      sourceStatuses.kiatPortal.inputHash = computeSha256(kiatItems);
    }

    // 2. MOTIR 합성 입력 처리
    if (syntheticInput.simulateMotirError) {
      sourceStatuses.motirNotices.status = 'FAILED';
      sourceStatuses.motirNotices.error = syntheticInput.simulateMotirError;
      sourceStatuses.motirNotices.inputHash = computeSha256({ error: syntheticInput.simulateMotirError });
    } else {
      const approvalCases = Array.isArray(syntheticInput.motirApprovalCases) ? syntheticInput.motirApprovalCases : [];
      const changeCases = Array.isArray(syntheticInput.motirChangeCases) ? syntheticInput.motirChangeCases : [];
      const revokeCases = Array.isArray(syntheticInput.motirRevokeCases) ? syntheticInput.motirRevokeCases : [];
      rawMotirCollected.approvalCases = approvalCases;
      rawMotirCollected.changeCases = changeCases;
      rawMotirCollected.revokeCases = revokeCases;

      sourceStatuses.motirNotices.status = 'SUCCESS';
      sourceStatuses.motirNotices.fetchedCount = approvalCases.length + changeCases.length + revokeCases.length;
      sourceStatuses.motirNotices.lastSuccessAt = startedAt;
      sourceStatuses.motirNotices.inputHash = computeSha256(rawMotirCollected);
    }

    // 3. EndLaw 합성 입력 처리
    if (syntheticInput.simulateEndLawError) {
      sourceStatuses.kiatEndLaw.status = 'FAILED';
      sourceStatuses.kiatEndLaw.error = syntheticInput.simulateEndLawError;
      sourceStatuses.kiatEndLaw.inputHash = computeSha256({ error: syntheticInput.simulateEndLawError });
    } else {
      rawEndLawCollected = Array.isArray(syntheticInput.endLawCases) ? syntheticInput.endLawCases : [];
      sourceStatuses.kiatEndLaw.status = 'SUCCESS';
      sourceStatuses.kiatEndLaw.fetchedCount = rawEndLawCollected.length;
      sourceStatuses.kiatEndLaw.lastSuccessAt = startedAt;
      sourceStatuses.kiatEndLaw.inputHash = computeSha256(rawEndLawCollected);
    }
  } else {
    // [실제 운영 수집]
    // [1~3단계] KIAT 포털 수집
    let kiatSuccessSteps = 0;
    let kiatErrors = [];
    const searchKeywords = fullScan ? ['수소', '수전해', '연료전지'] : ['수소'];
    console.log(`- [1단계] KIAT 포털 과제명 검색 (${searchKeywords.join(', ')}) 수집 중...`);
    for (const kw of searchKeywords) {
      let page = 1;
      const pageSize = 100;
      while (true) {
        try {
          const items = await fetchPage(page, pageSize, 's_nm', kw);
          kiatSuccessSteps++;
          if (!items || items.length === 0) break;
          rawKiatCollected.push(...items);
          for (const item of items) {
            upsertKiatItem(item);
          }
          if (items.length < pageSize || !fullScan) break;
          page++;
        } catch (err) {
          kiatErrors.push(`s_nm(${kw}): ${err.message}`);
          console.warn(`  [경고] KIAT 과제명(${kw}) 검색 중 오류:`, err.message);
          break;
        }
      }
    }

    console.log('- [2단계] KIAT 포털 기업명 검색 (c_nm=수소) 수집 중...');
    try {
      const compItems = await fetchPage(1, 100, 'c_nm', '수소');
      kiatSuccessSteps++;
      rawKiatCollected.push(...compItems);
      for (const item of compItems) {
        upsertKiatItem(item);
      }
    } catch (err) {
      kiatErrors.push(`c_nm(수소): ${err.message}`);
      console.warn('기업명 검색 중 에러:', err.message);
    }

    console.log(`- [3단계] KIAT 최신 일반 과제(${recentPages}페이지) 교차 검증 중...`);
    for (let p = 1; p <= recentPages; p++) {
      try {
        const generalItems = await fetchPage(p, 50);
        kiatSuccessSteps++;
        if (!generalItems || generalItems.length === 0) break;
        rawKiatCollected.push(...generalItems);
        for (const item of generalItems) {
          upsertKiatItem(item);
        }
      } catch (err) {
        kiatErrors.push(`general(p=${p}): ${err.message}`);
        console.warn(`  [경고] KIAT 일반 목록(${p}페이지) 조회 오류:`, err.message);
        break;
      }
    }

    sourceStatuses.kiatPortal.fetchedCount = rawKiatCollected.length;
    sourceStatuses.kiatPortal.inputHash = computeSha256(rawKiatCollected);
    if (kiatSuccessSteps === 0) {
      sourceStatuses.kiatPortal.status = 'FAILED';
      sourceStatuses.kiatPortal.error = kiatErrors.join('; ') || 'KIAT 포털 연결 실패';
    } else if (kiatErrors.length > 0) {
      sourceStatuses.kiatPortal.status = 'PARTIAL_FAILURE';
      sourceStatuses.kiatPortal.lastSuccessAt = startedAt;
      sourceStatuses.kiatPortal.error = kiatErrors.join('; ');
    } else {
      sourceStatuses.kiatPortal.status = 'SUCCESS';
      sourceStatuses.kiatPortal.lastSuccessAt = startedAt;
    }

    // [4단계] 산업통상부(MOTIR) 고시·공고 게시판 공고문(HWP/HWPX) 직접 확인
    const motirPages = fullScan ? 4 : 2;
    console.log(`- [4단계] 산업통상부 고시·공고문(HWP/HWPX) 수집 및 정밀 교차검증 중 (${motirPages}페이지)...`);
    try {
      const motirRes = await fetchMotirNotices({ maxPages: motirPages });
      rawMotirCollected.approvalCases = motirRes.approvalCases || [];
      rawMotirCollected.changeCases = motirRes.changeCases || [];
      rawMotirCollected.revokeCases = motirRes.revokeCases || [];
      console.log(
        `  -> 산업통상부 공고문 ${motirRes.noticesCount}건 분석 완료 (승인: ${rawMotirCollected.approvalCases.length}건, 변경: ${rawMotirCollected.changeCases.length}건, 취소: ${rawMotirCollected.revokeCases.length}건)`
      );
      sourceStatuses.motirNotices.fetchedCount =
        rawMotirCollected.approvalCases.length +
        rawMotirCollected.changeCases.length +
        rawMotirCollected.revokeCases.length;
      sourceStatuses.motirNotices.inputHash = computeSha256(rawMotirCollected);
      if (motirRes.parseErrors && motirRes.parseErrors.length > 0) {
        sourceStatuses.motirNotices.status = 'PARTIAL_FAILURE';
        sourceStatuses.motirNotices.lastSuccessAt = startedAt;
        sourceStatuses.motirNotices.error = `일부 첨부 파싱 오류(${motirRes.parseErrors.length}건)`;
      } else {
        sourceStatuses.motirNotices.status = 'SUCCESS';
        sourceStatuses.motirNotices.lastSuccessAt = startedAt;
      }
    } catch (err) {
      console.warn('산업통상부 공고문 수집 중 오류:', err.message);
      sourceStatuses.motirNotices.status = 'FAILED';
      sourceStatuses.motirNotices.error = err.message;
      sourceStatuses.motirNotices.inputHash = computeSha256({ error: err.message });
    }

    // [4.5단계] KIAT 규제법령정비(종료) 현황 조회
    console.log('- [4.5단계] KIAT 규제법령정비(종료) 현황 확인 중...');
    try {
      rawEndLawCollected = await fetchKiatEndLawCases();
      console.log(`  -> KIAT 규제법령정비 현황 ${rawEndLawCollected.length}건 조회 완료`);
      sourceStatuses.kiatEndLaw.status = 'SUCCESS';
      sourceStatuses.kiatEndLaw.fetchedCount = rawEndLawCollected.length;
      sourceStatuses.kiatEndLaw.lastSuccessAt = startedAt;
      sourceStatuses.kiatEndLaw.inputHash = computeSha256(rawEndLawCollected);
    } catch (err) {
      console.warn('  [경고] KIAT 규제법령정비 현황 조회 오류:', err.message);
      sourceStatuses.kiatEndLaw.status = 'FAILED';
      sourceStatuses.kiatEndLaw.error = err.message;
      sourceStatuses.kiatEndLaw.inputHash = computeSha256({ error: err.message });
    }
  }

  // === [MOTIR 승인·변경·무효화 공고 병합 단계] ===
  if (sourceStatuses.motirNotices.status !== 'FAILED') {
    // 4-1. 승인 공고 반영
    for (const mItem of rawMotirCollected.approvalCases) {
      const evalRes = evaluateHydrogenRelevance(mItem);
      if (!evalRes.valid) {
        excludedItems.push({
          source: 'MOTIR_APPROVAL',
          title: mItem && mItem.title ? mItem.title : '(제목없음)',
          company: mItem && mItem.company ? mItem.company : '(기업없음)',
          reason: evalRes.reason
        });
        continue;
      }

      let idx = caseList.findIndex(
        ex =>
          (!ex.baseCertNo || !mItem.baseCertNo || String(ex.baseCertNo) === String(mItem.baseCertNo)) &&
          ex.approvedDate === mItem.approvedDate &&
          normalizeTitle(ex.title) === normalizeTitle(mItem.title) &&
          companyOverlap(ex.company, mItem.company)
      );
      if (idx === -1) {
        idx = caseList.findIndex(ex => isSameSandboxCase(ex, mItem));
      }
      if (idx === -1) {
        const sameInCaseList = caseList
          .map((ex, i) => ({ ex, i }))
          .filter(({ ex }) => !ex.baseCertNo && ex.approvedDate === mItem.approvedDate && normalizeTitle(ex.title) === normalizeTitle(mItem.title));
        const sameInApprovals = rawMotirCollected.approvalCases.filter(
          ap => ap.approvedDate === mItem.approvedDate && normalizeTitle(ap.title) === normalizeTitle(mItem.title)
        );
        if (sameInCaseList.length === 1 && sameInApprovals.length === 1) {
          idx = sameInCaseList[0].i;
        }
      }

      if (idx !== -1) {
        const prev = caseList[idx];
        const merged = mergeMotirIntoCase(prev, mItem, true, startedAt);
        const diffs = diffSubstantiveFields(prev, merged);
        if (diffs.length > 0) {
          merged.lastUpdatedAt = startedAt;
          caseList[idx] = merged;
          if (beforeMap.has(prev.id)) touchedExistingIds.add(prev.id);
        }
      } else {
        const discInfo = classifyDiscoveryType(mItem.approvedDate, startedAt, true);
        const formattedCertNo = mItem.certNo
          ? (String(mItem.certNo).startsWith('제') ? mItem.certNo : `제${mItem.certNo}호`)
          : '';
        const newEntry = {
          id: mItem.id || buildCaseId(mItem),
          no: 0,
          type: mItem.type || '실증특례',
          certNo: formattedCertNo,
          baseCertNo: mItem.baseCertNo ? String(mItem.baseCertNo).replace(/^제|호$/g, '') : '',
          extCertNo: mItem.isExtended ? formattedCertNo : '',
          noticeNo: mItem.noticeNo || '',
          noticeTitle: mItem.noticeTitle || '',
          noticeDate: mItem.noticeDate || '',
          company: mItem.company,
          title: mItem.title,
          approvedDate: mItem.approvedDate,
          summary: mItem.summary || mItem.title,
          regulation: mItem.regulation || '',
          conditions: mItem.conditions || '',
          area: mItem.area || '',
          validityPeriod: mItem.validityPeriod || '',
          period: mItem.period || '',
          isExtended: !!mItem.isExtended,
          motirUrl: mItem.motirUrl || mItem.sourceUrl || '',
          sourceUrl: mItem.motirUrl || mItem.sourceUrl || MOTIR_BOARD_URL,
          dataSource: '산업통상부 공고',
          firstDiscoveredAt: startedAt,
          firstCollectedAt: startedAt,
          lastUpdatedAt: startedAt,
          discoveryType: discInfo.discoveryType,
          discoveryLabel: discInfo.discoveryLabel
        };
        caseList.push(newEntry);
        newlyFound.push(newEntry);
      }
    }

    // 4-2. 확인서 변경 공고 반영
    for (const cItem of rawMotirCollected.changeCases) {
      const evalRes = evaluateHydrogenRelevance(cItem);
      if (!evalRes.valid) {
        excludedItems.push({
          source: 'MOTIR_CHANGE',
          title: cItem && cItem.title ? cItem.title : '(제목없음)',
          company: cItem && cItem.company ? cItem.company : '(기업없음)',
          reason: evalRes.reason
        });
        continue;
      }
      const idx = caseList.findIndex(ex => isSameSandboxCase(ex, cItem));
      if (idx !== -1) {
        const prev = caseList[idx];
        const merged = mergeMotirIntoCase(prev, cItem, false, startedAt);
        const diffs = diffSubstantiveFields(prev, merged);
        if (diffs.length > 0) {
          merged.lastUpdatedAt = startedAt;
          caseList[idx] = merged;
          if (beforeMap.has(prev.id)) touchedExistingIds.add(prev.id);
        }
      }
    }

    // 4-3. 승인 무효화/취소 공고 반영
    for (const rItem of rawMotirCollected.revokeCases) {
      const idx = caseList.findIndex(ex => isSameSandboxCase(ex, rItem));
      if (idx !== -1) {
        const prev = caseList[idx];
        const merged = mergeMotirIntoCase(
          prev,
          {
            ...rItem,
            isRevoked: true,
            revokedReason: rItem.revokedReason || `승인 무효화/취소 공고 반영 (공고 제${rItem.noticeNo || '-'}호)`,
            revokedDate: rItem.noticeDate || startedAt.slice(0, 10)
          },
          false,
          startedAt
        );
        const diffs = diffSubstantiveFields(prev, merged);
        if (diffs.length > 0) {
          merged.lastUpdatedAt = startedAt;
          caseList[idx] = merged;
          if (beforeMap.has(prev.id)) touchedExistingIds.add(prev.id);
          revokedItems.push({
            id: merged.id,
            title: merged.title,
            company: merged.company,
            noticeNo: rItem.noticeNo || '',
            reason: merged.revokedReason
          });
        }
      }
    }
  }

  // [상태 판정 단계]
  const refDateStr = startedAt.slice(0, 10);
  caseList.forEach(item => {
    const prevStatus = item.status;
    const prevStatusDetail = item.statusDetail;
    const prevValidity = item.validityPeriod;
    const statusInfo = determineCaseStatus(item, rawEndLawCollected, refDateStr);
    item.status = statusInfo.status;
    item.statusDetail = statusInfo.statusDetail;
    item.validityPeriod = statusInfo.validityPeriod;

    if (
      beforeMap.has(item.id) &&
      (prevStatus !== item.status || prevStatusDetail !== item.statusDetail || prevValidity !== item.validityPeriod)
    ) {
      item.lastUpdatedAt = startedAt;
      touchedExistingIds.add(item.id);
    }
  });

  // 기존 과제 중 실질 변경된 항목 및 실증 진행상태 변동 항목 집계 (최종 상태와 실행 전 상태 직접 비교하여 멱등성 보장)
  const statusChangedItems = [];
  for (const item of caseList) {
    if (!beforeMap.has(item.id)) continue;
    const beforeObj = beforeMap.get(item.id);
    const fieldDiffs = diffSubstantiveFields(beforeObj, item);
    const statusChanged = beforeObj.status !== item.status || beforeObj.statusDetail !== item.statusDetail;
    if (statusChanged) {
      statusChangedItems.push({
        id: item.id,
        certNo: item.certNo || '',
        company: item.company,
        title: item.title,
        approvedDate: item.approvedDate,
        prevStatus: beforeObj.status || '진행중',
        prevStatusDetail: beforeObj.statusDetail || '실증 진행중',
        status: item.status || '진행중',
        statusDetail: item.statusDetail || '실증 진행중',
        validityPeriod: item.validityPeriod || '',
        changedAt: startedAt
      });
    }
    if (fieldDiffs.length > 0 || statusChanged) {
      item.lastUpdatedAt = startedAt;
      updatedItems.push({
        id: item.id,
        certNo: item.certNo || '',
        company: item.company,
        title: item.title,
        approvedDate: item.approvedDate,
        changedFields: fieldDiffs.map(d => d.field).concat(statusChanged ? ['status'] : []),
        diffs: fieldDiffs,
        lastUpdatedAt: item.lastUpdatedAt
      });
    } else {
      item.lastUpdatedAt = beforeObj.lastUpdatedAt;
    }
  }

  // [5단계] 정렬 및 번호 재부여 (승인일자 최신순 -> 확인서번호 역순 -> 기업명순)
  const allData = caseList.sort((a, b) => {
    const dateCmp = (b.approvedDate || '').localeCompare(a.approvedDate || '');
    if (dateCmp !== 0) return dateCmp;
    const certA = parseInt(a.baseCertNo || '0', 10);
    const certB = parseInt(b.baseCertNo || '0', 10);
    if (certA !== certB) return certB - certA;
    return (a.company || '').localeCompare(b.company || '', 'ko-KR');
  });

  allData.forEach((item, index) => {
    item.no = index + 1;
  });

  // 최종 DB 해시 및 입력 해시 계산
  const dbHash = computeDbHash(allData);
  const combinedInputHash = computeSha256({
    kiatHash: sourceStatuses.kiatPortal.inputHash,
    motirHash: sourceStatuses.motirNotices.inputHash,
    endLawHash: sourceStatuses.kiatEndLaw.inputHash
  });

  // 전체 실행 상태(runStatus) 판정: 한 출처라도 장애가 있으면 절대 SUCCESS로 표시하지 않음
  const srcList = Object.values(sourceStatuses);
  const failedSources = srcList.filter(s => s.status === 'FAILED');
  const partialSources = srcList.filter(s => s.status === 'PARTIAL_FAILURE');
  let runStatus = 'SUCCESS';
  if (failedSources.length === srcList.length) {
    runStatus = 'FAILED';
  } else if (failedSources.length > 0 || partialSources.length > 0) {
    runStatus = 'PARTIAL_FAILURE';
  }

  const endedCount = allData.filter(d => d.status === '종료').length;
  const revokedTotalCount = allData.filter(d => d.status === '승인취소' || d.isRevoked).length;
  const activeCount = allData.length - endedCount - revokedTotalCount;

  const newApprovalItems = newlyFound.filter(it => it.discoveryType === 'NEW_APPROVAL');
  const historicalDiscoveryItems = newlyFound.filter(it => it.discoveryType === 'HISTORICAL_LATE_DISCOVERY');

  const completedAt = new Date().toISOString();
  const durationMs = Math.max(0, Date.now() - startedAtObj.getTime());

  const counts = {
    prevTotalCount,
    totalCount: allData.length,
    addedCount: newlyFound.length,
    newApprovalCount: newApprovalItems.length,
    historicalDiscoveryCount: historicalDiscoveryItems.length,
    updatedCount: updatedItems.length,
    statusChangedCount: statusChangedItems.length,
    revokedCount: revokedItems.length,
    excludedCount: excludedItems.length,
    unchangedCount: Math.max(0, prevTotalCount - updatedItems.length),
    activeCount,
    endedCount,
    revokedTotalCount
  };

  const addedSummaryItems = newlyFound.map(it => ({
    id: it.id,
    certNo: it.certNo || '',
    type: it.type || '실증특례',
    company: it.company,
    title: it.title,
    approvedDate: it.approvedDate,
    status: it.status || '진행중',
    statusDetail: it.statusDetail || '실증 진행중',
    firstDiscoveredAt: it.firstDiscoveredAt,
    discoveryType: it.discoveryType,
    discoveryLabel: it.discoveryLabel,
    sourceUrl: it.motirUrl || it.sourceUrl,
    dataSource: it.dataSource
  }));

  const currentUpdateSummary = {
    checkedAt: completedAt,
    trigger,
    runStatus,
    addedCount: newlyFound.length,
    newApprovalCount: newApprovalItems.length,
    statusChangedCount: statusChangedItems.length,
    updatedCount: updatedItems.length,
    revokedCount: revokedItems.length,
    addedItems: addedSummaryItems.slice(0, 20),
    statusChangedItems: statusChangedItems.slice(0, 20)
  };

  const hasNotableChange = newlyFound.length > 0 || statusChangedItems.length > 0 || revokedItems.length > 0;
  const lastChangedSummary = hasNotableChange
    ? currentUpdateSummary
    : (prevMeta && prevMeta.lastChangedSummary) || null;

  const isCloudTrigger =
    trigger === 'GITHUB_ACTIONS_WEEKLY' ||
    trigger === 'GITHUB_ACTIONS_MANUAL' ||
    trigger === 'CLOUD_WEEKLY_SYNC';

  const scheduleInfo = {
    cronUtc: '0 0 * * 1',
    cronKst: '0 9 * * 1',
    timezone: 'Asia/Seoul',
    label: '매주 월요일 오전 09:00 자동 업데이트',
    mode: isCloudTrigger ? 'CLOUD_AUTO' : 'WEB_REPOSITORY_AUTO',
    nextScheduledAt: getNextMonday9amKstIso(new Date(completedAt)),
    checkItems: [
      '신규 규제특례 추가 여부 (KIAT 포털 · 산업통상부 공고문)',
      '실증 진행 여부 및 상태 변동 (진행중 · 연장 · 법령정비 종료 · 기간만료 · 승인취소)'
    ]
  };

  // 통합 실행 기록 레코드 생성 (DB와 실행로그 연결 핵심 구조)
  const runRecord = {
    runId,
    trigger,
    runStatus,
    startedAt,
    completedAt,
    durationMs,
    codeVersion: CODE_VERSION,
    inputHash: combinedInputHash,
    prevDbHash,
    dbHash,
    counts,
    sourceStatuses,
    addedItems: addedSummaryItems,
    statusChangedItems,
    updatedItems,
    revokedItems,
    excludedItems
  };

  // DB 메타데이터 객체 생성 (화면 표시 및 검산용)
  const dbMeta = {
    schemaVersion: '1.2.0',
    codeVersion: CODE_VERSION,
    currentRunId: runId,
    lastRunStatus: runStatus,
    lastSyncedAt: completedAt,
    inputHash: combinedInputHash,
    prevDbHash,
    dbHash,
    counts,
    sourceStatuses,
    schedule: scheduleInfo,
    lastUpdateSummary: currentUpdateSummary,
    lastChangedSummary,
    completenessNotice: COMPLETENESS_NOTICE
  };

  // [6단계] JSON 데이터베이스, 메타데이터, 실행 원장, 실행 로그 동시 갱신
  fs.writeFileSync(dataJsonPath, JSON.stringify(allData, null, 2), 'utf-8');
  fs.writeFileSync(metaJsonPath, JSON.stringify(dbMeta, null, 2), 'utf-8');

  // 실행 이력 원장(sync_run_history.json) 누적 기록
  let runHistory = [];
  if (fs.existsSync(runHistoryPath)) {
    try {
      runHistory = JSON.parse(fs.readFileSync(runHistoryPath, 'utf-8'));
      if (!Array.isArray(runHistory)) runHistory = [];
    } catch (e) {
      runHistory = [];
    }
  }
  runHistory.push(runRecord);
  fs.writeFileSync(runHistoryPath, JSON.stringify(runHistory, null, 2), 'utf-8');

  // monitoring.log에 실행 ID·코드버전·입력해시·DB해시·건수가 연결된 정형 기록 추가
  const korTime = new Date(completedAt).toLocaleString('ko-KR', { timeZone: 'Asia/Seoul' });
  const logSummaryLine =
    `[${korTime}] [SYNC_LEDGER] runId=${runId} | status=${runStatus} | trigger=${trigger} | ` +
    `version=${CODE_VERSION} | inputHash=${combinedInputHash.slice(0, 16)}... | ` +
    `prevDbHash=${prevDbHash.slice(0, 16)}... -> dbHash=${dbHash.slice(0, 16)}... | ` +
    `total=${counts.totalCount} (added=${counts.addedCount}[신규승인:${counts.newApprovalCount},과거승인발견:${counts.historicalDiscoveryCount}], ` +
    `statusChanged=${counts.statusChangedCount}, updated=${counts.updatedCount}, revoked=${counts.revokedCount}, excluded=${counts.excludedCount}, unchanged=${counts.unchangedCount})`;
  fs.appendFileSync(logFilePath, logSummaryLine + '\n', 'utf-8');

  console.log(`[완료] JSON DB 및 실행원장 저장: ${dataJsonPath} (runId=${runId}, dbHash=${dbHash.slice(0, 12)}...)`);

  // 운영 디렉터리 실행인 경우 대시보드 앱 데이터(data.js, data.json, meta.json), 엑셀, 독립 HTML 동기화
  if (!isolatedDir) {
    const appDir = path.join(__dirname, 'app');
    if (!fs.existsSync(appDir)) {
      fs.mkdirSync(appDir, { recursive: true });
    }
    const appDataJsPath = path.join(appDir, 'data.js');
    const appDataJsonPath = path.join(appDir, 'data.json');
    const appMetaJsonPath = path.join(appDir, 'meta.json');
    const dataJsContent =
      'window.HYDROGEN_CASES = ' + JSON.stringify(allData, null, 2) + ';\n' +
      'window.HYDROGEN_META = ' + JSON.stringify(dbMeta, null, 2) + ';\n';
    fs.writeFileSync(appDataJsPath, dataJsContent, 'utf-8');
    fs.writeFileSync(appDataJsonPath, JSON.stringify(allData, null, 2), 'utf-8');
    fs.writeFileSync(appMetaJsonPath, JSON.stringify(dbMeta, null, 2), 'utf-8');
    console.log(`[완료] 대시보드 웹 데이터 저장: ${appDataJsPath}, ${appDataJsonPath}, ${appMetaJsonPath}`);

    // [7단계] Excel 데이터베이스 갱신 (승인일자 / 최초발견일 / 최종갱신일 3종 분리 반영)
    const excelRows = allData.map(item => ({
      '연번': item.no,
      '특례구분': item.type,
      '실증상태': item.status || '진행중',
      '상태상세': item.statusDetail || '실증 진행중',
      '신규구분': item.discoveryLabel || (item.discoveryType === 'HISTORICAL_LATE_DISCOVERY' ? '과거 승인 수집분' : '최근 신규 승인'),
      '확인서번호': item.certNo || '-',
      '산업부공고번호': item.noticeNo ? `제${item.noticeNo}호` : '-',
      '기업(기관)명': item.company,
      '과제명': item.title,
      '승인일자(의결일)': item.approvedDate,
      '최초발견일시': item.firstDiscoveredAt || item.firstCollectedAt || '-',
      '최종갱신일시': item.lastUpdatedAt || '-',
      '유효기간/실증기간': item.validityPeriod || '-',
      '주요 실증/사업 내용': item.summary,
      '관련 규제 및 법령': item.regulation,
      '부가조건': item.conditions,
      '실증구역': item.area || '-',
      '데이터출처': item.dataSource || 'KIAT 규제샌드박스 포털',
      '원문링크': item.motirUrl || item.sourceUrl
    }));

    const worksheet = XLSX.utils.json_to_sheet(excelRows);
    worksheet['!cols'] = [
      { wch: 6 },   // 연번
      { wch: 11 },  // 특례구분
      { wch: 11 },  // 실증상태
      { wch: 24 },  // 상태상세
      { wch: 26 },  // 신규구분
      { wch: 12 },  // 확인서번호
      { wch: 16 },  // 산업부공고번호
      { wch: 28 },  // 기업명
      { wch: 50 },  // 과제명
      { wch: 15 },  // 승인일자
      { wch: 24 },  // 최초발견일시
      { wch: 24 },  // 최종갱신일시
      { wch: 36 },  // 유효기간
      { wch: 48 },  // 주요 내용
      { wch: 45 },  // 관련 규제
      { wch: 55 },  // 부가조건
      { wch: 30 },  // 실증구역
      { wch: 24 },  // 데이터출처
      { wch: 35 }   // 원문링크
    ];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '수소_규제샌드박스_특례현황');
    XLSX.writeFile(workbook, excelPath);
    console.log(`[완료] Excel DB 저장: ${excelPath}`);

    const appExcelPath = path.join(appDir, '산업융합_규제샌드박스_특례현황.xlsx');
    try {
      fs.copyFileSync(excelPath, appExcelPath);
    } catch (e) {}

    try {
      const { generateStandaloneHtml } = require('./export_standalone');
      generateStandaloneHtml();
    } catch (e) {
      console.error('단일 HTML 생성 오류:', e.message);
    }
  }

  return {
    runId,
    runStatus,
    codeVersion: CODE_VERSION,
    startedAt,
    completedAt,
    inputHash: combinedInputHash,
    prevDbHash,
    dbHash,
    counts,
    sourceStatuses,
    schedule: scheduleInfo,
    lastUpdateSummary: currentUpdateSummary,
    totalCount: allData.length,
    newCount: newlyFound.length,
    newApprovalCount: newApprovalItems.length,
    historicalDiscoveryCount: historicalDiscoveryItems.length,
    statusChangedCount: statusChangedItems.length,
    updatedCount: updatedItems.length,
    revokedCount: revokedItems.length,
    excludedCount: excludedItems.length,
    newlyFound,
    statusChangedItems,
    updatedItems,
    revokedItems,
    excludedItems,
    allData
  };
}

if (require.main === module) {
  const isFast = process.argv.includes('--fast') || process.argv.includes('-f');
  const fullScan = isFast ? false : true;
  const recentPages = isFast ? 5 : 3;

  console.log(`[실행 모드] ${isFast ? '⚡ 빠른 최신화 모드 (KIAT + 산업통상부 최신 공고문)' : '🔄 전수 정밀조사 모드 (KIAT 전수 + 산업통상부 전체 공고문)'}`);

  syncHydrogenSandboxData({ fullScan, recentPages, trigger: 'CLI' })
    .then(res => {
      console.log('\n=== [수소 규제특례 통합 최신화 결과] ===');
      console.log(`- 실행 ID (runId): ${res.runId}`);
      console.log(`- 코드 버전: ${res.codeVersion}`);
      console.log(`- 수집 상태: ${res.runStatus}`);
      console.log(`- 입력 해시 (SHA-256): ${res.inputHash}`);
      console.log(`- DB 해시 (SHA-256): ${res.dbHash}`);
      console.log(`- 수소 관련 규제특례 총 누적: ${res.totalCount}건`);
      console.log(`- 이번 실행 추가: ${res.newCount}건 (최근 신규승인: ${res.newApprovalCount}건, 과거승인 신규발견: ${res.historicalDiscoveryCount}건)`);
      console.log(`- 기존 과제 변경: ${res.updatedCount}건 / 승인무효화: ${res.revokedCount}건 / 예외차단: ${res.excludedCount}건`);
      if (res.newCount > 0) {
        console.log('\n[신규 수집된 수소 규제특례 과제 목록]');
        res.newlyFound.forEach((it, idx) => {
          const certBadge = it.certNo ? `(${it.certNo}) ` : '';
          const srcBadge = it.noticeNo ? `[공고 ${it.noticeNo}] ` : '';
          console.log(`${idx + 1}. [${it.discoveryLabel}] [승인일:${it.approvedDate}] [${it.type}] ${srcBadge}${certBadge}${it.company} - ${it.title}`);
        });
      }
    })
    .catch(err => {
      console.error('수집 중 오류 발생:', err);
      process.exit(1);
    });
}

module.exports = {
  CODE_VERSION,
  COMPLETENESS_NOTICE,
  computeSha256,
  computeDbHash,
  classifyDiscoveryType,
  evaluateHydrogenRelevance,
  isSameSandboxCase,
  syncHydrogenSandboxData,
  isHydrogenRelated,
  fetchPage,
  fetchMotirNotices,
  DATA_JSON_PATH,
  META_JSON_PATH,
  RUN_HISTORY_PATH,
  LOG_FILE_PATH,
  EXCEL_PATH
};
