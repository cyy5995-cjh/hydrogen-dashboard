/**
 * 수소 규제특례 주간 자동 최신화 엔진 (웹저장소 / GitHub Actions 클라우드 자동화 전용)
 * - 로컬 PC 전원이 꺼져 있어도 매주 월요일 오전 09:00(KST) GitHub Actions에서 자동 실행
 * - 점검 항목:
 *   1) 신규 규제특례 추가 여부 (KIAT 규제샌드박스 포털 + 산업통상부 고시·공고문 HWP/HWPX)
 *   2) 실증 진행 여부 변동 (진행중 · 특례연장 · 법령정비 종료 · 유효기간/법정기간 만료 · 승인취소)
 * - 결과 산출물:
 *   sandbox_cases.json, sandbox_db_meta.json, app/data.js, app/data.json, app/meta.json,
 *   산업융합_규제샌드박스_특례현황.xlsx, app/산업융합_규제샌드박스_특례현황.xlsx,
 *   app/standalone.html, 수소_규제특례_대시보드_공유용.html
 */
const fs = require('fs');
const path = require('path');
const { syncHydrogenSandboxData } = require('./sandbox_collector');

const ALERT_HISTORY_FILE = path.join(__dirname, 'daily_alert_history.json');

function formatKstDateTime(isoStr) {
  const d = isoStr ? new Date(isoStr) : new Date();
  const kst = new Date(d.getTime() + 9 * 60 * 60 * 1000);
  const pad = n => String(n).padStart(2, '0');
  return `${kst.getUTCFullYear()}-${pad(kst.getUTCMonth() + 1)}-${pad(kst.getUTCDate())} ${pad(kst.getUTCHours())}:${pad(kst.getUTCMinutes())}:${pad(kst.getUTCSeconds())} KST`;
}

function buildMarkdownSummary(result) {
  const lines = [];
  const counts = result.counts || {};
  lines.push('## 💧 수소 규제특례 주간 자동 최신화 리포트');
  lines.push('');
  lines.push(`- **실행 시각**: ${formatKstDateTime(result.completedAt)}`);
  lines.push(`- **실행 상태**: \`${result.runStatus}\` (\`${result.runId}\`)`);
  lines.push(`- **정기 스케줄**: 매주 월요일 오전 09:00 (KST) — 다음 예정: ${formatKstDateTime(result.schedule && result.schedule.nextScheduledAt)}`);
  lines.push('');
  lines.push('### 📊 핵심 점검 결과 (특례 추가 여부 · 실증 진행 여부)');
  lines.push('| 구분 | 건수 | 비고 |');
  lines.push('| :--- | :---: | :--- |');
  lines.push(`| 전체 수소 규제특례 | **${counts.totalCount || 0}건** | 진행중 ${counts.activeCount || 0}건 · 종료 ${counts.endedCount || 0}건 · 취소 ${counts.revokedTotalCount || 0}건 |`);
  lines.push(`| 🆕 신규 특례 추가 | **${counts.addedCount || 0}건** | 최근 신규승인 ${counts.newApprovalCount || 0}건 · 과거승인 발견 ${counts.historicalDiscoveryCount || 0}건 |`);
  lines.push(`| 🔄 실증 진행상태 변동 | **${counts.statusChangedCount || 0}건** | 진행중 ↔ 연장 · 종료 · 승인취소 변동 |`);
  lines.push(`| 📝 기존 과제 내용 갱신 | **${counts.updatedCount || 0}건** | 조건·구역·유효기간·공고 변경 포함 |`);
  lines.push('');

  if (result.newlyFound && result.newlyFound.length > 0) {
    lines.push('### 🆕 추가된 규제특례 과제');
    result.newlyFound.forEach((it, i) => {
      lines.push(`${i + 1}. **[${it.type || '실증특례'}]** ${it.title} — ${it.company} (승인일: ${it.approvedDate || '-'}, 상태: ${it.statusDetail || it.status || '진행중'})`);
    });
    lines.push('');
  }

  if (result.statusChangedItems && result.statusChangedItems.length > 0) {
    lines.push('### 🔄 실증 진행 여부 변동 과제');
    result.statusChangedItems.forEach((sc, i) => {
      lines.push(`${i + 1}. **${sc.title}** (${sc.company}): \`${sc.prevStatusDetail || sc.prevStatus}\` → \`${sc.statusDetail || sc.status}\``);
    });
    lines.push('');
  }

  lines.push('### 🌐 출처별 수집 상태');
  Object.values(result.sourceStatuses || {}).forEach(src => {
    const icon = src.status === 'SUCCESS' ? '✅' : (src.status === 'PARTIAL_FAILURE' ? '⚠️' : '❌');
    lines.push(`- ${icon} **${src.name}**: ${src.status} (수집 ${src.fetchedCount || 0}건${src.error ? `, 오류: ${src.error}` : ''})`);
  });

  return lines.join('\n') + '\n';
}

async function runWeeklySync() {
  const ghEvent = process.env.GITHUB_EVENT_NAME || '';
  const isFast = process.argv.includes('--fast');
  const trigger =
    ghEvent === 'schedule'
      ? 'GITHUB_ACTIONS_WEEKLY'
      : ghEvent === 'workflow_dispatch'
      ? 'GITHUB_ACTIONS_MANUAL'
      : process.env.GITHUB_ACTIONS === 'true'
      ? 'CLOUD_WEEKLY_SYNC'
      : 'WEEKLY_SYNC_CLI';

  console.log('========================================================================');
  console.log('🤖 [수소 규제특례 주간 자동 최신화 시작]');
  console.log(`⏰ 실행 시각: ${formatKstDateTime(new Date().toISOString())}`);
  console.log(`🚀 실행 트리거: ${trigger} | 정밀조사: ${!isFast}`);
  console.log('🔎 점검 항목: (1) 특례 추가 여부  (2) 실증 진행/종료/연장/취소 여부');
  console.log('========================================================================\n');

  const result = await syncHydrogenSandboxData({
    fullScan: !isFast,
    recentPages: 5,
    trigger
  });

  const hasNotableChanges =
    result.newCount > 0 || result.statusChangedCount > 0 || result.updatedCount > 0 || result.revokedCount > 0;

  if (hasNotableChanges) {
    let alertHistory = [];
    if (fs.existsSync(ALERT_HISTORY_FILE)) {
      try {
        alertHistory = JSON.parse(fs.readFileSync(ALERT_HISTORY_FILE, 'utf-8'));
        if (!Array.isArray(alertHistory)) alertHistory = [];
      } catch (e) {
        alertHistory = [];
      }
    }
    alertHistory.push({
      runId: result.runId,
      checkedAt: result.completedAt,
      trigger,
      runStatus: result.runStatus,
      codeVersion: result.codeVersion,
      inputHash: result.inputHash,
      prevDbHash: result.prevDbHash,
      dbHash: result.dbHash,
      newCount: result.newCount,
      newApprovalCount: result.newApprovalCount,
      historicalDiscoveryCount: result.historicalDiscoveryCount,
      statusChangedCount: result.statusChangedCount,
      updatedCount: result.updatedCount,
      revokedCount: result.revokedCount,
      newItems: result.newlyFound,
      statusChangedItems: result.statusChangedItems,
      updatedItems: result.updatedItems,
      revokedItems: result.revokedItems
    });
    fs.writeFileSync(ALERT_HISTORY_FILE, JSON.stringify(alertHistory, null, 2), 'utf-8');
  }

  const mdSummary = buildMarkdownSummary(result);
  console.log('\n' + mdSummary);

  if (process.env.GITHUB_STEP_SUMMARY) {
    try {
      fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY, mdSummary, 'utf-8');
    } catch (e) {
      console.warn('GITHUB_STEP_SUMMARY 기록 실패:', e.message);
    }
  }

  if (result.runStatus === 'FAILED') {
    console.error('❌ [경고] 모든 외부 출처(산업통상부·KIAT) 연결에 실패하여 기존 데이터를 유지합니다.');
    if (process.env.FAIL_ON_TOTAL_FAILURE === 'true') {
      process.exit(1);
    }
  }

  return result;
}

if (require.main === module) {
  runWeeklySync().catch(err => {
    console.error('❌ 주간 자동 최신화 중 치명적 오류 발생:', err);
    process.exit(1);
  });
}

module.exports = { runWeeklySync, buildMarkdownSummary };
