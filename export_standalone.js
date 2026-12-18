/**
 * 수소 규제특례 대시보드 단일 파일(Standalone) 내보내기 스크립트 (v1.2.0)
 * - 별도 서버나 네트워크 연결 없이도 Windows, macOS, iOS/iPadOS(Safari/파일 앱)에서
 *   100% 동작하는 독립 대시보드 HTML을 생성합니다.
 */
const fs = require('fs');
const os = require('os');
const path = require('path');

function generateStandaloneHtml() {
  const templatePath = path.join(__dirname, 'app', 'index.html');
  const dataJsonPath = path.join(__dirname, 'sandbox_cases.json');
  const metaJsonPath = path.join(__dirname, 'sandbox_db_meta.json');
  const outputPath = path.join(__dirname, '수소_규제특례_대시보드_공유용.html');
  const appStandalonePath = path.join(__dirname, 'app', 'standalone.html');

  if (!fs.existsSync(templatePath)) {
    console.error('오류: app/index.html 템플릿 파일을 찾을 수 없습니다.');
    return false;
  }
  if (!fs.existsSync(dataJsonPath)) {
    console.error('오류: sandbox_cases.json 데이터 파일을 찾을 수 없습니다.');
    return false;
  }

  let html = fs.readFileSync(templatePath, 'utf-8');
  const casesData = JSON.parse(fs.readFileSync(dataJsonPath, 'utf-8'));
  let metaData = null;
  if (fs.existsSync(metaJsonPath)) {
    try {
      metaData = JSON.parse(fs.readFileSync(metaJsonPath, 'utf-8'));
    } catch (e) {
      metaData = null;
    }
  }

  // data.js 로드 스크립트를 인라인 데이터 + 메타데이터로 치환
  const inlineScript = `
  <!-- 수소 규제특례 인라인 데이터 및 동기화 메타데이터 (Windows · macOS · iOS 단독 실행 모드) -->
  <script>
    window.HYDROGEN_CASES = ${JSON.stringify(casesData, null, 2)};
    window.HYDROGEN_META = ${JSON.stringify(metaData, null, 2)};
  </script>
`;

  html = html.replace('<script src="data.js"></script>', inlineScript);

  fs.writeFileSync(outputPath, html, 'utf-8');
  fs.writeFileSync(appStandalonePath, html, 'utf-8');

  // 사용자 바탕화면(Windows / macOS Desktop) 파일도 함께 동기화
  const homeDir = os.homedir ? os.homedir() : (process.env.USERPROFILE || process.env.HOME || '');
  if (homeDir) {
    const userDesktop = path.join(homeDir, 'Desktop');
    const desktopOutputPath = path.join(userDesktop, '수소_규제특례_대시보드_공유용.html');
    if (fs.existsSync(userDesktop)) {
      try {
        fs.writeFileSync(desktopOutputPath, html, 'utf-8');
        console.log(`✅ 바탕화면 배포용 HTML 동기화 완료: ${desktopOutputPath}`);
      } catch (e) {}
    }
  }

  console.log(`✅ 단일 배포용 HTML 생성 완료: ${outputPath} (${(fs.statSync(outputPath).size / 1024).toFixed(1)} KB)`);
  return true;
}

if (require.main === module) {
  generateStandaloneHtml();
}

module.exports = { generateStandaloneHtml };
