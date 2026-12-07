// 생성 탭 + 업로드 탭 모두 동작한다. 테마 전환/튜토리얼은 다음 단계에서 채운다.
//
// 파이썬 쪽(webview_app.py의 Api 클래스)과의 통신 방향 두 가지:
//   JS -> Python : window.pywebview.api.<메서드>(인자) - Promise를 돌려준다.
//   Python -> JS : window.evaluate_js('함수(...)')로 아래 window.on* 함수들을 직접 부른다.
//
// OS 드래그앤드롭으로 끌어놓은 파일의 진짜 경로(브라우저 File 객체가 아니라
// 실제 파일시스템 경로)는 webview_app.py의 _setup_drag_drop이 pywebview의
// webview.dom 이벤트로 받아서 window.onFilesDropped로 넘겨준다 - 이 파일은
// 시각 효과(드래그 중 테두리 강조)만 담당한다.

const state = {
  doc: [],
  condition: [],
  // 사양표는 도면마다 따로 매칭한다(실제로 요청받음 - 도면 여러 개를 같이
  // 돌릴 때 사양표가 서로 섞이면 안 됨) - 도면 경로를 키로 쓴다.
  // docSpecs[도면경로] = { spec: [엑셀...], specImages: [캡처이미지...] }
  // (한 도면 안에서는 spec/specImages가 서로 배타적 - 하나 넣으면 다른 쪽은 비움)
  docSpecs: {},
  outputDir: '',
  running: false,
  theme: 'dark',
};

function docSpecEntry(docPath) {
  return state.docSpecs[docPath] || (state.docSpecs[docPath] = { spec: [], specImages: [] });
}

const IMAGE_EXTENSIONS = ['.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff'];
function isImagePath(path) {
  const lower = path.toLowerCase();
  return IMAGE_EXTENSIONS.some((ext) => lower.endsWith(ext));
}

function $(id) { return document.getElementById(id); }

function ready(fn) {
  if (window.pywebview && window.pywebview.api) fn();
  else window.addEventListener('pywebviewready', fn);
}

// ------------------------------------------------------------ 타이틀바

function wireTitleBar() {
  $('tb-minimize').addEventListener('click', () => window.pywebview.api.win_minimize());
  $('tb-maximize').addEventListener('click', () => window.pywebview.api.win_toggle_maximize());
  $('tb-close').addEventListener('click', () => window.pywebview.api.win_close());
}

// ------------------------------------------------------------ 테마(다크/라이트)

function applyTheme(theme) {
  state.theme = theme;
  document.documentElement.dataset.theme = theme;
  if (viewer) viewer.scene.background = new THREE.Color(viewerBgFromCss());
}

function wireThemeToggle() {
  $('theme-btn').addEventListener('click', () => {
    const next = state.theme === 'light' ? 'dark' : 'light';
    applyTheme(next);
    window.pywebview.api.save_theme(next);
  });
}

// ------------------------------------------------------------ 화면 설명(튜토리얼)
//
// 옛 PySide6 GUI의 화면 설명 오버레이와 같은 방식 - 한 번에 한 칸만 파란
// 테두리로 강조하고 그 옆에 말풍선을 띄운다. 지금 활성 탭(사이드바)에
// 맞는 단계 목록을 고른다.

const TUTORIAL_STEPS = {
  generate: [
    ['#dz-doc', 'IGES(.igs/.iges) 파일을 여기로 끌어다 놓거나 찾아보기로 고르세요. 여러 개 넣으면 도면마다 따로 처리해 결과도 따로 저장합니다. 최소 하나는 반드시 지정해야 합니다.'],
    ['#doc-spec-rows', '어떤 부품이 어느 사양(차종/트림)에 몇 개씩 들어가는지 정리한 표입니다. IGES 파이프라인은 거리 기반으로만 판넬조합을 찾기 때문에, 같은 자리에 사양별로 겹쳐 배치된 판넬을 가려내려면 사양표가 필요합니다. 도면마다 맞는 사양표를 따로 넣습니다(도면을 넣으면 그 아래 도면 이름별로 칸이 생깁니다). 한 도면 안에서 엑셀은 여러 개 골라도 전부 합쳐서 쓰고, 캡처 이미지 여러 장을 넣으면 OCR로 자동 인식합니다(Win+Shift+S로 캡처한 뒤 그 도면 칸을 클릭하고 Ctrl+V). 엑셀과 이미지는 동시에 넣을 수 없고 나중에 넣은 쪽으로 바뀝니다.'],
    ['#dz-condition', '기존에 승인된 용접조건표를 넣으세요. 여러 개 가능하고, 구버전/신버전 원본을 그대로 올려도 자동으로 인식해서 읽습니다.'],
    ['#dz-output', '용접조건표를 저장할 폴더입니다. 비워둬도 output 폴더에 저장됩니다(없으면 자동으로 만듭니다). 기본으로 파일이 덮어써지니 원치 않는다면 폴더를 새로 만들거나 경로를 바꿔주세요.'],
    ['#run-btn', '위 내용을 다 채웠으면 눌러서 시작하세요. 시작하면 실행 로그 화면으로 자동으로 넘어갑니다.'],
    ['#reset-btn', '입력한 내용을 전부 처음 상태로 되돌립니다.'],
  ],
  log: [
    ['#log-preview', 'IGES 분석이 끝나는 즉시 도면 형상을 3D로 보여줍니다(캡처·저장이 끝날 때까지 기다리지 않습니다) - 마우스로 회전/줌할 수 있습니다.'],
    ['#log-stepper', 'IGES 분석부터 조건표 생성까지 지금 어느 단계인지 보여줍니다.'],
    ['#log-percent', '전체 진행률입니다.'],
    ['#log-toggle-btn', '눌러서 상세 텍스트 로그를 펼치거나 접을 수 있습니다.'],
    ['#log-bottom-row', '완료되면 여기서 결과 파일과 폴더를 바로 열 수 있습니다.'],
  ],
  upload: [
    ['#dz-upload', '실무자가 확정한 과거 용접조건표 엑셀(.xlsx)만 올리세요. 예측값이나 검토 전 값이 섞이면 안 됩니다.'],
    ['#upload-diagnose-btn', '먼저 눌러서 진단만 받습니다(아직 DB에 안 들어갑니다) - 서버가 단위(ms/CY), 전류·시간 뒤바뀜, 중복 업로드 여부를 확인해줍니다. 서버가 켜져 있어야 동작하고, 꺼져 있으면 이 탭 전체를 쓸 수 없습니다.'],
    ['#upload-diag-output', '진단 결과입니다. [오류]가 있으면 넣을 수 없고, [주의]는 넣을 수는 있지만 사람이 이유를 보고 판단해야 합니다.'],
    ['#upload-drawing-text', '차종·부위 이름입니다. 진단 결과가 제안한 값이 자동으로 채워지며, 필요하면 고쳐도 됩니다.'],
    ['#upload-replace-row', '같은 이름으로 이미 들어간 실측 데이터가 있고 이 파일이 그 개정본일 때만 체크하세요 - 기존 것을 지우고 이걸로 교체합니다.'],
    ['#upload-commit-btn', '진단을 확인했으면 눌러서 실제로 서버 DB에 넣습니다.'],
  ],
};

let tutorialSteps = [];
let tutorialIndex = 0;

function currentPage() {
  return document.querySelector('.nav-btn.active').dataset.page;
}

function _unionRect(a, b) {
  const left = Math.min(a.left, b.left);
  const top = Math.min(a.top, b.top);
  const right = Math.max(a.right, b.right);
  const bottom = Math.max(a.bottom, b.bottom);
  return { left, top, right, bottom, width: right - left, height: bottom - top };
}

// 강조 박스(#tutorial-highlight) 위치는 renderTutorialStep이 부를 때
// getBoundingClientRect()로 딱 한 번만 계산한다 - 그 뒤에 화면(page-generate
// 등)을 스크롤하면 대상 요소는 화면상에서 움직이는데 강조 박스는 그 자리에
// 그대로 남아 엉뚱한 곳을 가리키게 된다(실제로 지적받음 - "스크롤되면 박스
// 벗어남"). 튜토리얼이 떠 있는 동안은 아예 그 페이지 스크롤을 잠가서 이
// 어긋남 자체가 생기지 않게 한다.
let _tutorialScrollLockEl = null;

function startTutorial() {
  const steps = TUTORIAL_STEPS[currentPage()] || [];
  // 3D 미리보기 카드처럼 조건부로 hidden인 대상은 지금 실제로 안 보이면
  // 건너뛴다 - 있어도 rect가 전부 0이라 강조 테두리가 한 점으로 찌그러진다.
  tutorialSteps = steps.filter(([selector]) => {
    const el = document.querySelector(selector);
    return el && el.getClientRects().length > 0;
  });
  if (!tutorialSteps.length) return;
  tutorialIndex = 0;
  $('tutorial-overlay').hidden = false;
  _tutorialScrollLockEl = document.getElementById(`page-${currentPage()}`);
  if (_tutorialScrollLockEl) _tutorialScrollLockEl.style.overflow = 'hidden';
  renderTutorialStep();
}

function closeTutorial() {
  $('tutorial-overlay').hidden = true;
  document.querySelectorAll('.field-label.tutorial-label-active')
    .forEach((el) => el.classList.remove('tutorial-label-active'));
  if (_tutorialScrollLockEl) {
    _tutorialScrollLockEl.style.overflow = '';
    _tutorialScrollLockEl = null;
  }
}

function renderTutorialStep() {
  const [selector, text] = tutorialSteps[tutorialIndex];
  const target = document.querySelector(selector);

  // 이번 단계가 가리키는 field-row의 라벨 글자도 같이 강조한다(박스
  // 테두리만으론 옆 이름이 뭔지 한눈에 안 들어와서 - 실제로 지적받음).
  // 이전 단계에서 켜둔 라벨은 항상 먼저 끈다.
  document.querySelectorAll('.field-label.tutorial-label-active')
    .forEach((el) => el.classList.remove('tutorial-label-active'));
  const label = target.closest('.field-row')?.querySelector('.field-label');
  if (label) label.classList.add('tutorial-label-active');

  // 강조 구멍(#tutorial-highlight, CSS의 box-shadow 스포트라이트 트릭)을
  // target 하나만 감싸면 옆 라벨은 계속 어두운 막 밑에 깔린다 - 라벨까지
  // 포함하는 사각형으로 넓혀서 라벨 글자도 막에 안 덮이게 한다.
  const targetRect = target.getBoundingClientRect();
  const rect = label ? _unionRect(targetRect, label.getBoundingClientRect()) : targetRect;

  const highlight = $('tutorial-highlight');
  highlight.style.left = `${rect.left - 4}px`;
  highlight.style.top = `${rect.top - 4}px`;
  highlight.style.width = `${rect.width + 8}px`;
  highlight.style.height = `${rect.height + 8}px`;

  // 아래쪽 60px는 이전/다음/닫기 자리로 항상 비워둔다 - 말풍선이 거기까지
  // 침범하면 버튼이랑 겹친다(원래 Qt 버전에서 실제로 겪은 문제, 그대로 이식).
  const navZoneTop = window.innerHeight - 60;
  const margin = 10;

  const callout = $('tutorial-callout');
  callout.textContent = text;
  callout.style.maxWidth = `${Math.min(520, Math.max(200, window.innerWidth - 40))}px`;
  callout.style.left = '0px';
  callout.style.top = '0px';
  const calloutH = callout.offsetHeight;
  const calloutW = callout.offsetWidth;

  // 아래에 안 들어가면 무조건 위로 갔었는데, "위"가 화면 안에 있기만
  // 하면 됐지 그 자리에 다른 큰 요소(예: 남는 공간을 먹고 늘어난 옆
  // 카드)가 있는지는 안 봤다 - 그러면 그 요소 한가운데에 말풍선이
  // 겹쳐서 뜬다(실제로 겪음: 과거용접조건표 박스가 커진 뒤 사양표 칸
  // 설명이 그 박스 위에 겹쳐 보임). 아래/위 중 실제로 여유 공간이 더
  // 넓은 쪽을 고르도록 바꿔서, 웬만하면 빈 공간 쪽에 뜨게 한다.
  const spaceBelow = navZoneTop - rect.bottom - margin;
  const spaceAbove = rect.top - margin;
  let y = (spaceBelow >= calloutH || spaceBelow >= spaceAbove)
    ? rect.bottom + margin
    : rect.top - margin - calloutH;
  y = Math.max(8, Math.min(y, navZoneTop - calloutH));

  const x = Math.max(8, Math.min(rect.left, window.innerWidth - calloutW - 8));

  callout.style.left = `${x}px`;
  callout.style.top = `${y}px`;

  $('tutorial-counter').textContent = `${tutorialIndex + 1} / ${tutorialSteps.length}`;
  $('tutorial-prev').disabled = tutorialIndex === 0;
  $('tutorial-next').textContent = tutorialIndex < tutorialSteps.length - 1 ? '다음 >' : '완료';
}

function wireTutorial() {
  $('help-btn').addEventListener('click', startTutorial);
  $('tutorial-overlay').addEventListener('click', closeTutorial);
  $('tutorial-callout').addEventListener('click', (e) => e.stopPropagation());
  $('tutorial-nav').addEventListener('click', (e) => e.stopPropagation());
  $('tutorial-prev').addEventListener('click', () => {
    if (tutorialIndex > 0) { tutorialIndex -= 1; renderTutorialStep(); }
  });
  $('tutorial-next').addEventListener('click', () => {
    if (tutorialIndex < tutorialSteps.length - 1) { tutorialIndex += 1; renderTutorialStep(); }
    else closeTutorial();
  });
  $('tutorial-close').addEventListener('click', closeTutorial);
  window.addEventListener('resize', () => {
    if (!$('tutorial-overlay').hidden) renderTutorialStep();
  });
}

// ------------------------------------------------------------ 사이드바 탭

const PAGE_HEADER = {
  generate: ['스팟용접 조건 자동조회 시스템', ''],
  log: ['실행 로그', '처리 진행 상황과 완료된 작업 결과를 표시합니다'],
  upload: ['과거 조건표 업로드', '팀 서버에 실측 데이터를 진단 후 등록합니다'],
};

function wireNav() {
  document.querySelectorAll('.nav-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.nav-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      const page = btn.dataset.page;
      $('page-generate').hidden = page !== 'generate';
      $('page-log').hidden = page !== 'log';
      $('page-upload').hidden = page !== 'upload';
      // 3D 미리보기 렌더 루프는 실행 로그 페이지를 벗어나면 반드시 멈추고
      // (다른 탭에서의 DOM 조작과 프레임 예산을 다투지 않게), 돌아왔을 때
      // 미리보기가 떠 있으면(hidden 아니면) 다시 돌린다.
      if (page !== 'log') {
        stopViewerLoop();
      } else if (!$('log-preview').hidden) {
        startViewerLoop();
      }
      const [title, subtitle] = PAGE_HEADER[page];
      $('content-title').textContent = title;
      $('content-subtitle').textContent = subtitle;
      if (page === 'upload' && !uploadState.checking) {
        // Qt 버전의 showEvent와 같은 이유 - 다른 탭 보는 사이 서버가
        // 켜지거나 꺼졌을 수 있으니 이 탭에 올 때마다 다시 확인한다.
        checkHealth();
      }
    });
  });
}

// ------------------------------------------------------------ 업로드 탭

const uploadState = {
  filePath: '',
  diag: null,
  serverConnected: null,
  checking: false,
};

const _STATUS_TEXT = {
  checking: '서버 상태 확인 중...',
  disconnected: '서버에 연결할 수 없음 - 팀 서버가 켜져 있는지 확인하세요',
};

function _fmtRange(label, r) {
  if (!r) return `${label}: (없음)`;
  return `${label}: ${r.min} ~ ${r.max} (${r.n}건)`;
}

function setUploadStatus(kind, text) {
  const dot = $('upload-status-dot');
  dot.className = `status-dot ${kind}`;
  $('upload-status-text').textContent = text;
}

function applyUploadButtonStates() {
  const connected = !!uploadState.serverConnected;
  $('upload-diagnose-btn').disabled = !connected;
  $('upload-commit-btn').disabled = !(connected && uploadState.diag && uploadState.diag.ok);
}

async function checkHealth() {
  if (uploadState.checking) return;
  uploadState.checking = true;
  $('upload-refresh-btn').disabled = true;
  setUploadStatus('checking', _STATUS_TEXT.checking);

  const result = await window.pywebview.api.check_health();
  uploadState.checking = false;
  $('upload-refresh-btn').disabled = false;
  uploadState.serverConnected = !!result;
  if (result) {
    setUploadStatus('connected', `서버 연결됨 (학습 데이터 ${result.records ?? '?'}건)`);
  } else {
    setUploadStatus('disconnected', _STATUS_TEXT.disconnected);
  }
  applyUploadButtonStates();
}

function resetDiagState() {
  uploadState.diag = null;
  $('upload-commit-status').textContent = '';
  applyUploadButtonStates();
}

function setUploadFileLocked(locked) {
  const zone = $('dz-upload');
  zone.style.pointerEvents = locked ? 'none' : '';
  zone.style.opacity = locked ? '0.6' : '';
  document.querySelector('[data-browse="upload"]').disabled = locked;
}

async function startDiagnose() {
  if (!uploadState.filePath) {
    await showAlert('올릴 조건표 엑셀 파일을 먼저 선택하세요.', { kind: 'warn' });
    return;
  }
  resetDiagState();
  $('upload-diag-output').textContent = '서버에 보내는 중... (파일 크기에 따라 시간이 걸릴 수 있습니다)';
  $('upload-diagnose-btn').disabled = true;
  setUploadFileLocked(true);

  const diag = await window.pywebview.api.diagnose_upload(uploadState.filePath);
  onDiagnoseFinished(diag);
}

function onDiagnoseFinished(diag) {
  setUploadFileLocked(false);

  if (!diag) {
    uploadState.serverConnected = false;
    setUploadStatus('disconnected', _STATUS_TEXT.disconnected);
    applyUploadButtonStates();
    $('upload-diag-output').textContent =
      '서버에 연결할 수 없습니다.\n\n' +
      '팀 서버가 켜져 있는지, 접속 주소 설정이 맞는지 확인하세요.';
    return;
  }

  uploadState.diag = diag;
  const lines = [];
  lines.push(`파일: ${diag.filename || ''}`);
  lines.push(`판정: ${diag.ok ? 'OK - 넣을 수 있습니다' : '넣을 수 없습니다'}`);
  (diag.errors || []).forEach((e) => lines.push(`  [오류] ${e}`));
  (diag.warnings || []).forEach((w) => lines.push(`  [주의] ${w}`));

  if (diag.ok) {
    lines.push('');
    lines.push(`양식 인식: ${diag['양식']}`);
    lines.push(`읽은 행: ${diag['읽은_행']} / 들어갈 행: ${diag['들어갈_행']}`);
    const excluded = diag['제외'] || {};
    if (Object.keys(excluded).length) {
      lines.push('제외: ' + Object.entries(excluded).map(([k, v]) => `${k} ${v}건`).join(', '));
    }
    const values = diag['값범위'] || {};
    lines.push(_fmtRange('전류(kA)', values['전류_kA']));
    lines.push(_fmtRange('시간(CY)', values['시간_CY']));
    lines.push(_fmtRange('스퀴즈(CY)', values['스퀴즈_CY']));
    const samples = diag['이상치_샘플'] || [];
    if (samples.length) lines.push('이상치 샘플: ' + samples.join(', '));
    const prev = diag['기존'] || [];
    if (prev.length) {
      lines.push('');
      lines.push('같은 이름으로 이미 올라간 것:');
      prev.forEach((p) => lines.push(`  - ${p.filename} (${p.n_rows}건, ${p.uploaded_at})`));
    }
    $('upload-drawing-text').value = diag.drawing || '';
    const replaceCheck = $('upload-replace-check');
    replaceCheck.checked = false;
    replaceCheck.disabled = !prev.length;
  }

  applyUploadButtonStates();
  $('upload-diag-output').textContent = lines.join('\n');
}

async function startCommit() {
  if (!uploadState.diag || !uploadState.diag.token) {
    await showAlert('먼저 진단을 실행하세요.', { kind: 'warn' });
    return;
  }
  const drawing = $('upload-drawing-text').value.trim();
  if (!drawing) {
    await showAlert('차종·부위 이름을 입력하세요.', { kind: 'warn' });
    return;
  }
  const replace = $('upload-replace-check').checked;
  if (replace) {
    const ok = confirm(
      `'${drawing}' 이름으로 이미 들어간 실측 데이터를 지우고 이 파일로 교체합니다.\n` +
      '되돌릴 수 없습니다(단, 서버에 커밋 직전 백업은 남습니다). 계속할까요?');
    if (!ok) return;
  }

  $('upload-commit-btn').disabled = true;
  $('upload-commit-status').textContent = '서버에 넣는 중...';
  setUploadFileLocked(true);

  const result = await window.pywebview.api.commit_upload(uploadState.diag.token, drawing, replace);
  onCommitFinished(result);
}

function onCommitFinished(result) {
  setUploadFileLocked(false);

  if (!result) {
    uploadState.serverConnected = false;
    setUploadStatus('disconnected', _STATUS_TEXT.disconnected);
    $('upload-commit-status').textContent = '서버에 연결할 수 없어 넣지 못했습니다.';
    applyUploadButtonStates();
    return;
  }

  if (!result.ok) {
    $('upload-commit-status').textContent = `실패: ${result.error || '알 수 없는 오류'}`;
    applyUploadButtonStates();
    return;
  }

  $('upload-commit-status').textContent =
    `완료 - ${result.inserted || 0}건 추가` +
    (result.removed ? `, 기존 ${result.removed}건 교체` : '') +
    ` (서버 전체 ${result.total_records ?? '?'}건)`;
  // 같은 파일을 다시 진단 없이 또 넣는 사고를 막는다.
  uploadState.diag = null;
  applyUploadButtonStates();
}

function wireUpload() {
  $('upload-refresh-btn').addEventListener('click', checkHealth);
  $('upload-diagnose-btn').addEventListener('click', startDiagnose);
  $('upload-commit-btn').addEventListener('click', startCommit);
}

// ------------------------------------------------------------ 드롭존/파일 선택
//
// 클릭(찾아보기)과 OS 드래그앤드롭 둘 다 같은 곳(renderDropZone)으로 모은다.
// 드래그앤드롭은 pywebview의 webview.dom 이벤트(webview_app.py의
// _setup_drag_drop)가 진짜 파일 경로를 뽑아 window.onFilesDropped로
// 넘겨준다 - 여기 JS는 dragover/dragenter/dragleave로 테두리 강조 표시만
// 담당하고, 실제 파일 처리는 browse()/onFilesDropped가 같은 로직을 쓴다.

const DZ_PLACEHOLDER = {
  doc: '파일을 끌어다 놓거나 클릭해서 선택하세요',
  condition: '비워두면 저장된 폴더의 조건표를 자동으로 씁니다',
  upload: '과거 조건표 엑셀(.xlsx) 파일을 끌어다 놓거나 클릭해서 선택하세요',
};
const DOC_SPEC_PLACEHOLDER = '엑셀 또는 캡처 이미지, 여러 개 가능';
const DZ_ICON = '<svg viewBox="0 0 24 24"><path d="M12 3v12M12 3l-4 4M12 3l4 4M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/></svg>';

// 파일명에 <, ", & 같은 문자가 있으면 innerHTML 문자열 조립이 DOM을 깨뜨릴
// 수 있어(실제 지적받음) 항상 DOM API로 칩을 만든다. 사양표 캡처 이미지는
// 로컬 file:// 경로라 <img>로 바로 미리보기가 된다(fetch()와 달리 <img src>는
// file://에서도 막히지 않는다) - 눈으로 어떤 캡처인지 바로 구분하려고 붙였다.
function buildFileChip(path, { thumb = false, onRemove }) {
  const chip = document.createElement('span');
  chip.className = 'file-chip';
  if (thumb) {
    const img = document.createElement('img');
    img.className = 'chip-thumb';
    img.alt = '';
    loadLocalImage(path).then((dataUri) => { if (dataUri) img.src = dataUri; });
    img.addEventListener('click', (e) => { e.stopPropagation(); openImageLightbox(path); });
    chip.appendChild(img);
  }
  const nameSpan = document.createElement('span');
  nameSpan.title = path;
  nameSpan.textContent = path.split(/[\\/]/).pop();
  chip.appendChild(nameSpan);
  const removeBtn = document.createElement('button');
  removeBtn.className = 'chip-remove';
  removeBtn.textContent = '×';
  removeBtn.addEventListener('click', (e) => { e.stopPropagation(); onRemove(); });
  chip.appendChild(removeBtn);
  return chip;
}

// 로컬 이미지를 <img src>에 바로 못 쓴다 - pywebview가 이 페이지를 file://가
// 아니라 자체 내장 HTTP 서버로 서빙해서(webview.util.is_local_url 참고),
// file:///... 로 가리키면 출처가 달라(http -> file) 브라우저가 막는다
// (실제로 겪음 - 사양표 캡처 이미지가 항상 깨져 보였음). 3D 미리보기 STL이랑
// 같은 방식으로, 파이썬이 base64로 읽어준 걸 data: URI로 바꿔서 쓴다.
const IMG_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff' };
async function loadLocalImage(path) {
  const b64 = await window.pywebview.api.read_file_base64(path);
  if (!b64) return null;
  const ext = path.split('.').pop().toLowerCase();
  return `data:${IMG_MIME[ext] || 'image/png'};base64,${b64}`;
}

// 사양표 캡처 이미지 썸네일(32px)이 너무 작아서 내용이 안 보인다는 지적에
// 따라 클릭하면 원본 크기로 띄운다(실제로 요청받음 - "클릭 → 크게 보기 →
// 닫기"만, 여러 장 넘겨보기는 없음).
function openImageLightbox(path) {
  $('image-lightbox-img').src = '';
  $('image-lightbox').hidden = false;
  loadLocalImage(path).then((dataUri) => { if (dataUri) $('image-lightbox-img').src = dataUri; });
}
function closeImageLightbox() {
  $('image-lightbox').hidden = true;
  $('image-lightbox-img').src = '';
}
function wireImageLightbox() {
  $('image-lightbox').addEventListener('click', closeImageLightbox);
  $('image-lightbox-img').addEventListener('click', (e) => e.stopPropagation());
  $('image-lightbox-close').addEventListener('click', closeImageLightbox);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !$('image-lightbox').hidden) closeImageLightbox();
  });
}

// 브라우저 기본 alert()는 OS 네이티브 스타일이라 앱 디자인과 안 어울린다는
// 지적에 따라 카드/버튼 스타일에 맞춘 자체 모달로 대체. alert()과 똑같이
// "확인"을 누를 때까지 기다리는 용도로 쓸 수 있게 Promise를 돌려준다 -
// 호출부는 그냥 `await showAlert(...)`로 기존 alert() 자리에 넣으면 된다.
let _alertResolve = null;
function showAlert(message, { title = '', kind = 'error' } = {}) {
  return new Promise((resolve) => {
    $('alert-modal-title').textContent = title;
    $('alert-modal-message').textContent = message;
    $('alert-modal-card').classList.toggle('kind-warn', kind === 'warn');
    $('alert-modal-icon').textContent = kind === 'warn' ? '!' : '✕';
    $('alert-modal-overlay').hidden = false;
    _alertResolve = resolve;
    $('alert-modal-ok').focus();
  });
}
function _closeAlertModal() {
  if ($('alert-modal-overlay').hidden) return;
  $('alert-modal-overlay').hidden = true;
  const resolve = _alertResolve;
  _alertResolve = null;
  if (resolve) resolve();
}
function wireAlertModal() {
  $('alert-modal-ok').addEventListener('click', _closeAlertModal);
  document.addEventListener('keydown', (e) => {
    if ((e.key === 'Escape' || e.key === 'Enter') && !$('alert-modal-overlay').hidden) _closeAlertModal();
  });
}

function renderDropZone(kind) {
  if (kind === 'output') {
    $('output-dir-text').textContent = state.outputDir || 'output';
    return;
  }

  const zone = $(`dz-${kind}`);
  const paths = kind === 'upload' ? (uploadState.filePath ? [uploadState.filePath] : []) : state[kind];

  zone.innerHTML = '';
  if (!paths.length) {
    zone.classList.remove('has-files');
    zone.innerHTML = `${DZ_ICON}<span class="dz-placeholder">${DZ_PLACEHOLDER[kind]}</span>`;
    if (kind === 'doc') renderDocSpecRows();
    return;
  }

  zone.classList.add('has-files');
  for (const p of paths) {
    zone.appendChild(buildFileChip(p, {
      onRemove: () => {
        if (kind === 'upload') { uploadState.filePath = ''; resetDiagState(); }
        else state[kind] = state[kind].filter((x) => x !== p);
        if (kind === 'doc') delete state.docSpecs[p];   // 도면을 빼면 거기 매칭해둔 사양표도 같이 지운다
        renderDropZone(kind);
      },
    }));
  }
  if (kind === 'doc') renderDocSpecRows();
}

// ------------------------------------------------------------ 도면별 사양표
//
// 도면을 여러 개 같이 돌릴 수 있게 되면서(gui/worker.py 스케줄러) 사양표도
// 도면마다 맞는 걸로 따로 매칭해야 한다 - 그래서 "사양표"는 전역 드롭존
// 하나가 아니라 state.doc 각 항목마다 한 줄씩(도면 이름 + 그 도면 전용
// 미니 드롭존)으로 그린다. 도면이 1개뿐이어도 같은 구조로 통일한다
// (실제로 요청받음 - "그냥 ui를 2개이상일때 처럼 통일하자").
function renderDocSpecRows() {
  const wrap = $('doc-spec-rows');
  if (!wrap) return;
  wrap.innerHTML = '';
  for (const docPath of state.doc) {
    const entry = docSpecEntry(docPath);
    const row = document.createElement('div');
    row.className = 'doc-spec-row';

    const name = document.createElement('span');
    name.className = 'doc-spec-row-name';
    name.title = docPath;
    name.textContent = docPath.split(/[\\/]/).pop();
    row.appendChild(name);

    const zone = document.createElement('div');
    zone.className = 'drop-zone drop-zone-mini dz-doc-spec';
    zone.dataset.docPath = docPath;
    zone.tabIndex = 0;
    const paths = entry.specImages.length ? entry.specImages : entry.spec;
    if (paths.length) {
      zone.classList.add('has-files');
      for (const p of paths) {
        zone.appendChild(buildFileChip(p, {
          thumb: entry.specImages.length > 0,
          onRemove: () => {
            if (entry.specImages.length) entry.specImages = entry.specImages.filter((x) => x !== p);
            else entry.spec = entry.spec.filter((x) => x !== p);
            renderDocSpecRows();
          },
        }));
      }
    } else {
      zone.innerHTML = `${DZ_ICON}<span class="dz-placeholder">${DOC_SPEC_PLACEHOLDER}</span>`;
    }
    zone.addEventListener('click', () => browseDocSpec(docPath));
    zone.addEventListener('dragover', (e) => e.preventDefault());
    zone.addEventListener('dragenter', (e) => { e.preventDefault(); zone.classList.add('drag-over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
    zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('drag-over'); });
    row.appendChild(zone);

    const browseBtn = document.createElement('button');
    browseBtn.className = 'browse-btn';
    browseBtn.textContent = '찾아보기';
    browseBtn.addEventListener('click', () => browseDocSpec(docPath));
    row.appendChild(browseBtn);

    wrap.appendChild(row);
  }
  // 위 dz-doc-spec 칸들은 방금 새로 만든 DOM 노드라 파이썬 쪽 드래그앤드롭
  // 연결(실제 OS 파일 경로 수신)이 아직 안 돼 있다 - 매번 다시 걸어준다.
  window.pywebview.api.rewire_doc_spec_dropzones();
}

function addDocSpecFiles(docPath, paths) {
  if (!paths || !paths.length) return;
  const entry = docSpecEntry(docPath);
  // 이미지가 하나라도 섞여 있으면 이미지 모드로 - 엑셀과는 배타적이다
  // (옛 PySide6 SpecInputWidget과 같은 규칙: 하나를 넣으면 다른 쪽은 비움).
  const images = paths.filter(isImagePath);
  const excels = paths.filter((p) => !isImagePath(p));
  if (images.length) {
    entry.spec = [];
    for (const p of images) if (!entry.specImages.includes(p)) entry.specImages.push(p);
  } else if (excels.length) {
    entry.specImages = [];
    for (const p of excels) if (!entry.spec.includes(p)) entry.spec.push(p);
  }
  renderDocSpecRows();
}

async function browseDocSpec(docPath) {
  const fileTypes = ['사양표 (*.xlsx;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff)', '엑셀 (*.xlsx)', '이미지 (*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff)'];
  const paths = await window.pywebview.api.browse_files(true, fileTypes);
  addDocSpecFiles(docPath, paths);
}

// 도면 칸은 IGES(.igs/.iges)만 처리할 수 있다 - 찾아보기 창은 필터를
// "모든 파일"로 바꿔서 다른 파일도 고를 수 있고, 드래그앤드롭은 애초에
// 확장자 필터가 없어서 아무 파일이나 끌어다 놓을 수 있다. 예전엔 그대로
// 받아뒀다가 한참 뒤 "실행" 누르고 나서야(IGES 읽기 실패로) 오류가
// 나서 실행 한 번을 통째로 날렸다(실제로 지적받음) - 여기서 미리 걸러서
// 애초에 목록에 안 들어가게만 한다(팝업으로 안 알림 - 실제로 요청받음).
const DOC_ALLOWED_EXT = ['.igs', '.iges'];

function addFiles(kind, paths) {
  if (!paths || !paths.length) return;
  if (kind === 'upload') {
    uploadState.filePath = paths[0];
    resetDiagState();
  } else if (kind === 'doc') {
    for (const p of paths) {
      const lower = p.toLowerCase();
      if (!DOC_ALLOWED_EXT.some((ext) => lower.endsWith(ext))) continue;
      if (!state.doc.includes(p)) state.doc.push(p);
    }
  } else {
    for (const p of paths) {
      if (!state[kind].includes(p)) state[kind].push(p);
    }
  }
  renderDropZone(kind);
}

async function browse(kind) {
  if (kind === 'output') {
    const dir = await window.pywebview.api.browse_folder();
    if (dir) { state.outputDir = dir; renderDropZone('output'); }
    return;
  }
  const multiple = kind !== 'upload';
  const fileTypes = kind === 'doc'
    ? ['IGES 파일 (*.igs;*.iges)', '모든 파일 (*.*)']
    : ['엑셀 (*.xlsx)', '모든 파일 (*.*)'];
  const paths = await window.pywebview.api.browse_files(multiple, fileTypes);
  addFiles(kind, paths);
}

// ------------------------------------------------------------ 최근 사용한 파일
//
// 같은 도면/사양표를 반복 쓸 때 매번 찾아보기 안 하고 클릭 한 번으로 다시
// 채우는 용도. 실제 목록(gui_settings.json)은 파이썬(Api.start_run)이
// 저장하는데, 여기서도 실행 누르는 즉시 낙관적으로 화면에 반영한다 -
// 다음 실행/새로고침을 안 기다려도 되게. 도면/사양표 둘 다 구조가 같아서
// kind로 구분하는 공용 함수로 만들었다(사양표 쪽은 캡처 이미지가 아니라
// 엑셀만 대상 - Api.start_run이 spec_path만 기록함).

const MAX_RECENT_ITEMS = 8;   // 파이썬 쪽 저장 개수(gui/app.py) - 목록 자체는 이만큼 쌓아둔다
const MAX_VISIBLE_RECENT = 3;   // 화면엔 최신 3개만 - 넘치면 스크롤 대신 그냥 안 보여준다(실제로 요청받음)
// "최근 사용한 사양표" 카드는 뺐다 - 사양표가 이제 도면마다 따로 매칭되는
// 구조라(renderDocSpecRows) "클릭 한 번으로 전역에 채우기"가 더 이상 안
// 맞는 개념이라서. gui/app.py의 get_recent_specs/기록 자체는 남겨뒀다
// (나중에 도면별 버전으로 다시 붙일 수도 있어서 백엔드는 안 건드림).
const RECENT_CONFIG = {
  doc: { cardId: 'recent-docs-card', listId: 'recent-docs-list', api: 'get_recent_docs' },
};
const recentCache = { doc: [] };

function renderRecentList(kind, paths) {
  const { cardId, listId } = RECENT_CONFIG[kind];
  const card = $(cardId);
  const list = $(listId);
  list.innerHTML = '';
  if (!paths || !paths.length) {
    card.hidden = true;
    return;
  }
  card.hidden = false;
  for (const p of paths.slice(0, MAX_VISIBLE_RECENT)) {
    const chip = document.createElement('button');
    chip.type = 'button';
    chip.className = 'recent-chip';
    chip.title = p;
    const name = p.split(/[\\/]/).pop();
    const nameSpan = document.createElement('span');
    nameSpan.textContent = name;
    chip.appendChild(nameSpan);
    chip.addEventListener('click', () => addFiles(kind, [p]));
    list.appendChild(chip);
  }
}

async function checkRecentList(kind) {
  const { api } = RECENT_CONFIG[kind];
  recentCache[kind] = (await window.pywebview.api[api]()) || [];
  renderRecentList(kind, recentCache[kind]);
}

function checkRecentDocs() { return checkRecentList('doc'); }

// Windows 경로는 대소문자/구분자가 달라도 같은 파일일 수 있어서(파이썬 쪽
// _norm_path와 같은 이유) 단순 문자열 비교로는 중복 제거가 안 됐다.
function _normPathJs(p) {
  return p.toLowerCase().replace(/\//g, '\\');
}

function recordRecentLocally(kind, paths) {
  let recent = recentCache[kind].slice();
  for (const p of paths) {
    const norm = _normPathJs(p);
    recent = recent.filter((x) => _normPathJs(x) !== norm);
    recent.unshift(p);
  }
  recentCache[kind] = recent.slice(0, MAX_RECENT_ITEMS);
  renderRecentList(kind, recentCache[kind]);
}

// Python(webview_app.py의 _setup_drag_drop)이 evaluate_js로 직접 호출한다 -
// OS 탐색기에서 실제로 끌어다 놓은 파일의 전체 경로(브라우저 File 객체가
// 아니라 진짜 파일시스템 경로)가 여기로 넘어온다.
window.onFilesDropped = function (kind, paths) {
  addFiles(kind, paths);
};

// 도면별 사양표 미니 드롭존 전용 - gui/app.py의 rewire_doc_spec_dropzones가
// 매번 새로 걸어주는 핸들러가 부른다.
window.onDocSpecFilesDropped = function (docPath, paths) {
  addDocSpecFiles(docPath, paths);
};

function wireDropZones() {
  document.querySelectorAll('[data-browse]').forEach((btn) => {
    btn.addEventListener('click', () => browse(btn.dataset.browse));
  });
  document.querySelectorAll('.drop-zone').forEach((zone) => {
    const kind = zone.dataset.kind;
    zone.addEventListener('click', () => browse(kind));
    if (kind === 'output') return;   // 폴더 선택 전용 - 파일 드롭 대상 아님
    zone.addEventListener('dragover', (e) => e.preventDefault());
    zone.addEventListener('dragenter', (e) => { e.preventDefault(); zone.classList.add('drag-over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
    zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('drag-over'); });
  });
}

// Win+Shift+S로 캡처한 화면을 Ctrl+V로 사양표 칸에 바로 붙여넣는다(옛
// PySide6 SpecInputWidget의 paste_clipboard_image와 같은 기능) - Chromium
// 계열(WebView2)이라 clipboardData.items로 이미지 파일을 그대로 받을 수
// 있다. 캡처 이미지를 로컬 파일로 저장해야 나중에 OCR 서브프로세스가 읽을
// 수 있어서, base64로 인코딩해 파이썬 쪽(save_clipboard_image)에 저장을
// 맡기고 돌아온 경로를 그대로 사양표 이미지 목록에 추가한다.
//
// 사양표가 이제 도면마다 따로라서 "어느 도면에 붙일지"를 정해야 한다 -
// 방금 클릭해서 포커스가 가 있는 도면별 칸이 있으면 그 도면으로, 없으면
// (도면이 하나뿐이면 그 도면으로, 여러 개면 어디에 붙일지 애매하므로) 먼저
// 칸을 눌러서 대상을 정해달라고 알려준다.
function targetDocForPaste() {
  const focused = document.activeElement && document.activeElement.closest('.dz-doc-spec');
  if (focused) return focused.dataset.docPath;
  if (state.doc.length === 1) return state.doc[0];
  return null;
}
function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}

function wireSpecPaste() {
  document.addEventListener('paste', async (e) => {
    if (currentPage() !== 'generate') return;
    const items = (e.clipboardData && e.clipboardData.items) || [];
    for (const item of items) {
      if (item.kind === 'file' && item.type.startsWith('image/')) {
        e.preventDefault();
        const docPath = targetDocForPaste();
        if (!docPath) { await showAlert('먼저 사양표를 넣을 도면의 칸을 클릭한 뒤 붙여넣으세요.', { kind: 'warn' }); return; }
        const base64 = await blobToBase64(item.getAsFile());
        const savedPath = await window.pywebview.api.save_clipboard_image(base64);
        if (savedPath) addDocSpecFiles(docPath, [savedPath]);
        return;
      }
    }
  });
}

// ------------------------------------------------------------ 실행 로그(스테퍼)
//
// 3안(사이드바 분리) 중에서도 "완전 몰입형" 쪽 - 생성 페이지엔 진행 흔적을
// 전혀 안 남기고(사이드바 점 하나만), 실행 로그 페이지는 4단계 스테퍼로
// 지금 어디까지 왔는지 크게 보여준다. 텍스트 로그는 접어두고 필요할 때만 편다.

// "결과 저장"(csv 쓰기)이 원래 4단계 중 하나였는데 실제로는 순식간에
// 끝나서 그 칸만 스테퍼가 확 건너뛰듯 보였다(실제로 지적받음) - 대신
// "IGES 분석"을 실제로 시간이 걸리는 두 내부 루프(판넬 메쉬화 / 용접점
// 분석, extraction/iges_parser.py가 각자 카운트를 넘겨준다)로 나눠 4단계를
// 채웠다. csv/사양표 OCR/리포트 저장은 다 마지막 "조건표 생성" 한 칸으로
// 묶는다 - 어차피 순서대로 빠르게 지나가는 마무리 작업들이라 따로 칸을
// 줄 만큼 오래 걸리지 않는다.
const STEP_LABELS = ['판넬 모양 분석', '용접점 분석', '판넬 캡처', '조건표 생성'];
const STAGE_TO_STEP = {
  extract: 0, extract_mesh: 0, extract_weld: 1,
  capture: 2, csv: 3, spec_ocr: 3, report: 3,
};
// 비전문가도 알아먹게(실제로 요청받음) "IGES"/"메쉬화"/"OCR" 같은 개발
// 용어는 뺐다 - 용접점/판넬/사양표/용접조건표처럼 담당자가 이미 아는
// 업무 용어는 그대로 뒀다(요청받은 범위 - 프로그래밍 용어만).
const STAGE_LABEL = {
  extract: '도면 파일 분석 중',
  extract_mesh: '판넬 모양 분석 중',
  extract_weld: '용접점 분석 중',
  spec_ocr: '사양표 이미지 인식 중',
  capture: '판넬 이미지 자동 캡처 중',
  csv: '결과 저장 중',
  report: '용접조건표 만드는 중',
};
// 퍼센트도 스테퍼와 같은 4단계로 딱 나눈다(25%씩). extract(초기 스캔 -
// 카운트가 없어 항상 0%)와 extract_mesh는 같은 1구간을 쓴다 - 스캔이
// 끝나고 메쉬화가 시작되면 그 안에서 실제로 올라간다.
// csv/spec_ocr/report는 같은 스테퍼 칸(4번째, "조건표 생성")을 공유하지만
// 구간을 통째로 겹쳐 쓰면 안 된다 - spec_ocr처럼 먼저 끝나는(done==total)
// 가벼운 단계가 그 자체로 100%를 찍어버리고, 그 뒤 진짜 무거운 report
// 생성(용접점 하나씩 기록)이 시작돼도 "퍼센트는 항상 앞으로만 간다" 가드에
// 막혀 화면 숫자가 100%에 멈춘 채 라벨 텍스트(예: 138/420)만 계속 올라가는
// 것처럼 보이는 문제가 실제로 있었다. 세 단계가 구간을 나눠 쓰게 해서 어느
// 하나도 혼자 전체 천장(100%)을 먼저 차지하지 못하게 한다. report가 실제
// 작업량이 가장 크므로(용접점 전수 순회) 가장 넓은 구간을 준다.
const STAGE_RANGES = {
  extract: [0, 25], extract_mesh: [0, 25], extract_weld: [25, 50],
  capture: [50, 75], csv: [75, 78], spec_ocr: [78, 85], report: [85, 100],
};
function stagePercent(stage, done, total) {
  const range = STAGE_RANGES[stage] || [0, 100];
  const frac = total ? done / total : 0;
  return range[0] + (range[1] - range[0]) * frac;
}
const STAGE_DONE_LABEL = {
  extract: '판넬 분석 완료',
  extract_mesh: '판넬 분석 완료',
  extract_weld: '용접점 분석 완료',
  capture: '판넬 이미지 자동 캡처 완료',
  spec_ocr: '사양표 이미지 인식 완료',
  csv: '결과 저장 완료',
  report: '용접조건표 생성 완료',
};
const OK_MARKERS = ['완료', '준비됨', '판넬 이미지 자동 캡처:', '매칭 결과:', '저장:'];

let currentStage = null;
let stepIndex = -1;
let stageStartTime = 0;   // 지금 스테퍼 칸이 시작된 시각(performance.now()) - 완료 로그에 걸린 시간을 붙이는 데 쓴다
let docPrefix = '';
let lastReportPath = null;
let lastResultFolder = null;
let lastPreviewStlPath = null;
let lastPreviewDocLabel = '';

function renderLogLine(view, text) {
  const div = document.createElement('div');
  div.className = 'line';
  if (text.includes('[오류]')) div.className += ' err';
  else if (OK_MARKERS.some((m) => text.includes(m))) div.className += ' ok';
  div.textContent = text;
  view.appendChild(div);
  return div;
}

function appendLog(text) {
  const view = $('log-view');
  renderLogLine(view, text);
  view.scrollTop = view.scrollHeight;
}

// 도면마다 로그를 따로 쌓아둔다(실제로 요청받음 - 여러 도면이 섞여서 한
// 로그창에 나오면 헷갈림). docStates[docId].logLines에 전부 캐시해두고
// (포커스가 바뀌어도 안 없어짐), 지금 포커스한 도면 것만 화면에 실시간으로
// 얹는다. 다른 도면으로 넘어가면 renderDocLog가 그 도면 캐시를 통째로
// 다시 그린다.
function logForDoc(docId, text) {
  const d = docStates[docId];
  if (d) (d.logLines || (d.logLines = [])).push(text);
  if (docId != null && docId === focusedDocId) appendLog(text);
}

function renderDocLog(docId) {
  const view = $('log-view');
  const lines = (docStates[docId] && docStates[docId].logLines) || [];
  // 도면을 바꿀 때마다(focusDoc) 이 함수가 통째로 다시 그리는데, 캡처
  // 단계는 판넬마다 로그 한 줄씩 남겨서 도면 하나에 수백~수천 줄이 금방
  // 쌓인다. 예전엔 그 줄 수만큼 매번 라이브 DOM에 appendChild를 반복해서
  // (한 번씩 레이아웃을 건드릴 수 있는 호출) 도면을 여러 번 옮길수록,
  // 그리고 로그가 쌓일수록 전환이 점점 버벅이다 못해 멈춘 것처럼 보였다
  // (실제로 지적받음 - "이미 본 도면끼리 오가도 멈춤"). 화면 밖
  // DocumentFragment에 다 쌓은 뒤 한 번에만 붙이면 라이브 DOM 갱신이 딱
  // 한 번으로 끝난다.
  const frag = document.createDocumentFragment();
  for (const text of lines) renderLogLine(frag, text);
  view.innerHTML = '';
  view.appendChild(frag);
  view.scrollTop = view.scrollHeight;
}

let lastPercent = 0;
function setPercent(percent) {
  const clamped = Math.max(0, Math.min(100, percent));
  lastPercent = clamped;
  $('log-percent').innerHTML = `${Math.round(clamped)}<span>%</span>`;
  $('log-progress-fill').style.width = `${clamped}%`;
}

function appendStageDoneLog(stage) {
  const elapsed = ((performance.now() - stageStartTime) / 1000).toFixed(1);
  const label = STAGE_DONE_LABEL[stage] || `${STAGE_LABEL[stage] || stage} 완료`;
  logForDoc(focusedDocId, `${label} (${elapsed}초)`);
}

function renderStepper(activeIndex, errored) {
  for (let i = 0; i < STEP_LABELS.length; i++) {
    const stepEl = document.querySelector(`.step[data-step="${i}"]`);
    const circle = stepEl.querySelector('.step-circle');
    stepEl.classList.remove('done', 'active', 'err');
    if (i < activeIndex) {
      stepEl.classList.add('done');
      circle.textContent = '✓';
    } else if (i === activeIndex) {
      stepEl.classList.add(errored ? 'err' : 'active');
      circle.textContent = errored ? '!' : String(i + 1);
    } else {
      circle.textContent = String(i + 1);
    }
  }
  for (let i = 0; i < STEP_LABELS.length - 1; i++) {
    document.querySelector(`.step-connector[data-conn="${i}"]`).classList.toggle('done', i < activeIndex);
  }
}

// ------------------------------------------------------------ 도면별 진행 리스트
// 여러 도면을 동시에 처리할 수 있게 됐다(gui/worker.py의 스케줄러 - 메모리
// 여유를 보며 몇 개씩 같이 돌린다). 근데 스테퍼/퍼센트/3D 미리보기는 화면에
// 하나뿐이라 여러 도면 걸 한꺼번에 못 보여준다 - 그래서 "포커스한 도면"
// 하나만 기존 스테퍼/퍼센트/로그/3D 미리보기를 그대로 쓰고, 나머지 도면은
// 이 목록에서 대기/처리중/완료/오류/재시도 상태만 보여준다. 포커스한
// 도면이 끝나면 자동으로 다른 처리중인 도면으로 넘어간다.
const DOC_STATUS_LABEL = {
  pending: '대기', running: '처리중', done: '완료', error: '오류', requeued: '재시도 대기',
};
let docStates = {};       // doc_id(number) -> {label, status, stage, index, total}
let focusedDocId = null;

// 도면 여러 개가 동시에 돌면 onProgress가 초당 수십 번씩 온다(_run_in_subprocess의
// 100ms 폴링 * 도면 개수) - 그때마다 renderDocList()가 목록 전체를 다시
// 그리면(innerHTML 초기화 + 행마다 DOM 새로 생성) 그 DOM 작업이 화면
// 스크롤 같은 다른 렌더링 작업이랑 프레임을 다퉈서 버벅였다(실제로
// 지적받음 - "위로 스크롤하면 렉"). 한 프레임에 여러 번 불려도 실제로는
// 딱 한 번만 그리게 rAF로 묶는다 - 목록 내용은 초당 60번보다 자주 안
// 바뀌어도 체감상 전혀 문제없다.
let _docListRenderPending = false;
function scheduleRenderDocList() {
  if (_docListRenderPending) return;
  _docListRenderPending = true;
  requestAnimationFrame(() => { _docListRenderPending = false; renderDocList(); });
}

function renderDocList() {
  const wrap = $('doc-progress-list');
  if (!wrap) return;
  const ids = Object.keys(docStates).map(Number).sort((a, b) => a - b);
  if (ids.length <= 1) { wrap.hidden = true; wrap.innerHTML = ''; return; }
  wrap.hidden = false;
  wrap.innerHTML = '';
  for (const id of ids) {
    const d = docStates[id];
    const row = document.createElement('div');
    row.className = `doc-row doc-row-${d.status}${id === focusedDocId ? ' doc-row-focused' : ''}`;
    const name = document.createElement('span');
    name.className = 'doc-row-name';
    name.textContent = d.label;
    name.title = d.label;
    row.appendChild(name);
    if (d.status === 'running' && d.stage) {
      const sub = document.createElement('span');
      sub.className = 'doc-row-sub';
      sub.textContent = STAGE_LABEL[d.stage] || d.stage;
      row.appendChild(sub);
    }
    const statusEl = document.createElement('span');
    statusEl.className = 'doc-row-status';
    statusEl.textContent = DOC_STATUS_LABEL[d.status] || d.status;
    row.appendChild(statusEl);
    // 오류 난 도면도 클릭해서 볼 수 있어야 무슨 오류였는지 로그로 확인
    // 가능하다(실제로 지적받음 - 오류 떴는데 눌리지도 않고 원인도 못 봄).
    if ((d.status === 'running' || d.status === 'done' || d.status === 'error') && id !== focusedDocId) {
      row.classList.add('doc-row-clickable');
      row.addEventListener('click', () => focusDoc(id));
    }
    wrap.appendChild(row);
  }
}

// 포커스한 도면이 바뀔 때(다음 도면으로 자동 이동하거나, 사용자가 목록에서
// 다른 처리중인 도면을 클릭했을 때) 기존 단일 레인 UI(스테퍼/퍼센트/
// 3D 미리보기)를 그 도면 기준으로 다시 맞춘다.
function focusDoc(docId) {
  const d = docStates[docId];
  if (!d) return;
  // 이미 보고 있던 그 도면을 다시 클릭/재호출한 경우 - 실제로 다른 도면으로
  // 옮겨간 게 아니므로 3D 뷰어를 리셋하면 안 된다. 여기서 안 걸러내면
  // 아래 스플래시 재표시 + 요청 순번 무효화가 그 도면 자신의 방금 끝난
  // (또는 끝나가는) 미리보기 요청까지 낡은 걸로 만들어버려서, 모델이
  // 잠깐 보였다가 바로 스플래시로 되돌아가는 문제가 있었다(실제로 지적받음).
  const isSameDoc = docId === focusedDocId;
  // (예전엔 여기서 매번 appendStageDoneLog(currentStage)를 무조건 불러서,
  // 그 단계가 실제로 안 끝났는데도 도면을 떠날 때마다 "OO 완료" 로그가
  // 하나씩 더 찍혔다 - 도면을 여러 번 오가면 같은 완료 로그가 계속
  // 쌓이는 원인이었다(실제로 지적받음). 단계가 진짜로 끝났을 때 남기는
  // 로그는 advanceStage() 안에 이미 있으므로 - 여기서 다시 부를 필요가
  // 없어 지웠다.)

  focusedDocId = docId;
  renderDocLog(docId);
  const total = Object.keys(docStates).length;
  docPrefix = total > 1 ? `[${d.index}/${total}] ${d.label} - ` : `${d.label} - `;
  currentStage = null;
  stepIndex = -1;
  stageStartTime = performance.now();

  // 완료된 도면을 목록에서 다시 클릭한 경우 - 진행 중인 것처럼 "시작하는
  // 중..."으로 되돌리지 않고, 그 도면의 완료 상태(스테퍼 꽉 참, 100%,
  // 그 도면의 용접조건표를 열 수 있게 버튼)를 그대로 보여준다.
  if (d.status === 'done') {
    renderStepper(STEP_LABELS.length);
    setPercent(100);
    $('log-doc-label').textContent = `${docPrefix}완료${d.elapsed ? ` (소요 시간 ${d.elapsed.toFixed(1)}초)` : ''}`;
    lastReportPath = d.reportPath || null;
    lastResultFolder = d.resultFolder || null;
    $('open-report-btn').disabled = !lastReportPath;
    $('open-folder-btn').disabled = !lastResultFolder;
  } else if (d.status === 'error') {
    // 오류 난 지점(마지막으로 있던 단계)을 빨간 느낌표로 표시하고, 상세
    // 로그에 실제 오류 메시지가 남아있다(logDocResult가 이미 캐시해둠).
    renderStepper(STAGE_TO_STEP[d.stage] ?? 0, true);
    setPercent(0);
    $('log-doc-label').textContent = `${docPrefix}오류`;
    lastReportPath = null;
    lastResultFolder = null;
    $('open-report-btn').disabled = true;
    $('open-folder-btn').disabled = true;
  } else {
    renderStepper(-1);
    $('log-doc-label').textContent = `${docPrefix}시작하는 중...`;
    if (d.stage) {
      advanceStage(d.stage);   // 이미 진행 중이던 도면으로 옮겨왔으면 그 단계로 바로 맞춘다
      // 그 단계로 맞추기만 하고 게이지는 0%로 리셋해뒀었다 - 실제 진행률은
      // 다음 onProgress 이벤트가 와야 채워져서, 전환 직후엔 한동안 텅 빈
      // 채로 있다가 뒤늦게 차오르는 것처럼 보였다(실제로 지적받음). onProgress가
      // 포커스 여부와 무관하게 기억해둔 그 도면의 최고 퍼센트(lastPercent)로
      // 전환 즉시 채운다.
      setPercent(d.lastPercent || 0);
    } else {
      setPercent(0);   // 아직 진행 이벤트가 한 번도 안 온 도면(순수 대기 상태)
    }
    // 완료된 다른 도면을 보다가 아직 안 끝난(처리중/대기) 이 도면으로
    // 넘어온 경우 - 여기서 안 지워주면 이전 도면 값이 그대로 남아 아직
    // 결과가 없는 도면인데도 용접조건표/결과 폴더 버튼이 눌리는 상태로
    // 있었다(실제로 지적받음).
    lastReportPath = null;
    lastResultFolder = null;
    $('open-report-btn').disabled = true;
    $('open-folder-btn').disabled = true;
  }

  if (!isSameDoc) {
    // 도면을 바꾸는 순간 무조건 이전 요청을 무효화한다 - 새 도면이 아직
    // previewStl이 없어서 아래 showInlinePreview를 새로 안 부르는 경우에도,
    // 이전 도면 걸 불러오던 요청이 나중에 끝나면 그 사이 여기서 다시 보여준
    // 스플래시/회전 로고 위에 엉뚱한 이전 형상을 얹어버리는 문제가 있었다
    // (실제로 지적받음 - "도면 전환하니까 회전하는 3D가 없어짐"). 여기서
    // 먼저 순번을 올려두면 showInlinePreview를 새로 부르든 안 부르든 이전
    // 요청은 항상 스스로 낡은 걸 알아채고 버린다. 반대로 같은 도면을 다시
    // 클릭했을 땐(isSameDoc) 이 블록 자체를 건너뛴다 - 안 그러면 그 도면
    // 자신의 방금 끝난 미리보기 요청까지 낡은 걸로 만들어 모델이 보이자마자
    // 스플래시로 되돌아갔다(바로 위 주석 참고).
    _previewRequestSeq++;
    stopViewerLoop();   // 이전 도면 3D 형상이 남아있으면 이번 도면 것으로 착각하기 쉽다
    showViewerSplash();   // 새 형상이 준비될 때까지 빈 칸 대신 앱 아이콘을 보여준다(clearViewerMesh도 여기서 됨)
    if (d.previewStl) {   // 이미 3D 형상이 준비돼 있었으면(백그라운드였거나 완료된 도면이거나) 바로 보여준다
      lastPreviewStlPath = d.previewStl;
      lastPreviewDocLabel = d.label;
      showInlinePreview(d.previewStl);
    }
  }
  renderDocList();
}

// 아래는 Python(gui/app.py)이 evaluate_js로 직접 호출한다.
window.onDocsRegistered = function (labels) {
  // 실행이 시작되자마자(도면 하나도 아직 안 돌기 전) 전체 도면을 "대기"
  // 상태로 목록에 미리 채운다.
  docStates = {};
  labels.forEach((label, id) => { docStates[id] = { label, status: 'pending', stage: null, index: id + 1 }; });
  focusedDocId = null;
  renderDocList();
};

window.onDocStarted = function (docId, label, index, total) {
  // 재시도(메모리 부족으로 kill됐다 다시 도는 경우)로 다시 불릴 수 있어서
  // - 이전 시도의 로그/3D 캐시(logLines/previewStl)는 남겨둔 채 상태만 갱신한다.
  docStates[docId] = { ...(docStates[docId] || {}), label, status: 'running', stage: null, index, total };
  if (total > 1) logForDoc(docId, `\n=== [${index}/${total}] ${label} ===`);
  if (focusedDocId === null) focusDoc(docId);
  else renderDocList();
};

window.onDocFinished = function (docId, result) {
  const d = docStates[docId];
  if (d) {
    d.status = (result.ok && !result.cancelled) ? 'done' : 'error';
    // 완료된 도면을 목록에서 다시 클릭했을 때 그 도면의 용접조건표를 열 수
    // 있게, 파일 경로를 도면별로 따로 기억해둔다(전역 lastReportPath는
    // 마지막으로 끝난 도면 걸로 계속 덮어써지므로 이거로는 부족하다).
    if (result.report_path) {
      d.reportPath = result.report_path;
      d.resultFolder = result.report_path.substring(
        0, Math.max(result.report_path.lastIndexOf('\\'), result.report_path.lastIndexOf('/')));
    }
    d.elapsed = result.elapsed;
  }
  logDocResult(docId, result);

  if (docId === focusedDocId) {
    // 지금 보고 있던 도면이 끝났으면 버튼도 바로 이 도면 걸로 맞춘다 -
    // 다른 도면으로 넘어가면(자동이든 클릭이든) focusDoc이 그때 또 맞춘다.
    lastReportPath = d ? (d.reportPath || null) : null;
    lastResultFolder = d ? (d.resultFolder || null) : null;
    $('open-report-btn').disabled = !lastReportPath;
    $('open-folder-btn').disabled = !lastResultFolder;
    focusedDocId = null;
    const nextRunning = Object.keys(docStates).map(Number).find((id) => docStates[id].status === 'running');
    if (nextRunning !== undefined) focusDoc(nextRunning);
  }
  renderDocList();
};

window.onDocRequeued = function (docId) {
  const d = docStates[docId];
  if (d) { d.status = 'requeued'; d.stage = null; }
  logForDoc(docId, '메모리 부족으로 대기 후 다시 시도합니다.');
  if (docId === focusedDocId) {
    focusedDocId = null;
    const nextRunning = Object.keys(docStates).map(Number).find((id) => docStates[id].status === 'running');
    if (nextRunning !== undefined) focusDoc(nextRunning);
  }
  renderDocList();
};

// 스테퍼는 이 함수를 거칠 때만 넘어간다 - onStageChanged뿐 아니라
// onProgress에서도 불러야 한다. 판넬 캡처는 webview_worker.py가 별도
// stage_changed 콜백 없이 progress(스테이지='capture', ...)만 계속
// 보내는데, onProgress에서 이걸 안 부르면 캡처가 실제로 도는 동안에도
// 스테퍼가 계속 "IGES 분석"에 멈춰 있는다(실제로 겪음).
function advanceStage(stage) {
  if (stage === currentStage) return true;
  const newIndex = STAGE_TO_STEP[stage] ?? stepIndex;
  // 이미 지나간 단계보다 앞선(작은) 인덱스로 되돌아가는 이벤트는 무시한다 -
  // 3D 미리보기는 캡처/조건표 생성과 동시에 별도 스레드에서 돌다가 실패하면
  // 뒤늦게 'extract' 스테이지로 로그를 보내는데(iges_extraction.py의
  // _export_preview 예외 처리 참고), 그때 이미 다음 단계로 넘어가 있으면
  // 퍼센트/스테퍼가 순간 앞 단계로 되돌아갔다가 다시 차는 것처럼 보였다
  // (실제로 지적받음). 단계는 항상 앞으로만 간다고 가정한다.
  if (newIndex < stepIndex) return false;
  // 단계가 실제로 넘어갔을 때만(같은 3단계 안에서 csv<->spec_ocr 왔다갔다
  // 하는 경우 제외) 방금 끝난 단계를 로그에 걸린 시간과 함께 하이라이트로
  // 남긴다. 타이머도 이때만 리셋한다 - 같은 스테퍼 칸 안의 내부 서브단계
  // (extract -> extract_mesh 등)끼리 넘어갈 때 리셋하면 그 칸 전체가 아니라
  // 마지막 서브단계 몫만 재게 된다.
  if (currentStage && newIndex > stepIndex) {
    appendStageDoneLog(currentStage);
    stageStartTime = performance.now();
  }
  currentStage = stage;
  stepIndex = newIndex;
  renderStepper(stepIndex);
  return true;
}

window.onStageChanged = function (docId, stage) {
  if (docStates[docId]) docStates[docId].stage = stage;
  if (docId !== focusedDocId) { scheduleRenderDocList(); return; }
  if (advanceStage(stage)) {
    $('log-doc-label').textContent = docPrefix + (STAGE_LABEL[stage] || stage);
  }
  scheduleRenderDocList();
};

window.onProgress = function (docId, stage, done, total, detail) {
  // preview_ready는 포커스 여부와 무관하게 항상 캐시해둔다 - 안 그러면
  // 백그라운드로 돌던 도면의 3D 형상이 준비된 뒤에 그 도면으로 포커스를
  // 옮겨도(focusDoc) 이벤트가 한 번만 오기 때문에 다시는 못 보여준다.
  if (stage === 'preview_ready') {
    if (docStates[docId]) docStates[docId].previewStl = detail;
    logForDoc(docId, '3D 미리보기 준비됨 - 지금 바로 보여줍니다');
    if (docId !== focusedDocId) {
      // 지금 안 보고 있는(백그라운드) 도면이어도 STL을 미리 받아 파싱해
      // 캐시에 넣어둔다 - 안 그러면 나중에 그 도면으로 넘어갔을 때 그제서야
      // 처음부터 불러오기 시작해서 "안 보고 있으면 판넬 로딩이 안 된 것처럼"
      // 보였다(실제로 지적받음). 화면은 전혀 안 건드리는 함수라 백그라운드에서
      // 불러도 안전하다 - 실패해도 조용히 무시(포커스했을 때 다시 시도됨).
      fetchAndParseStl(detail).catch(() => {});
      return;
    }
    lastPreviewStlPath = detail;
    lastPreviewDocLabel = docPrefix.replace(/ - $/, '');
    showInlinePreview(detail);
    return;
  }

  const stagePct = stagePercent(stage, done, total);
  if (docStates[docId]) {
    docStates[docId].stage = stage;
    // 포커스 여부와 무관하게 그 도면이 지금까지 도달한 최고 퍼센트를 계속
    // 기억해둔다 - focusDoc이 그 도면으로 돌아왔을 때 곧바로 이 값으로
    // 게이지를 채우기 위함(아래 focusDoc 쪽 주석 참고). 아래 화면 표시용
    // lastPercent와 같은 이유로 최댓값만 남긴다 - 안내성 메시지(total 없음)
    // 때문에 기억해둔 값이 순간 낮아지면 안 된다.
    docStates[docId].lastPercent = Math.max(docStates[docId].lastPercent || 0, stagePct);
  }
  const label = STAGE_LABEL[stage] || stage;
  if (detail) logForDoc(docId, `[${label}] ${detail}`);   // 포커스 여부와 무관하게 그 도면 로그엔 항상 남는다

  if (docId !== focusedDocId) { scheduleRenderDocList(); return; }
  if (advanceStage(stage)) {
    const percent = stagePct;
    // total 없이 오는 안내성 로그(완료/전환 메시지 등)는 실제 세부 진행이
    // 없어서 계산값이 그 단계 시작점(range[0])으로 나온다 - 이미 올라간
    // 퍼센트가 그런 메시지 때문에 순간 되돌아갔다 다시 차는 문제가 있었다
    // (실제로 지적받음). 그렇다고 total 있는 신호는 무조건 통과시키면 안
    // 된다 - csv/spec_ocr/report가 같은 구간(75~100%)을 공유해서, 예를 들어
    // spec_ocr이 먼저 100%까지 올린 뒤 report의 실제 진행률(그 구간 안에서는
    // 더 낮은 값)이 그대로 들어와 퍼센트가 되돌아갔다 다시 차는 문제가 있었다
    // (실제로 지적받음 - "분기점 넘어갈 때 100%까지 갔다가 돌아옴"). 그래서
    // total 유무와 무관하게 이미 보여준 값보다 낮으면 절대 반영하지 않는다 -
    // 퍼센트는 항상 앞으로만 간다.
    if (percent >= lastPercent) setPercent(percent);
    $('log-doc-label').textContent = total
      ? `${docPrefix}${label} (${done}/${total})`
      : `${docPrefix}${label}`;
  }
  scheduleRenderDocList();
};

// onDocFinished(도면 하나씩 끝날 때마다 실시간으로 불림)가 결과 로그를
// 이미 찍으므로, onFinished는 결과를 다시 찍지 않고 마무리(버튼 상태 등)만
// 한다. 로그가 이제 도면별로 분리돼 있어서(logForDoc) 파일명 접두어는
// 더 안 붙인다 - 지금 보고 있는 로그 자체가 이미 그 도면 것이다.
function logDocResult(docId, r) {
  if (r.cancelled) { logForDoc(docId, '사용자가 취소했습니다.'); return; }
  if (!r.ok) { logForDoc(docId, `[오류] ${r.error}`); return; }
  logForDoc(docId, '');
  logForDoc(docId, `완료 (소요 시간 ${r.elapsed.toFixed(1)}초)`);
  logForDoc(docId, `용접점 ${r.welds}개 / 판넬조합 매칭 ${r.hits}건`);
  if (r.captured_image_dir) logForDoc(docId, `판넬 이미지 자동 캡처: ${r.captured_image_dir}`);
  logForDoc(docId, `매칭 결과: ${r.final_csv}`);
  logForDoc(docId, `저장: ${r.report_path}`);
}

window.onFinished = function (results) {
  // 마지막 도면의 마지막 단계(조건표 생성)는 다음 단계로 안 넘어가고
  // 그냥 끝나서 advanceStage가 걸린 시간을 못 남긴다 - 여기서 대신 남긴다.
  if (currentStage) {
    appendStageDoneLog(currentStage);
    currentStage = null;
  }

  state.running = false;
  setRunning(false);
  docPrefix = '';
  focusedDocId = null;

  // 취소돼서 시작도 못 하거나 끝을 못 본 도면들은 목록에 정리해서 남긴다.
  for (const id of Object.keys(docStates).map(Number)) {
    if (docStates[id].status === 'pending' || docStates[id].status === 'running' || docStates[id].status === 'requeued') {
      docStates[id].status = 'error';
    }
  }
  renderDocList();

  if (!results.length) {
    $('log-doc-label').textContent = '취소됨';
    return;
  }

  const okCount = results.filter((r) => r.ok && !r.cancelled).length;
  setPercent(100);
  renderStepper(STEP_LABELS.length, okCount < results.length);
  $('log-doc-label').textContent = okCount === results.length ? '완료' : `완료 (${okCount}/${results.length}건)`;
  $('open-report-btn').disabled = !lastReportPath;
  $('open-folder-btn').disabled = !lastResultFolder;
};

function wireLogToggle() {
  $('log-toggle-btn').addEventListener('click', () => {
    const detail = $('log-detail');
    detail.hidden = !detail.hidden;
    $('log-toggle-arrow').textContent = detail.hidden ? '▾' : '▴';
    $('log-toggle-label').textContent = detail.hidden ? '상세 로그 보기' : '상세 로그 접기';
  });
}

// ------------------------------------------------------------ 실행/취소/초기화

function setRunning(running) {
  state.running = running;
  $('run-btn').disabled = running;
  $('cancel-btn').disabled = !running;
  $('log-live-dot').hidden = !running;
  // 0.6은 실제로 봤을 때 잠긴 게 잘 안 티가 난다는 지적이 있어서(UI 리뷰) 더 확실히 죽게 낮췄다.
  document.querySelectorAll('.drop-zone, [data-browse]').forEach((el) => { el.style.pointerEvents = running ? 'none' : ''; el.style.opacity = running ? '0.4' : ''; });
}

async function startRun() {
  if (!state.doc.length) { await showAlert('IGES 파일을 하나 이상 지정하세요.', { kind: 'warn' }); return; }

  // 결과 파일이 이미 열려 있으면 여기서 바로 막는다 - 예전엔 이 확인이
  // 없어서 추출+판넬 캡처를 몇 분씩 다 끝내고 나서야 실패했다(실제로
  // 지적받음). 진행 화면을 띄우지도 않고 경고창만 보여준다.
  const lockedFiles = await window.pywebview.api.check_locked_outputs(state.doc, state.outputDir || null);
  if (lockedFiles && lockedFiles.length) {
    await showAlert(lockedFiles.join('\n'), {
      title: '결과 파일이 열려 있어 실행할 수 없습니다',
      kind: 'error',
    });
    return;
  }

  recordRecentLocally('doc', state.doc);
  document.querySelector('.nav-btn[data-page="log"]').click();

  $('log-view').innerHTML = '';
  setPercent(0);
  stepIndex = -1;
  renderStepper(-1);
  docStates = {};
  focusedDocId = null;
  renderDocList();
  _viewerGeomCache.clear();   // 새 실행 - 같은 경로라도 파일이 새로 덮어써지니 캐시 버림
  $('log-doc-label').textContent = '시작하는 중...';
  setRunning(true);
  lastReportPath = null;
  lastResultFolder = null;
  $('open-report-btn').disabled = true;
  $('open-folder-btn').disabled = true;

  // 도면마다 매칭해둔 사양표를 도면 경로 기준으로 묶어서 보낸다(gui/app.py의
  // start_run이 이 모양으로 받아서 worker.py에 도면별로 그대로 넘긴다).
  const specByDoc = {};
  for (const [docPath, entry] of Object.entries(state.docSpecs)) {
    if (entry.spec.length) specByDoc[docPath] = { spec: entry.spec };
    else if (entry.specImages.length) specByDoc[docPath] = { spec_images: entry.specImages };
  }

  await window.pywebview.api.start_run({
    doc_paths: state.doc,
    condition_db_paths: state.condition,
    spec_by_doc: specByDoc,
    output_dir: state.outputDir || null,
  });
}

function resetAll() {
  state.doc = []; state.condition = []; state.docSpecs = {}; state.outputDir = '';
  renderDropZone('doc'); renderDropZone('condition'); renderDropZone('output');
  $('log-view').innerHTML = '';
  setPercent(0);
  stepIndex = -1;
  renderStepper(-1);
  docStates = {};
  focusedDocId = null;
  renderDocList();
  _viewerGeomCache.clear();
  $('log-doc-label').textContent = '아직 실행한 작업이 없습니다';
  lastReportPath = null; lastResultFolder = null;
  lastPreviewStlPath = null; lastPreviewDocLabel = '';
  hidePreview();
  $('open-report-btn').disabled = true;
  $('open-folder-btn').disabled = true;
}

function wireBottomRow() {
  $('run-btn').addEventListener('click', startRun);
  $('cancel-btn').addEventListener('click', () => window.pywebview.api.cancel_run());
  $('reset-btn').addEventListener('click', resetAll);
  $('open-report-btn').addEventListener('click', () => lastReportPath && window.pywebview.api.open_path(lastReportPath));
  $('open-folder-btn').addEventListener('click', () => lastResultFolder && window.pywebview.api.open_path(lastResultFolder));
}

// ------------------------------------------------------------ Tesseract OCR 설치
//
// gui/tesseract_installer.py 그대로 재사용(webview_app.py의 Api가 얇게 감싼다).
// 이미 설치돼 있으면 checkTesseract()가 카드를 그냥 숨긴다 - 사양표를 항상
// 엑셀로만 넣는 담당자는 평소엔 볼 일이 없다.

let tesseractState = 'checking';   // 'checking' | 'missing' | 'installing' | 'launched' | 'error'

async function checkTesseract() {
  tesseractState = 'checking';
  $('tesseract-setup').hidden = false;
  $('tesseract-status-dot').className = 'status-dot checking';
  $('tesseract-status-text').textContent = 'Tesseract OCR 상태 확인 중...';
  $('tesseract-install-btn').hidden = true;

  const status = await window.pywebview.api.check_tesseract();
  if (status.installed) {
    tesseractState = 'installed';
    $('tesseract-status-dot').className = 'status-dot connected';
    $('tesseract-status-text').textContent = `Tesseract OCR 설치됨 (${status.version})`;
    $('tesseract-install-btn').hidden = true;
    return;
  }
  tesseractState = 'missing';
  $('tesseract-status-dot').className = 'status-dot disconnected';
  $('tesseract-status-text').textContent =
    'Tesseract OCR이 설치되어 있지 않습니다 - 사양표 이미지 인식 정확도가 낮아질 수 있습니다.';
  $('tesseract-install-btn').hidden = false;
  $('tesseract-install-btn').textContent = '설치';
  $('tesseract-install-btn').disabled = false;
}

function onTesseractInstallClick() {
  if (tesseractState === 'launched') {
    checkTesseract();
    return;
  }
  tesseractState = 'installing';
  $('tesseract-install-btn').disabled = true;
  $('tesseract-install-btn').textContent = '확인 중...';
  $('tesseract-status-text').textContent = '최신 설치파일을 확인하는 중...';
  window.pywebview.api.install_tesseract();
}

function wireTesseract() {
  $('tesseract-install-btn').addEventListener('click', onTesseractInstallClick);
}

// Python(webview_app.py의 install_tesseract)이 evaluate_js로 직접 호출한다.
window.onTesseractProgress = function (done, total) {
  const mb = (n) => (n / (1024 * 1024)).toFixed(1);
  $('tesseract-install-btn').textContent = '다운로드 중...';
  $('tesseract-status-text').textContent = total
    ? `다운로드 중... (${mb(done)} / ${mb(total)} MB)`
    : `다운로드 중... (${mb(done)} MB)`;
};

window.onTesseractInstallResult = function (result) {
  if (result.ok) {
    tesseractState = 'launched';
    $('tesseract-status-text').textContent =
      '설치 프로그램을 실행했습니다. 설치가 끝나면 눌러서 다시 확인하세요.';
    $('tesseract-install-btn').textContent = '다시 확인';
  } else {
    tesseractState = 'error';
    $('tesseract-status-text').textContent = `설치 실패: ${result.error}`;
    $('tesseract-install-btn').textContent = '다시 시도';
  }
  $('tesseract-install-btn').disabled = false;
};

// ------------------------------------------------------------ 3D 미리보기
//
// 버튼으로 여는 팝업이 아니라 실행 로그 페이지 상단에 인라인으로 붙는다 -
// IGES 분석이 끝나는 즉시(캡처/저장 기다리지 않고) 자동으로 나타난다
// (실제로 지적받음: "실행중에 보여줘야 의미가 있다"). extraction/
// iges_extraction.py가 판넬 형상을 다시 읽지 않고(느림 - 실제 도면은
// 수백 MB라 IGES 재읽기만 몇 분 걸린다) 이미 메쉬화된 shape를 STL로
// 내보낸 걸 그대로 쓴다. three.js는 인터넷 없이도 되게 vendor/에 내려받아
// 번들했다(로컬 <script> 태그, ES 모듈 아님 - index.html 참고).

let viewer = null;   // 한 번 만든 렌더러/씬은 재사용 - 열 때마다 새로 만들면 WebGL 컨텍스트가 샌다.
let viewerRafId = null;   // requestAnimationFrame 루프 제어용(멈춘 상태면 null)

// 실행이 막 시작됐을 때(아직 형상 데이터가 없음) 3D 자리에 앱 아이콘을
// 띄운다 - 예전엔 이 구간에 아예 빈칸이었다(실제로 요청받음: CATIA 뜰
// 때처럼 로고 스플래시가 있으면 좋겠다). 예전엔 5초 뒤 "준비 중" 문구로
// 자동 전환했는데, 그러다 보니 도면이 크면(로딩이 5초보다 오래 걸리면)
// 아이콘이 걷히면서 이전 도면 형상이나 빈 배경 위에 문구만 떠 있는 게
// 어색했다(실제로 지적받음) - 이제 로딩 중엔 계속 아이콘을 띄워두고,
// 실제 형상이 준비되는 순간(showInlinePreview)에만 바로 걷는다.
function clearViewerMesh() {
  if (!viewer || !viewer.mesh) return;
  viewer.scene.remove(viewer.mesh);
  viewer.mesh.geometry.dispose();
  viewer.mesh.material.dispose();
  viewer.mesh = null;
  viewer.renderer.render(viewer.scene, viewer.camera);
}

// 로딩 중엔 평면 아이콘 대신 그 2D 이미지 자체를 얇은 카드로 만들어 세로축
// 기준으로 가로 회전시킨다(실제로 요청받음 - 동전/원반처럼 딴 모양으로
// 만들지 말고 이미지 그대로 돌리라고 함). 카메라를 돌리는 게 아니라
// 카드 자체(mesh.rotation.y)를 startViewerLoop에서 직접 돌린다 - 그래야
// 카메라는 정면 고정이고 로고만 팽이처럼 돈다.
let loadingMesh = null;
// ajin_3d.png 텍스처 로드가 끝났는지. ensureLoadingMesh는 loadingMesh 자체를
// 재사용하는데(아래 캐시 히트 분기), 텍스처를 입혀서 스플래시(평면 폴백
// 이미지)를 걷어내는 TextureLoader 콜백은 최초 생성 때 딱 한 번만 걸려있다 -
// 두 번째 도면부터는 캐시 히트라 그 콜백이 다시 안 불려서, showViewerSplash가
// 매번 다시 보여주는 스플래시가 영영 안 걷히고 회전하는 실제 배지가 그 뒤에
// 가려진 채로 남아있었다(실제로 지적받음 - "다른 도면 누르면 회전 이미지
// 안 나옴"). 이미 로드가 끝났으면 캐시 히트 시에도 바로 걷어내야 한다.
let loadingMeshTextureReady = false;
const LOADING_ASPECT = 940 / 740;   // ajin.png 실제 가로세로 비율 - 정사각형으로 뭉개지지 않게

// ajin_shape.js(빌드 시 ajin.png 알파 채널에서 미리 뽑아둔 로고 실루엣
// 윤곽선 - trace_logo.py 참고)를 그대로 압출(extrude)해서, 사각 카드가
// 아니라 로고 실제 테두리(핀휠 모양) 그대로인 입체를 만든다(실제로
// 요청받음 - "배경까지 3D로 딴 것 같다, 배경은 빼고"). 윤곽선 좌표는
// 0..1 정규화라 그대로 UV로도 재사용한다(픽셀 좌표 = 텍스처 좌표).
function shapesFromOutline(outline) {
  return outline.shapes.map((s) => {
    const shape = new THREE.Shape(s.outer.map(([x, y]) => new THREE.Vector2(x, y)));
    for (const hole of (s.holes || [])) {
      shape.holes.push(new THREE.Path(hole.map(([x, y]) => new THREE.Vector2(x, y))));
    }
    return shape;
  });
}
function ensureLoadingMesh(scene, renderer) {
  if (loadingMesh) {
    if (!loadingMesh.parent) scene.add(loadingMesh);
    return loadingMesh;
  }
  const depth = 0.16;   // 두께(실제로 요청받아 늘림 - 예전 얇은 카드보다 훨씬 두툼하게)
  // 지오메트리 자체를 실루엣(AJIN_SHAPE)보다 살짝 큰 윤곽(AJIN_SHAPE_OUTLINE)
  // 으로 압출한다 - 검은 테두리를 얹을 面을 만들어주는 용도일 뿐이고, 실제
  // 색 경계는 아래 texture(ajin_3d.png)가 만든다. 자세한 이유는 faceMat/
  // edgeMat 주석 참고.
  const geo = new THREE.ExtrudeGeometry(shapesFromOutline(AJIN_SHAPE_OUTLINE), {
    depth, bevelEnabled: true, bevelThickness: 0.03, bevelSize: 0.02, bevelSegments: 3,
  });
  // three.js 기본 UV 생성기가 이 지오메트리에선 얼토당토않은 값을 만들어서
  // (앞면 텍스처가 좁은 띠에 몰려 옆에서 보면 허옇게 뜨는 원인이었다 -
  // 실제로 콘솔로 uv 범위 찍어서 확인함) 직접 계산해서 덮어쓴다. 압출
  // 직후(scale/translate 하기 전) position.x/y가 바로 0..1 정규화 좌표라
  // 트레이싱할 때 쓴 좌표와 같다 = 텍스처 좌표 그대로 쓸 수 있다.
  const pos = geo.attributes.position;
  const uvArr = new Float32Array(pos.count * 2);
  for (let i = 0; i < pos.count; i++) {
    uvArr[i * 2] = pos.getX(i);
    uvArr[i * 2 + 1] = pos.getY(i);
  }
  geo.setAttribute('uv', new THREE.BufferAttribute(uvArr, 2));

  // three.js가 만든 기본 머티리얼 그룹(옆면/베벨 vs 캡)이 이 지오메트리에선
  // 안 깔끔하게 갈려서, 옆면 자리에 캡(텍스처) 머티리얼이 섞여 들어가
  // 텍스처 경계의 흰 여백이 옆면에 그대로 칠해지는 문제가 있었다(실제로
  // 콘솔로 옆면에서만 흰색이 뜨는 걸 확인함). 삼각형 3개 꼭짓점의 z가 다
  // 같으면 캡(평평한 면, 텍스처), 하나라도 다르면 옆면/베벨(단색)이라는
  // 확실한 기준으로 직접 다시 나눈다.
  const EPS = 1e-5;
  const wallIdx = [];
  const capIdx = [];
  for (let i = 0; i < pos.count; i += 3) {
    const z0 = pos.getZ(i), z1 = pos.getZ(i + 1), z2 = pos.getZ(i + 2);
    const isCap = Math.abs(z0 - z1) < EPS && Math.abs(z1 - z2) < EPS;
    (isCap ? capIdx : wallIdx).push(i, i + 1, i + 2);
  }
  geo.setIndex([...wallIdx, ...capIdx]);
  geo.clearGroups();
  geo.addGroup(0, wallIdx.length, 0);
  geo.addGroup(wallIdx.length, capIdx.length, 1);

  // 압출 좌표는 0..1 정사각이라 만든 직후엔 가로세로가 눌려있다 - UV는
  // 위에서 이미 복사해뒀으니 위치(position)만 실제 이미지 비율로 늘리고
  // 원점 중앙으로 옮긴다.
  geo.scale(LOADING_ASPECT, 1, 1);
  geo.translate(-LOADING_ASPECT / 2, -0.5, -depth / 2);
  geo.computeVertexNormals();

  // ExtrudeGeometry는 머티리얼 그룹이 2개뿐이다: 0=옆면(베벨 포함),
  // 1=앞/뒤 캡(둘이 하나로 묶임). 텍스처가 로드되기 전엔 투명하게 뒀다가
  // (그동안은 평면 <img> 아이콘이 대신 보인다) 로드가 끝나면 이걸로 바꾼다.
  const faceMat = new THREE.MeshBasicMaterial({ transparent: true, opacity: 0 });
  // 옆면(베벨)도 검정 - 회전하다 비스듬히 보일 때 옆면 자체가 테두리처럼
  // 보이게 한다. 조명을 받는 재질(MeshStandardMaterial)로 했더니 반사가
  // 하얗게 떠서(실제로 확인함) - 조명 영향을 아예 안 받는 MeshBasicMaterial.
  const edgeMat = new THREE.MeshBasicMaterial({ color: 0x000000 });
  loadingMesh = new THREE.Mesh(geo, [edgeMat, faceMat]);

  // 검은 윤곽선 - 별도 지오메트리를 겹치는 방식(3D scale, 2D polygon buffer
  // 오프셋 둘 다 시도함)은 전부 문제가 있었다: object 단위 스케일은 오목한
  // 구간에서 두께가 고르지 않고, 폴리곤 buffer 오프셋은 팔 사이 홈처럼
  // 좁은 배경 통로(실측 19~22px)를 메워버리거나, 폴리곤 근사라 확대하면
  // 각져 보였다(실제로 겪음: "픽셀이 깨져보임"). 그래서 지오메트리를 아예
  // 실루엣보다 약간 큰 윤곽(ajin_shape_outline.js - 위와 같은 폭 문제로
  // 11px로 제한된 오프셋)으로 압출하고, 그 "여유분"에 텍스처 쪽에서 검은
  // 테두리를 구워넣는다(trace_logo.py 옆에 만든 오프셋 스크립트 참고) -
  // distance transform으로 원본 940px 해상도 그대로 앤티앨리어싱까지 처리한
  // 래스터라 폴리곤 각짐이 안 보인다. 지오메트리가 살짝 큰 건 텍스처의 검은
  // 테두리를 실제로 얹을 面을 만들어주기 위해서일 뿐, 눈에 보이는 색 경계는
  // 전부 이 텍스처가 맡는다.
  new THREE.TextureLoader().load('ajin_3d.png', (tex) => {
    // 기본 anisotropy(=1)면 회전하면서 텍스처가 비스듬히 보일 때 밉맵이
    // 뭉개져 윤곽선이 흐릿해진다 - 하드웨어가 지원하는 최대치로 올려서
    // 정면이 아닌 각도에서도 또렷하게 유지한다.
    tex.anisotropy = renderer.capabilities.getMaxAnisotropy();
    faceMat.map = tex;
    faceMat.opacity = 1;
    faceMat.transparent = false;
    faceMat.needsUpdate = true;
    loadingMeshTextureReady = true;
    $('viewer-splash').classList.add('hide');
  });
  scene.add(loadingMesh);
  return loadingMesh;
}

function hideLoadingMesh() {
  if (loadingMesh && loadingMesh.parent) viewer.scene.remove(loadingMesh);
}

function showViewerSplash() {
  $('log-preview').hidden = false;
  $('viewer-status').hidden = false;   // 회전하는 아이콘 아래에 문구를 같이 보여준다(실제로 요청받음)
  $('viewer-status').textContent = '3D 미리보기 준비 중...';
  clearViewerMesh();
  const v = ensureViewer();
  if (!v) {
    $('viewer-status').textContent = '이 PC에서는 3D 미리보기를 사용할 수 없습니다.';
    $('viewer-splash').classList.add('hide');
    return;
  }
  ensureLoadingMesh(v.scene, v.renderer);
  // 텍스처가 이미 로드돼 있으면(두 번째 도면부터 - loadingMesh를 재사용하므로
  // TextureLoader 콜백이 다시 안 걸림) 평면 폴백을 계속 가릴 이유가 없다 -
  // 그대로 두면 이미 다 돈 회전 배지를 평면 스플래시가 계속 덮어버린다
  // (실제로 지적받음 - "다른 도면 누르면 회전 이미지 안 나옴"). 아직 로딩
  // 중일 때만(최초 1회) 텍스처 로딩 공백을 메우는 평면 폴백을 보여준다.
  if (loadingMeshTextureReady) {
    $('viewer-splash').classList.add('hide');
  } else {
    $('viewer-splash').classList.remove('hide');
  }
  v.controls.autoRotate = false;   // 카메라는 정면 고정 - 도는 건 카드 자체(startViewerLoop)
  v.camera.position.set(0, 0, 2.4);
  v.camera.near = 0.1;
  v.camera.far = 100;
  v.camera.updateProjectionMatrix();
  v.controls.target.set(0, 0, 0);
  v.controls.update();
  resizeViewer();
  startViewerLoop();
}

// CSS --viewer-bg 토큰(테마별로 다름)을 읽어 three.js Color로 쓸 수 있게 변환한다.
function viewerBgFromCss() {
  const raw = getComputedStyle(document.documentElement).getPropertyValue('--viewer-bg').trim();
  return raw || '#14171c';
}

// WebGL을 아예 못 만드는 환경(하드웨어 가속이 꺼진 PC, 일부 VM/원격 데스크톱
// 세션 등)이 실제로 있을 수 있다 - new THREE.WebGLRenderer(...)는 그런 경우
// getContext('webgl')이 null이면 예외를 던진다. 여기서 못 잡으면 3D 미리보기를
// 켤 때마다 매번 처음부터 다시 시도하다가 매번 똑같이 실패하고, 호출부
// (showViewerSplash/showInlinePreview)는 v.scene 등을 그냥 쓰다가 그대로
// 튕긴다. 한 번 실패하면 그 세션 안에서는 다시 시도해도 결과가 똑같으므로
// (하드웨어/드라이버 문제지 일시적 문제가 아님) 플래그로 기억해두고 이후
// 호출은 콘솔조차 안 찍고 바로 null만 돌려준다.
let viewerUnavailable = false;

function ensureViewer() {
  if (viewer) return viewer;
  if (viewerUnavailable) return null;

  const canvas = $('viewer-canvas');

  let renderer;
  try {
    renderer = new THREE.WebGLRenderer({ canvas, antialias: true });
  } catch (err) {
    viewerUnavailable = true;
    console.error('[3D] WebGL을 사용할 수 없습니다 - 3D 미리보기를 끕니다.', err);
    return null;
  }

  renderer.setPixelRatio(window.devicePixelRatio || 1);

  const scene = new THREE.Scene();
  scene.background = new THREE.Color(viewerBgFromCss());

  const camera = new THREE.PerspectiveCamera(45, 1, 0.1, 100000);

  scene.add(new THREE.HemisphereLight(0xffffff, 0x33383f, 1.0));
  const dirLight = new THREE.DirectionalLight(0xffffff, 0.6);
  dirLight.position.set(1, 1.4, 1);
  scene.add(dirLight);

  const controls = new THREE.OrbitControls(camera, canvas);
  controls.enableDamping = true;
  controls.dampingFactor = 0.08;
  // 가만히 두면 가로로 천천히 자동 회전 - 드래그하면 OrbitControls가
  // 알아서 멈추고, 손을 떼면 다시 돈다(라이브러리 기본 동작).
  controls.autoRotate = true;
  controls.autoRotateSpeed = 0.6;

  viewer = { renderer, scene, camera, controls, mesh: null };

  return viewer;
}

// 예전엔 ensureViewer()가 만들어지자마자 requestAnimationFrame 루프를
// 영원히(멈추는 코드 없이) 돌렸다 - 실행이 끝나고 미리보기 패널이 화면에서
// 안 보이게 된 뒤에도(hidePreview는 CSS hidden만 걸 뿐 루프는 안 멈춤),
// 심지어 생성 탭으로 넘어가도 계속 매 프레임 렌더링을 돌면서 WebView2의
// 같은 프로세스가 처리해야 하는 DOM 조작(파일 칩 삭제, 드래그앤드롭 등)과
// 프레임 예산을 다퉈서 렉이 났다(실제로 겪음: 실행 끝난 뒤 파일 지우고
// 새로 넣을 때 버벅임). 이제 미리보기가 화면에 실제로 보이는 동안만
// 돌리고, 숨겨지거나 다른 페이지로 이동하면 확실히 멈춘다.
function startViewerLoop() {
  if (!viewer || viewerRafId !== null) return;
  const animate = () => {
    viewerRafId = requestAnimationFrame(animate);
    if (loadingMesh && loadingMesh.parent) loadingMesh.rotation.y += 0.015;   // 로딩 카드는 이걸로 직접 돈다
    viewer.controls.update();
    viewer.renderer.render(viewer.scene, viewer.camera);
  };
  animate();
}

function stopViewerLoop() {
  if (viewerRafId !== null) {
    cancelAnimationFrame(viewerRafId);
    viewerRafId = null;
  }
}

function resizeViewer() {
  if (!viewer) return;
  const wrap = $('log-preview');
  const w = wrap.clientWidth, h = wrap.clientHeight;
  if (!w || !h) return;
  viewer.renderer.setSize(w, h, false);
  viewer.camera.aspect = w / h;
  viewer.camera.updateProjectionMatrix();
}

// STL 디코딩+파싱+회전/법선/바운딩 계산을 전부 stl_worker.js(별도 스레드)에
// 맡긴다 - 메인 스레드는 결과만 받아 지오메트리에 얹으면 되므로 도면이 아무리
// 커도 로딩 중 화면이 멈추지 않는다(자세한 배경은 showInlinePreview의
// 호출부 주석 참고). 워커 하나를 계속 재사용하고, 요청은 requestId로
// 구분해서 여러 개가 겹쳐도 각자 제 응답만 받도록 한다.
let _stlWorker = null;
const _stlWorkerPending = new Map();   // requestId -> {resolve, reject}

function _getStlWorker() {
  if (!_stlWorker) {
    _stlWorker = new Worker('stl_worker.js');
    _stlWorker.onmessage = (e) => {
      const { requestId } = e.data;
      const pending = _stlWorkerPending.get(requestId);
      if (!pending) return;   // 이미 취소되어 정리된 요청 - 조용히 버림
      _stlWorkerPending.delete(requestId);
      if (e.data.ok) pending.resolve(e.data);
      else pending.reject(new Error(e.data.error || '워커 오류'));
    };
    _stlWorker.onerror = (err) => {
      // 워커 자체가 죽는 오류(스크립트 로드 실패 등) - 대기 중이던 요청을
      // 전부 실패로 정리해서 화면이 "불러오는 중..."에 영원히 멈추지 않게 한다.
      for (const { reject } of _stlWorkerPending.values()) reject(err);
      _stlWorkerPending.clear();
    };
  }
  return _stlWorker;
}

// 워커 메시지 상관관계용 id - showInlinePreview의 "화면에 지금 보여줄
// 요청인지" 판단용 _previewRequestSeq와는 별개다(둘을 같이 쓰면 백그라운드
// 선반입이 순번을 올려서 지금 화면에 보여주려던 진짜 요청을 엉뚱하게 낡은
// 것으로 만들어버린다 - 한 번 그렇게 실수했다가 바로 고침).
let _stlWorkerMsgSeq = 0;

function parseStlInWorker(url) {
  const msgId = ++_stlWorkerMsgSeq;
  return new Promise((resolve, reject) => {
    _stlWorkerPending.set(msgId, { resolve, reject });
    _getStlWorker().postMessage({ requestId: msgId, url });
  });
}

function hidePreview() {
  $('log-preview').hidden = true;
  stopViewerLoop();
  hideLoadingMesh();
  $('viewer-splash').classList.remove('hide');
}

// 도면을 여러 번 왔다갔다 클릭할 때마다 같은 STL을 매번 파이썬에서 다시
// 읽어(base64로 큰 파일 통째 전송) 새로 파싱하면 그때마다 렉이 걸린다
// (실제로 지적받음 - "다시 나올 때 렉"). 경로별로 파싱까지 끝난 geometry를
// 캐시해두고 재방문 시 그대로 재사용한다. geometry는 캐시에 남겨둘 거라
// 아래서 mesh 교체할 때 dispose하지 않는다(머티리얼만 도면마다 새로 만듦 -
// 가벼워서 캐시할 필요 없음).
const _viewerGeomCache = new Map();   // path -> THREE.BufferGeometry
const _viewerGeomInFlight = new Map();   // path -> 진행 중인 fetchAndParseStl() Promise

// base64를 받아와 워커에서 파싱하고 캐시까지 채우는 부분만 따로 뗐다 -
// 화면(mesh/카메라)을 안 건드리므로 지금 보고 있는 도면이 아니어도(백그라운드
// 도면) 안전하게 미리 불러둘 수 있다(preview_ready 핸들러가 이걸로 선반입
// 한다 - 실제로 지적받음: "안 보고 있으면 판넬 로딩 안 됨" - 예전엔 포커스한
// 도면만 불러왔어서 다른 도면으로 넘어갔을 때 늘 처음부터 다시 기다려야
// 했다). 같은 경로를 여러 곳(포커스 전환 + 백그라운드 선반입)에서 동시에
// 부르면 fetch를 두 번 하지 않도록 진행 중인 Promise를 공유한다.
function fetchAndParseStl(path) {
  if (_viewerGeomCache.has(path)) return Promise.resolve(_viewerGeomCache.get(path));
  if (_viewerGeomInFlight.has(path)) return _viewerGeomInFlight.get(path);

  const promise = (async () => {
    // 워커로 옮긴 뒤에도 "로딩 순간에 렉 걸림"이 그대로라는 지적이 있었다 -
    // 실제로 재보니(GUI 로그의 [3D] 타이밍) 파싱은 1~2초인데 "파일 수신"이
    // 10~30초로 압도적이었다. base64로 인코딩해서 JS-Python RPC(JSON)로
    // 통째로 보내던 게 원인 - 정점 수백만 개짜리 STL은 원본보다 33% 커진
    // 거대한 문자열을 JSON에 태워 보내는 자체가 느렸다. 이제 파이썬에서
    // base64를 받는 대신 URL만 받아서, 실제 파일 내려받기 자체를
    // stl_worker.js 안에서 fetch()로 하게 한다 - 그 왕복이 통째로 없어진다.
    const url = await window.pywebview.api.get_preview_stl_url(path);
    if (!url) return null;

    const result = await parseStlInWorker(url);

    const geometry = new THREE.BufferGeometry();
    geometry.setAttribute('position', new THREE.BufferAttribute(result.position, 3));
    geometry.setAttribute('normal', new THREE.BufferAttribute(result.normal, 3));
    geometry.boundingBox = new THREE.Box3(
      new THREE.Vector3(...result.bbMin), new THREE.Vector3(...result.bbMax));
    geometry.boundingSphere = new THREE.Sphere(
      new THREE.Vector3(...result.bsCenter), result.bsRadius);
    geometry._timings = {
      vertexCount: result.position.length / 3,
      fetchMs: result.fetchMs,
      parseMs: result.parseMs,
    };
    _viewerGeomCache.set(path, geometry);
    return geometry;
  })();

  _viewerGeomInFlight.set(path, promise);
  promise.finally(() => _viewerGeomInFlight.delete(path));
  return promise;
}

// 3D 형상이 아직 로딩(파이썬에서 STL base64 읽는 중) 중일 때 다른 도면으로
// 넘어가면, 먼저 시작한 요청이 나중에 끝나면서 무거운 파싱(STLLoader.parse
// + 법선/바운딩 계산)을 쓸데없이 또 하고, 그 결과로 방금 넘어간 새 도면의
// 화면을 덮어쓰는 문제가 있었다(실제로 지적받음 - "3D 로딩 중 도면 바꾸면
// 렉"). 호출마다 순번을 매겨서, await에서 돌아왔을 때 그 사이 더 최신 요청이
// 생겼으면(=다른 도면으로 넘어갔으면) 조용히 버린다.
let _previewRequestSeq = 0;

async function showInlinePreview(path) {
  if (!path) return;
  const requestId = ++_previewRequestSeq;
  $('viewer-splash').classList.add('hide');
  hideLoadingMesh();   // 로딩 배지(회전하는 3D 로고)를 걷고 실제 형상으로 교체
  $('log-preview').hidden = false;

  const v = ensureViewer();
  if (!v) {
    $('viewer-status').hidden = false;
    $('viewer-status').textContent = '이 PC에서는 3D 미리보기를 사용할 수 없습니다.';
    return;
  }
  resizeViewer();

  let geometry = _viewerGeomCache.get(path);
  if (!geometry) {
    $('viewer-status').hidden = false;
    $('viewer-status').textContent = '불러오는 중...';

    // base64 디코딩 + STLLoader.parse + 회전/법선/바운딩 계산은 판넬이 많은
    // 도면일수록 몇 초~수십 초씩 걸리는 순수 동기 연산이다 - 메인 스레드에서
    // 하면 그동안 브라우저 렌더링/클릭 처리가 전부 막혀 프로그램 자체가
    // 멈춘 것처럼 보였다(실제로 지적받음 - "3D 로딩 중 전환하면 프로그램
    // 자체가 멈춤", "로딩 끝나면 풀림" - 렉의 정체가 바로 이 계산이었다).
    // fetchAndParseStl이 그 계산 전부를 워커 스레드에 넘긴다 - 메인 스레드는
    // 기다리는 동안 완전히 자유롭고, 같은 경로를 백그라운드에서 이미
    // 선반입하고 있었으면 그 진행 중인 요청을 그대로 같이 기다린다.
    try {
      geometry = await fetchAndParseStl(path);
    } catch (err) {
      geometry = null;
    }
    if (requestId !== _previewRequestSeq) return;   // 그 사이 다른 도면으로 넘어감 - 버림
    if (!geometry) {
      $('viewer-status').textContent = '불러오지 못했습니다.';
      return;
    }
  } else {
    $('viewer-status').hidden = true;
  }

  if (v.mesh) {
    v.scene.remove(v.mesh);
    v.mesh.material.dispose();
  }

  // STL이 여러 판넬 shape을 그냥 합친 것(export_shapes_preview_stl)이라
  // 면(face)마다 삼각형 방향(winding)이 제각각일 수 있다 - 기본
  // FrontSide 머티리얼은 카메라 반대쪽을 보는 삼각형을 아예 안 그려서,
  // 실제로는 형상이 있는데도 보는 각도에 따라 "구멍"처럼 뚫려 보였다
  // (실제로 지적받음). 양면을 다 그리게 하면 실제 지오메트리 결손이
  // 아닌 이상 뚫려 보이지 않는다.
  const material = new THREE.MeshStandardMaterial({
    color: 0x9aa3b0, metalness: 0.15, roughness: 0.75, side: THREE.DoubleSide,
  });
  const mesh = new THREE.Mesh(geometry, material);
  v.scene.add(mesh);
  v.mesh = mesh;

  const sphere = geometry.boundingSphere;
  const radius = Math.max(sphere.radius, 1);
  v.controls.autoRotate = true;   // 로딩 카드 보여줄 땐 꺼뒀던 걸(showViewerSplash) 실제 형상에선 다시 켠다
  v.controls.target.copy(sphere.center);
  v.camera.position.set(
    sphere.center.x + radius * 1.6, sphere.center.y + radius * 1.2, sphere.center.z + radius * 1.6);
  v.camera.near = radius / 100;
  v.camera.far = radius * 100;
  v.camera.updateProjectionMatrix();
  v.controls.update();

  $('viewer-status').hidden = true;

  // 메쉬를 씬에 처음 넣은 뒤 첫 render() 호출에서 THREE가 정점 버퍼를
  // GPU로 실제 업로드한다 - 이 비용은 워커로 못 옮긴다(WebGL은 메인
  // 스레드에서만 그릴 수 있음). 여기서 강제로 한 번 그려서 그 비용을
  // 지금 바로 치르고 재본다 - 다음에 "로딩 순간 렉"이 또 나오면 이
  // 숫자로 파싱(워커)이 문제인지 GPU 업로드가 문제인지 바로 구분된다.
  const tRenderStart = performance.now();
  v.renderer.render(v.scene, v.camera);
  const uploadMs = performance.now() - tRenderStart;
  if (geometry._timings) {
    const t = geometry._timings;
    logForDoc(focusedDocId,
      `[3D] 정점 ${t.vertexCount.toLocaleString()}개 - 파일 수신 ${t.fetchMs.toFixed(0)}ms `
      + `· 파싱(워커) ${t.parseMs.toFixed(0)}ms · GPU 업로드(첫 렌더) ${uploadMs.toFixed(0)}ms`);
    geometry._timings = null;   // 캐시 재사용 시 다시 안 찍히게(그때는 이미 다 끝난 값이라 의미 없음)
  }

  // STL 로딩(await)이 끝나는 사이 사용자가 이미 다른 탭으로 넘어갔을 수
  // 있다 - 그럴 땐 안 돌린다(로그 탭으로 돌아오면 wireNav가 다시 켠다).
  if (currentPage() === 'log') startViewerLoop();
}

function wireViewer() {
  // #page-log가 hidden(display:none)인 동안엔 캔버스 크기가 0이라, 다른
  // 탭 보다가 실행 로그로 돌아왔을 때 한 번 다시 맞춰줘야 한다.
  document.querySelector('.nav-btn[data-page="log"]').addEventListener('click', () => {
    if (!$('log-preview').hidden) resizeViewer();
  });
  window.addEventListener('resize', () => { if (!$('log-preview').hidden) resizeViewer(); });

  // 창을 최소화했다가 복원하면 3D가 안 뜨는 문제(실제로 지적받음) - 최소화된
  // 동안 창 내용 영역이 0x0 취급돼서 resizeViewer()가 아무것도 못 하고
  // 넘어가고(clientWidth/Height가 0), 복원돼도 그걸 다시 맞춰주는 트리거가
  // 없어서 그 크기 그대로 멈춰있었다. Page Visibility API로 다시 보이는
  // 순간을 잡아서 크기를 다시 맞추고 한 프레임 강제로 그린다(루프가 멈춰
  //있었을 수도 있어서 startViewerLoop도 같이 불러 재개시킨다).
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState !== 'visible' || $('log-preview').hidden) return;
    resizeViewer();
    if (viewer) viewer.renderer.render(viewer.scene, viewer.camera);
    if (currentPage() === 'log') startViewerLoop();
  });

  // 실행 로그 페이지가 길어서(도면 목록/상세 로그) 스크롤이 생기는데,
  // 3D 캔버스가 스크롤로 화면 밖에 나가도 루프는 계속 돌고 있었다 - 안 보이는
  // 애니메이션에 매 프레임 GPU를 쓰면서 스크롤 자체가 버벅였다(실제로
  // 지적받음). IntersectionObserver로 실제로 화면에 보일 때만 돌린다 -
  // 다른 탭으로 갔을 때 멈추는 것과 같은 이유, 대상만 "탭"에서 "스크롤
  // 위치"로 넓힌 것.
  // 정지는 살짝 늦춘다(200ms) - IntersectionObserver 콜백은 비동기라, 두 번째
  // 도면부터 showViewerSplash()가 막 startViewerLoop()를 부른 직후에 살짝
  // 늦게 도착한("아직 안 보임"이었던 시절의) 콜백이 그걸 바로 멈춰버리는
  // 문제가 실제로 있었다(아이콘이 두 번째 실행부터 안 뜸) - 새로 시작하는
  // 신호가 오면 그 예약을 바로 취소하니, 진짜로 계속 안 보일 때만 멈춘다.
  let viewerStopTimer = null;
  const viewerVisibility = new IntersectionObserver((entries) => {
    const onScreen = entries[0].isIntersecting;
    if (onScreen && currentPage() === 'log' && !$('log-preview').hidden) {
      if (viewerStopTimer) { clearTimeout(viewerStopTimer); viewerStopTimer = null; }
      startViewerLoop();
    } else if (!viewerStopTimer) {
      viewerStopTimer = setTimeout(() => { viewerStopTimer = null; stopViewerLoop(); }, 200);
    }
  }, { threshold: 0 });
  viewerVisibility.observe($('log-preview'));
}

// ------------------------------------------------------------ 시작

const APP_SPLASH_MIN_MS = 1200;   // 초기화가 순식간에 끝나도 스플래시가 너무 빨리 번쩍 사라지지 않게 하는 최소 노출 시간

function dismissAppSplash() {
  const el = document.getElementById('app-splash');
  if (!el) return;
  el.classList.add('hide');
  setTimeout(() => el.remove(), 400);   // opacity transition(0.4s) 끝난 뒤 DOM에서 정리
}

ready(async () => {
  const splashStart = performance.now();
  wireTitleBar();
  wireThemeToggle();
  wireNav();
  wireDropZones();
  wireSpecPaste();
  wireBottomRow();
  wireLogToggle();
  wireUpload();
  wireTutorial();
  wireImageLightbox();
  wireAlertModal();
  wireViewer();
  wireTesseract();
  renderDropZone('doc'); renderDropZone('condition'); renderDropZone('upload');

  const theme = await window.pywebview.api.get_theme();
  applyTheme(theme);

  const defaultOutput = await window.pywebview.api.default_output_dir();
  state.outputDir = defaultOutput;
  renderDropZone('output');

  checkHealth();
  checkTesseract();
  checkRecentDocs();

  // 테마/저장폴더 로드까지가 실질적인 초기화 - 여기까지 끝나면 스플래시를
  // 걷는다(순식간에 끝나도 최소 노출 시간만큼은 채운다).
  const elapsed = performance.now() - splashStart;
  setTimeout(dismissAppSplash, Math.max(0, APP_SPLASH_MIN_MS - elapsed));
});
