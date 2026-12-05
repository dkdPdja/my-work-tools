'use strict';

const KEY = 'study-conquest-planner-v1';
const DAY_MS = 86_400_000;
const LEVELS = {
  '': { text: '미응답', color: 'neutral' },
  mastered: { text: '완벽히 이해', color: 'green' },
  unsure: { text: '조금 애매함', color: 'amber' },
  retry: { text: '다시 공부 필요', color: 'rose' }
};
const PAGES = {
  home: 'HOME', register: '시험범위 등록', check: '단원 체크',
  understand: '이해도 점검', calculator: '공부 가능 시간 계산기',
  review: '이해도 최종점검', exams: '시험 D-DAY'
};
const view = document.querySelector('#view');
const notice = document.querySelector('#notice');
let noticeTimer;
let storageError = false;
let subjects = loadSubjects();
let selectedId = subjects[0]?.id ?? '';
let capacity = '';
let reviewId = '';
let reviewFilter = 'all';
let page;
let workbookHandle = null;
let workbookQueue = Promise.resolve();
let pickerBusy = false;
const workbook = window.StudyWorkbook;
const statusLine = document.querySelector('#file-status');
const importButton = document.querySelector('#excel-import');
const downloadButton = document.querySelector('#excel-download');
const connectButton = document.querySelector('#excel-connect');
const fileInput = document.querySelector('#excel-input');

// 한 과목 객체 안에 단원 배열을 둔다. 화면을 다시 그려도 저장된 원본은 이 배열이다.
function loadSubjects() {
  try {
    const stored = JSON.parse(localStorage.getItem(KEY) ?? '[]');
    return Array.isArray(stored) ? stored : [];
  } catch {
    storageError = true;
    return [];
  }
}

function notify(message) {
  notice.textContent = message;
  clearTimeout(noticeTimer);
  noticeTimer = setTimeout(() => { notice.textContent = ''; }, 4500);
}

function save(message) {
  // 입력 중인 내용은 브라우저에도 임시 복구용으로 남긴다.
  try {
    localStorage.setItem(KEY, JSON.stringify(subjects));
    notify(message);
  } catch {
    notify('브라우저 임시 저장에 실패했어요. 엑셀 버튼으로 파일을 저장해 주세요.');
  }
  if (workbookHandle) queueWorkbookWrite();
}

function workbookName() {
  return '학습기록-' + dateFromToday(0) + '.xlsx';
}

function downloadWorkbook() {
  const url = URL.createObjectURL(workbook.write(subjects));
  const link = document.createElement('a');
  link.href = url;
  link.download = workbookName();
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 15000);
  if (!workbookHandle) statusLine.textContent = '다운로드한 .xlsx 파일을 확인할 수 있어요.';
  notify('엑셀 다운로드를 시작했어요.');
}

// 변경할 때마다의 기록을 파일로 만든 뒤 순서대로 저장한다.
// 파일 쓰기가 겹쳐 예전 기록이 최신 기록을 덮어쓰는 상황을 막는다.
function queueWorkbookWrite() {
  const handle = workbookHandle;
  const snapshot = workbook.write(subjects);
  statusLine.textContent = '엑셀에 저장 중이에요.';
  workbookQueue = workbookQueue.then(async () => {
    if (workbookHandle !== handle) return;
    let writer;
    try {
      writer = await handle.createWritable();
      await writer.write(snapshot);
      await writer.close();
      if (workbookHandle === handle) statusLine.textContent = '자동 저장 완료 · ' + handle.name;
    } catch {
      if (writer) await writer.abort().catch(() => {});
      if (workbookHandle !== handle) return;
      workbookHandle = null;
      connectButton.textContent = '자동 저장 연결';
      statusLine.textContent = '자동 저장이 중단됐어요. 엑셀 저장으로 기록을 내려받으세요.';
    }
  });
}

async function connectWorkbook() {
  if (pickerBusy) return;
  setPickerBusy(true);
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: workbookName(),
      types: [{ description: 'Excel 통합 문서', accept: { [workbook.MIME]: ['.xlsx'] } }],
      excludeAcceptAllOption: true
    });
    workbookHandle = handle;
    connectButton.textContent = '저장 파일 변경';
    queueWorkbookWrite();
  } catch (error) {
    if (error.name !== 'AbortError') {
      notify('자동 저장을 연결하지 못했어요. 엑셀 저장으로 파일을 내려받을 수 있어요.');
    }
  } finally {
    setPickerBusy(false);
  }
}

function setPickerBusy(busy) {
  pickerBusy = busy;
  importButton.disabled = busy;
  connectButton.disabled = busy;
}

async function importWorkbook() {
  const file = fileInput.files[0];
  fileInput.value = '';
  if (!file || pickerBusy) return;
  setPickerBusy(true);
  try {
    const restored = await workbook.read(file, newId);
    if (subjects.length && !confirm('불러오면 현재 화면의 과목과 단원이 파일의 기록으로 바뀌어요. 계속할까요?')) return;
    workbookHandle = null;
    connectButton.textContent = '자동 저장 연결';
    subjects = restored;
    selectedId = '';
    capacity = '';
    reviewId = '';
    reviewFilter = 'all';
    save('엑셀 기록을 불러왔어요.');
    statusLine.textContent = '불러온 파일 · ' + file.name;
    render();
  } catch {
    notify('파일을 불러올 수 없어요. 이 사이트에서 저장한 .xlsx 파일의 과목·단원 시트를 확인해 주세요.');
  } finally {
    setPickerBusy(false);
  }
}

function makeUnit(name, minutes, done = false, level = '') {
  return { id: newId(), name, minutes, done, level };
}

function newId() {
  if (globalThis.crypto?.randomUUID) return crypto.randomUUID();
  return String(Date.now()) + '-' + Math.random().toString(36).slice(2);
}

// 사용자가 쓴 과목명과 단원명을 화면에 넣기 전에 HTML 기호를 문자로 바꾼다.
function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, char => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[char]);
}

function activeSubject() {
  return subjects.find(subject => subject.id === selectedId) ?? subjects[0];
}

// 완료 체크와 이해도 응답은 같은 목록에서 각각 센다.
function counts(units) {
  const total = units.length;
  const done = units.filter(unit => unit.done).length;
  const mastered = units.filter(unit => unit.level === 'mastered').length;
  return { total, done, mastered, progress: ratio(done, total), understanding: ratio(mastered, total) };
}

// 단원이 0개이면 0을 반환해 0으로 나누는 상황을 피한다.
function ratio(part, total) {
  return total ? Math.round(part * 100 / total) : 0;
}

// 시험일과 오늘의 연·월·일을 같은 기준으로 놓고 날짜 수만 비교한다.
// 브라우저의 시각이나 일광 절약 시간제 때문에 하루씩 어긋나는 일을 막는다.
function dayDifference(exam, now = new Date()) {
  const [year, month, day] = exam.split('-').map(Number);
  const examDay = Date.UTC(year, month - 1, day);
  const today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
  return (examDay - today) / DAY_MS;
}

function dateLabel(date) {
  return date.replace(/-/g, '. ');
}

function dateFromToday(days) {
  const date = new Date();
  date.setDate(date.getDate() + days);
  return [date.getFullYear(), date.getMonth() + 1, date.getDate()]
    .map(part => String(part).padStart(2, '0')).join('-');
}

function dday(days) {
  if (days === 0) return 'D-DAY';
  return days > 0 ? 'D-' + days : '종료';
}

function schedule() {
  const now = new Date();
  return subjects.map(subject => ({ ...subject, days: dayDifference(subject.date, now) }))
    .sort((a, b) => Number(a.days < 0) - Number(b.days < 0) ||
      (a.days < 0 ? b.days - a.days : a.days - b.days));
}

function formatMinutes(minutes) {
  const hours = Math.floor(minutes / 60);
  const remainder = minutes % 60;
  return hours ? hours + '시간' + (remainder ? ' ' + remainder + '분' : '') : remainder + '분';
}

function intro(title, description) {
  return `<header class="intro"><h1>${title}</h1><p>${description}</p></header>`;
}

function empty(message, link = false) {
  return `<div class="empty"><p>${message}</p>${link ? '<a class="button secondary" href="#register">시험범위 등록</a>' : ''}</div>`;
}

function subjectSelect() {
  return `<label class="filter">과목 선택
    <select id="subject-select">${subjects.map(subject =>
      `<option value="${subject.id}" ${subject.id === selectedId ? 'selected' : ''}>${escapeHtml(subject.name)}</option>`).join('')}
    </select></label>`;
}

function examList(exams) {
  return `<ul class="list">${exams.map(subject => `<li class="list-row">
    <div><h3>${escapeHtml(subject.name)}</h3><p class="caption">${dateLabel(subject.date)}</p></div>
    <span class="pill ${subject.days < 0 ? 'past' : ''}">${dday(subject.days)}</span>
  </li>`).join('')}</ul>`;
}

function metric(title, icon, value, description, progress, green = false) {
  return `<article class="card"><h2 class="metric-name"><span class="badge-icon" aria-hidden="true">${icon}</span>${title}</h2>
    <strong class="metric">${value}</strong>
    ${progress === undefined ? '' : `<progress class="${green ? 'green' : ''}" aria-label="${title}" value="${progress}" max="100"></progress>`}
    <p class="caption">${description}</p></article>`;
}

function home() {
  const exams = schedule();
  const nearest = exams.find(exam => exam.days >= 0);
  const stats = counts(subjects.flatMap(subject => subject.units));
  return `<section class="hero" aria-labelledby="hero-title">
      <div class="hero-copy"><p class="tag">나의 시험 플래너</p><h1 id="hero-title">시험범위 정복하기</h1>
      <p>시험범위를 나누고, 공부한 단원을 체크하고, 다시 볼 내용을 한눈에 확인하세요.</p>
      <div class="actions"><a class="button primary" href="#register">시험범위 등록</a>
      ${subjects.length ? '<a class="button secondary" href="#check">단원 체크</a>' : '<button class="secondary" type="button" data-action="sample">예시로 둘러보기</button>'}</div></div>
      <div class="hero-art" aria-hidden="true"><div class="orbit"></div><span class="spark">✦</span><span class="spark">✧</span><div class="paper"><span class="clip"></span><i></i><i></i><i></i></div><div class="pencil"></div></div>
    </section>
    <section class="metrics" aria-label="전체 학습 현황">
      ${metric('전체 학습 진행률', '✓', stats.progress + '%', '완료 ' + stats.done + ' / ' + stats.total + '개 단원', stats.progress)}
      ${metric('이해 완료율', '◈', stats.understanding + '%', '완벽히 이해 ' + stats.mastered + ' / ' + stats.total + '개 단원', stats.understanding, true)}
      ${metric('가장 가까운 시험', '▦', nearest ? dday(nearest.days) : '미등록',
        nearest ? escapeHtml(nearest.name) + ' · ' + dateLabel(nearest.date) : '예정된 시험이 없어요.')}
    </section>
    <div class="columns"><section class="panel"><div class="section-row"><h2>과목별 진행 현황</h2><a href="#check">단원 체크</a></div>
      ${subjects.length ? `<ul class="list">${subjects.map(subject => {
        const current = counts(subject.units);
        return `<li class="list-row"><div><h3>${escapeHtml(subject.name)}</h3><p class="caption">완료 ${current.done} / ${current.total}개 단원</p></div><span class="pill">${current.progress}%</span></li>`;
      }).join('')}</ul>` : empty('과목과 단원을 등록하면 진행 현황이 표시돼요.')}</section>
      <section class="panel"><div class="section-row"><h2>다가오는 시험</h2><a href="#exams">전체 일정</a></div>
      ${nearest ? examList(exams.filter(exam => exam.days >= 0).slice(0, 3)) : empty('예정된 시험이 없어요.')}</section></div>`;
}

function register() {
  const subject = activeSubject();
  const list = subject?.units.length ? `<ul class="list">${subject.units.map(unit =>
    `<li class="list-row"><div><h3>${escapeHtml(unit.name)}</h3><p class="caption">${formatMinutes(unit.minutes)}</p></div>
      <button class="danger" data-action="delete-unit" data-id="${unit.id}" aria-label="${escapeHtml(unit.name)} 삭제">삭제</button></li>`).join('')}</ul>`
    : empty('추가한 단원이 여기에 표시돼요.');
  return intro('시험범위 등록', '과목과 시험 날짜를 등록한 뒤 단원별 예상 공부 시간을 분 단위로 입력하세요.') +
    `<div class="columns"><div class="stack"><form class="panel" id="subject-form">
      <h2>과목 추가</h2><label>과목명<input name="name" required maxlength="40" placeholder="예: 자료구조"></label>
      <label>시험 날짜<input name="date" type="date" required min="1900-01-01" max="9999-12-31"></label>
      <button class="primary">과목 추가</button></form>
      <form class="panel" id="unit-form"><h2>단원 추가</h2>
      ${subject ? `<p class="caption">${escapeHtml(subject.name)}에 단원을 추가해요.</p>
      <label>단원명<input name="name" required maxlength="60" placeholder="예: AVL 트리"></label>
      <label>예상 공부 시간 (분)<input type="number" name="minutes" required min="1" max="1440" step="1" placeholder="예: 45"></label>
      <button class="primary">단원 추가</button>` : empty('과목을 먼저 추가해 주세요.')}</form></div>
      <section class="panel"><h2>등록한 시험범위</h2>
      ${subject ? subjectSelect() + `<div class="section-row"><div><h3>${escapeHtml(subject.name)}</h3><p class="caption">${dateLabel(subject.date)}</p></div>
      <button class="danger" data-action="delete-subject">과목 삭제</button></div>` + list : empty('아직 등록한 과목이 없어요.')}</section></div>`;
}

function unitScreen(kind) {
  const subject = activeSubject();
  const checking = kind === 'check';
  const heading = intro(PAGES[kind], checking ? '공부를 마친 단원에 체크하세요.' : '단원마다 지금의 이해도를 골라 주세요.');
  if (!subject) return heading + empty('과목을 먼저 등록해 주세요.', true);
  const rows = subject.units.map(unit => checking ?
    `<li class="list-row"><label class="unit-check"><input type="checkbox" data-done="${unit.id}" ${unit.done ? 'checked' : ''}>
      <span>${escapeHtml(unit.name)}<small class="caption">${formatMinutes(unit.minutes)}</small></span></label></li>` :
    `<li class="list-row stacked-row"><div><h3>${escapeHtml(unit.name)}</h3></div>${levelSelect(unit)}</li>`).join('');
  const stats = counts(subject.units);
  return heading + `<section class="panel">${subjectSelect()}
    <div class="score-head" id="subject-score">${subjectScore(kind, stats)}</div>
    ${rows ? '<ul class="list">' + rows + '</ul>' : empty('등록된 단원이 없어요.', true)}</section>`;
}

function subjectScore(kind, stats) {
  const checking = kind === 'check';
  const title = checking ? '과목 진행률' : '과목 이해 완료율';
  const percent = checking ? stats.progress : stats.understanding;
  const numerator = checking ? stats.done : stats.mastered;
  return `<div class="section-row"><h2>${title}</h2><span class="pill">${percent}%</span></div>
    <progress aria-label="${title}" value="${percent}" max="100"></progress>
    <p class="caption">${numerator} / ${stats.total}개 단원</p>`;
}

function levelSelect(unit) {
  return `<select class="row-select" data-level="${unit.id}" aria-label="${escapeHtml(unit.name)} 이해도">
    ${Object.entries(LEVELS).map(([key, level]) => `<option value="${key}" ${unit.level === key ? 'selected' : ''}>${level.text}</option>`).join('')}
  </select>`;
}

function review() {
  const subject = activeSubject();
  const heading = intro('이해도 최종점검', '점검 결과를 다시 보고, 복습을 마친 단원의 이해도를 수정하세요.');
  if (!subject) return heading + empty('과목을 먼저 등록해 주세요.', true);
  const units = subject.units.filter(unit => reviewFilter === 'all' || reviewFilter === unit.level);
  return heading + `<section class="panel">${subjectSelect()}
    <label class="filter">이해도 필터<select id="review-filter">
      <option value="all">전체</option>
      ${Object.entries(LEVELS).map(([key, level]) => `<option value="${key}" ${reviewFilter === key ? 'selected' : ''}>${level.text}</option>`).join('')}
    </select></label>
    ${units.length ? `<ul class="list">${units.map(unit => `<li class="list-row stacked-row">
      <div><h3>${escapeHtml(unit.name)}</h3><p class="caption">${formatMinutes(unit.minutes)}</p></div>
      <div class="actions"><span class="pill ${LEVELS[unit.level].color}">${LEVELS[unit.level].text}</span>
      ${unit.id === reviewId ? levelSelect(unit) : `<button class="secondary" data-action="edit-level" data-id="${unit.id}">수정</button>`}</div>
    </li>`).join('')}</ul>` : empty('표시할 단원이 없어요.')}</section>`;
}

function calculator() {
  const subject = activeSubject();
  const heading = intro('공부 가능 시간 계산기', '미완료 단원에 필요한 시간과 시험 전까지 공부할 수 있는 시간을 비교하세요.');
  if (!subject) return heading + empty('과목을 먼저 등록해 주세요.', true);
  return heading + `<div class="columns"><form class="panel" id="time-form"><h2>공부 시간 입력</h2>
    ${subjectSelect()}
    <label>하루 공부 가능 시간 (분)<input name="capacity" required min="0" max="1440" step="1" type="number" value="${capacity}" placeholder="예: 90"></label>
    <button class="primary">비교하기</button></form>
    <section class="panel" id="calculation" aria-live="polite">${calculation(subject)}</section></div>`;
}

// 미완료 단원의 분을 더하고, 하루 공부 시간과 남은 날짜를 곱해 비교한다.
function calculation(subject) {
  const heading = '<h2>시간 비교 결과</h2>';
  if (!subject.units.length) return heading + empty('시간을 비교하려면 단원을 추가해 주세요.', true);
  if (capacity === '') return heading + empty('하루 공부 가능 시간을 입력하면 비교 결과가 표시돼요.');
  const days = Math.max(0, dayDifference(subject.date));
  const needed = subject.units.filter(unit => !unit.done).reduce((total, unit) => total + unit.minutes, 0);
  const available = days * capacity;
  const gap = available - needed;
  const verdict = gap === 0 ? '공부 가능 시간과 남은 공부량이 같아요.' :
    gap > 0 ? formatMinutes(gap) + ' 여유가 있어요.' : formatMinutes(-gap) + ' 부족해요.';
  return heading + `<p class="caption">시험 전까지 ${days}일 · 오늘부터 시험 전날까지</p>
    <div class="calc-values"><div>남은 공부량<strong>${formatMinutes(needed)}</strong></div>
    <div>공부 가능 시간<strong>${formatMinutes(available)}</strong></div></div><p><strong>${verdict}</strong></p>`;
}

function examsPage() {
  return intro('시험 D-DAY', '과목별 시험 날짜와 남은 날짜를 확인하세요.') +
    `<section class="panel"><h2>시험 일정</h2>${subjects.length ? examList(schedule()) : empty('아직 등록한 시험이 없어요.', true)}</section>`;
}

// 주소의 # 뒤 메뉴 이름을 읽어 표시할 화면을 고른다.
function render() {
  const current = location.hash.slice(1);
  page = Object.hasOwn(PAGES, current) ? current : 'home';
  const subject = activeSubject();
  selectedId = subject?.id ?? '';
  document.querySelector('#page-label').textContent = PAGES[page];
  const today = document.querySelector('#today');
  today.dateTime = dateFromToday(0);
  today.textContent = new Intl.DateTimeFormat('ko-KR', { dateStyle: 'full' }).format(new Date());
  document.querySelectorAll('nav a').forEach(link => {
    if (link.hash === '#' + page) link.setAttribute('aria-current', 'page');
    else link.removeAttribute('aria-current');
  });
  const screens = { home, register, check: () => unitScreen('check'),
    understand: () => unitScreen('understand'), calculator, review, exams: examsPage };
  view.innerHTML = screens[page]();
}

// 화면마다 버튼이 다시 만들어지므로 상위 영역에서 이벤트를 한 번만 받는다.
view.addEventListener('submit', event => {
  event.preventDefault();
  const fields = new FormData(event.target);
  if (event.target.id === 'time-form') {
    capacity = Number(fields.get('capacity'));
    document.querySelector('#calculation').innerHTML = calculation(activeSubject());
    return;
  }
  const name = String(fields.get('name') ?? '').trim();
  if (!name) {
    notify('이름을 입력해 주세요.');
    event.target.elements.name.focus();
    return;
  }
  if (event.target.id === 'subject-form') {
    const subject = { id: newId(), name, date: fields.get('date'), units: [] };
    subjects.push(subject);
    selectedId = subject.id;
    save('과목을 추가했어요.');
  } else if (event.target.id === 'unit-form') {
    activeSubject().units.push(makeUnit(name, Number(fields.get('minutes'))));
    save('단원을 추가했어요.');
  }
  const formId = event.target.id;
  render();
  document.querySelector('#' + formId + ' input')?.focus();
});

view.addEventListener('change', event => {
  const target = event.target;
  if (target.id === 'subject-select') {
    selectedId = target.value;
    reviewId = '';
    if (page === 'calculator') capacity = '';
    render();
    document.querySelector('#subject-select')?.focus();
    return;
  }
  if (target.id === 'review-filter') {
    reviewFilter = target.value;
    reviewId = '';
    render();
    document.querySelector('#review-filter').focus();
    return;
  }
  const subject = activeSubject();
  const unit = subject?.units.find(entry => entry.id === (target.dataset.done ?? target.dataset.level));
  if (!unit) return;
  if (target.dataset.done) {
    unit.done = target.checked;
    save(target.checked ? '공부 완료로 체크했어요.' : '완료 체크를 해제했어요.');
  } else {
    unit.level = target.value;
    save('이해도를 저장했어요.');
  }
  if (page === 'review') {
    reviewId = '';
    render();
    document.querySelector('#review-filter').focus();
  } else {
    document.querySelector('#subject-score').innerHTML = subjectScore(page, counts(subject.units));
  }
});

view.addEventListener('click', event => {
  const button = event.target.closest('button[data-action]');
  if (!button) return;
  const subject = activeSubject();
  switch (button.dataset.action) {
    case 'sample':
      if (subjects.length) return;
      subjects = [
        { id: newId(), name: '자료구조 (예시)', date: dateFromToday(5), units: [
          makeUnit('스택과 큐', 35, true, 'mastered'), makeUnit('AVL 트리', 50), makeUnit('정적 해싱', 55, true, 'unsure')] },
        { id: newId(), name: '웹 프로그래밍 (예시)', date: dateFromToday(9), units: [
          makeUnit('HTML 문서 구조', 25, true, 'mastered'), makeUnit('CSS 레이아웃', 45, false, 'retry')] }
      ];
      save('예시 과목 두 개를 추가했어요. 등록 화면에서 삭제할 수 있어요.');
      break;
    case 'delete-subject':
      if (!subject || !confirm('이 과목과 연결된 단원을 모두 삭제할까요?')) return;
      subjects = subjects.filter(entry => entry.id !== subject.id);
      save('과목을 삭제했어요.');
      break;
    case 'delete-unit':
      if (!subject || !confirm('이 단원과 학습 기록을 삭제할까요?')) return;
      subject.units = subject.units.filter(unit => unit.id !== button.dataset.id);
      save('단원을 삭제했어요.');
      break;
    case 'edit-level':
      reviewId = button.dataset.id;
      render();
      view.querySelector('[data-level]')?.focus();
      return;
  }
  render();
});

connectButton.hidden = typeof window.showSaveFilePicker !== 'function';
connectButton.addEventListener('click', connectWorkbook);
downloadButton.addEventListener('click', downloadWorkbook);
importButton.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', importWorkbook);

window.addEventListener('hashchange', () => {
  render();
  document.querySelector('#main').focus();
});
window.addEventListener('storage', event => {
  if (event.key === KEY || event.key === null) {
    subjects = loadSubjects();
    render();
  }
});
window.addEventListener('focus', () => {
  if (document.querySelector('#today').dateTime !== dateFromToday(0)) render();
});
render();
if (storageError) notify('기존 저장 데이터를 읽지 못했어요.');
