(() => {
  const find = (selector) => document.querySelector(selector);
  const all = (selector) => document.querySelectorAll(selector);
  const url = new URL(location.href);
  let language = url.searchParams.get('lang');
  const switcher = find('#language');

  // Keep the Korean HTML usable on its own. A shared link takes precedence.
  try {
    if (!['ko', 'en'].includes(language)) language = localStorage.getItem('opendocs-lang');
    else localStorage.setItem('opendocs-lang', language);
  } catch { /* Storage may be disabled. The URL still works. */ }
  const english = language === 'en';

  if (english) {
    document.documentElement.lang = 'en';
    document.title = 'OpenDocs — Offline editor for HWP, Office documents and PDF';
    find('meta[name="description"]').content = 'Download OpenDocs for macOS, Windows or Linux. Edit Hangul, Word, Excel, PowerPoint and PDF files on your device.';
    all('[data-en]').forEach(el => { el.textContent = el.dataset.en; });
    all('[data-label-en]').forEach(el => el.setAttribute('aria-label', el.dataset.labelEn));
    all('[data-en-href]').forEach(el => { el.href = el.dataset.enHref; });
    switcher.querySelector('span').textContent = '한국어';
    switcher.title = '한국어로 전환';
    switcher.hreflang = 'ko';
  }
  switcher.lang = switcher.hreflang;
  switcher.href = '?lang=' + switcher.hreflang + location.hash;
  window.addEventListener('hashchange', () => { switcher.hash = location.hash; });

  // Only offer a direct file for a matching desktop. Keep the full list for
  // ambiguous platforms and iPads that identify themselves as Macs.
  function desktopPackage() {
    const agent = navigator.userAgent;
    if (navigator.userAgentData?.mobile || /Android|iPhone|iPad|Mobile\/|CrOS/i.test(agent)) return;
    if (/Mac/.test(navigator.platform) && navigator.maxTouchPoints < 2) return find('#mac');
    if (/Win/.test(navigator.platform) && /Win64|WOW64|x86_64/.test(agent)) return find('#windows');
    if (/Linux x86_64/.test(navigator.platform)) return find('#linux');
  }
  const build = desktopPackage();
  if (build) {
    const system = build.closest('li').querySelector('h3').textContent;
    const action = find('#get-app');
    action.href = build.href;
    action.querySelector('span').textContent = system + (english ? ' download' : '용 다운로드');
    if (build.id === 'windows') {
      const note = document.createElement('span');
      note.className = 'signature-note';
      note.textContent = english ? 'Windows installers are unsigned.' : 'Windows 설치 파일에는 게시자 서명이 없습니다.';
      action.closest('.actions').after(note);
    }
  }

  const menu = find('#menu');
  const nav = find('#navigation');
  function setMenu(open) {
    nav.classList.toggle('open', open);
    menu.setAttribute('aria-expanded', String(open));
    menu.querySelector('use').setAttribute('href', open ? '#close' : '#bars');
    if (open) nav.querySelector('a').focus({ preventScroll: true });
  }
  menu.addEventListener('click', () => setMenu(!nav.classList.contains('open')));
  document.addEventListener('click', event => {
    if (nav.classList.contains('open') && !menu.contains(event.target)) setMenu(false);
  });
  document.addEventListener('focusin', event => {
    if (nav.classList.contains('open') && !nav.contains(event.target) && !menu.contains(event.target)) setMenu(false);
  });
  document.addEventListener('keydown', event => {
    if (event.key === 'Escape' && nav.classList.contains('open')) {
      setMenu(false);
      menu.focus();
    }
  });

  // The buttons also work with Tab, Enter and Space.
  function choices(selector, change) {
    const buttons = [...all(selector + ' button')];
    buttons.forEach((button, index) => {
      button.addEventListener('click', () => {
        buttons.forEach(item => item.setAttribute('aria-pressed', String(item === button)));
        change(button);
      });
      button.addEventListener('keydown', event => {
        if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
        event.preventDefault();
        const step = event.key === 'ArrowRight' ? 1 : -1;
        const next = buttons[(index + step + buttons.length) % buttons.length];
        next.focus();
        next.click();
      });
    });
  }

  const documents = {
    hwpx: ['서울 정원 산책', 'Garden walk plan'],
    docx: ['운영 안내', 'Event guide'],
    xlsx: ['예산 집행 현황', 'Event budget'],
    pptx: ['서울 정원 산책', 'Garden walk slides'],
    pdf: ['산책 프로그램', 'Walking schedule'],
  };
  const preview = find('.preview');
  const image = preview.querySelector('img');
  function showExample() {
    const format = find('.formats [aria-pressed="true"]').dataset.file;
    const selectedDevice = find('.devices [aria-pressed="true"]');
    const device = selectedDevice.dataset.device;
    const phone = device === 'mobile';
    const name = documents[format][english ? 1 : 0] + '.' + format;
    find('#file-name').textContent = name;
    find('figure').dataset.example = format;
    all('[data-caption]').forEach(el => { el.hidden = el.dataset.caption !== format; });
    preview.classList.toggle('phone', phone);
    preview.href = 'assets/' + format + '-' + device + '.webp';
    image.width = phone ? 780 : 1770;
    image.height = phone ? 1580 : 1110;
    image.alt = english ? name + ' in the OpenDocs ' + device + ' editor'
      : name + ' 파일을 연 OpenDocs ' + selectedDevice.getAttribute('aria-label') + ' 화면';
    if (image.src !== preview.href) image.src = preview.href;
  }
  all('[data-device]').forEach(button => { button.title = button.getAttribute('aria-label'); });
  choices('.formats', showExample);
  choices('.devices', showExample);
  showExample();

  const dialog = find('dialog');
  preview.addEventListener('click', event => {
    if (!dialog.showModal || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
    event.preventDefault();
    const enlarged = dialog.querySelector('img');
    enlarged.alt = image.alt;
    enlarged.src = image.src;
    enlarged.classList.toggle('landscape', !preview.classList.contains('phone'));
    dialog.showModal();
    dialog.scrollTo(0, 0);
  });
  dialog.addEventListener('click', event => {
    if (event.target === dialog) dialog.close();
  });

  choices('.commands', button => {
    const command = button.getAttribute('aria-controls');
    const cli = command === 'cli-code';
    find('#cli-code').hidden = find('#cli-hint').hidden = !cli;
    find('#mcp-code').hidden = find('#mcp-hint').hidden = cli;
    find('#agent .copy').setAttribute('aria-controls', command);
    find('#agent .copy-status').textContent = '';
  });

  all('.copy').forEach(button => {
    const notice = button.closest('.terminal').querySelector('.copy-status');
    let timer;
    button.addEventListener('click', async () => {
      const code = document.getElementById(button.getAttribute('aria-controls'));
      clearTimeout(timer);
      try {
        await navigator.clipboard.writeText(code.textContent);
        notice.textContent = english ? 'Commands copied.' : '명령어를 복사했습니다.';
      } catch {
        window.getSelection().selectAllChildren(code);
        notice.textContent = english ? 'Copy the selected commands manually.' : '선택한 명령어를 직접 복사하세요.';
      }
      timer = setTimeout(() => { notice.textContent = ''; }, 3000);
    });
  });
})();
