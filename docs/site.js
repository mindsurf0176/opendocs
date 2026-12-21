(() => {
  const find = (selector) => document.querySelector(selector);
  const all = (selector) => document.querySelectorAll(selector);
  const url = new URL(location.href);
  const langParam = url.searchParams.get('lang');
  const english = document.documentElement.lang === 'en' || location.pathname.includes('/en/');
  const assetBase = document.documentElement.dataset.assetBase || '';
  const switcher = find('#language');

  // Redirect legacy ?lang= bookmarks to the static canonical KO/EN URLs over HTTP(S).
  if (location.protocol.startsWith('http')) {
    if (!english && langParam === 'en') {
      location.replace('en/' + location.hash);
      return;
    }
    if (english && langParam === 'ko') {
      location.replace('../' + location.hash);
      return;
    }
  }

  try {
    localStorage.setItem('opendocs-lang', english ? 'en' : 'ko');
  } catch { /* Storage may be disabled. The URL still works. */ }

  if (switcher) {
    switcher.href = (english ? '../' : 'en/') + location.hash;
    window.addEventListener('hashchange', () => {
      switcher.href = (english ? '../' : 'en/') + location.hash;
    });
  }

  // Only offer a direct download for a matching desktop or iPhone/iPad.
  // Keep the full list for ambiguous platforms.
  function platformPackage() {
    const agent = navigator.userAgent;
    if (/iPhone|iPad|iPod/i.test(agent) || (/Macintosh/i.test(agent) && navigator.maxTouchPoints > 1)) {
      return { link: find('#ios'), label: 'App Store', isWindows: false };
    }
    if (navigator.userAgentData?.mobile || /Android|Mobile\/|CrOS/i.test(agent)) return;
    if (/Mac/.test(navigator.platform) && navigator.maxTouchPoints < 2) {
      return { link: find('#mac'), label: 'macOS', isWindows: false };
    }
    if (/Win/.test(navigator.platform) && /Win64|WOW64|x86_64/.test(agent)) {
      return { link: find('#windows'), label: 'Windows', isWindows: true };
    }
    if (/Linux x86_64/.test(navigator.platform)) {
      return { link: find('#linux'), label: 'Linux', isWindows: false };
    }
  }
  const picked = platformPackage();
  if (picked?.link) {
    const action = find('#get-app');
    action.href = picked.link.href;
    action.querySelector('span').textContent = picked.label === 'App Store'
      ? (english ? 'Get on App Store' : 'App Store에서 받기')
      : picked.label + (english ? ' download' : '용 다운로드');
    if (picked.isWindows) {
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
    const src = assetBase + 'assets/' + format + '-' + device + '.webp';
    find('#file-name').textContent = name;
    find('figure').dataset.example = format;
    all('[data-caption]').forEach(el => { el.hidden = el.dataset.caption !== format; });
    preview.classList.toggle('phone', phone);
    preview.href = src;
    image.width = phone ? 780 : 1770;
    image.height = phone ? 1580 : 1110;
    image.alt = english ? name + ' in the OpenDocs ' + device + ' editor'
      : name + ' 파일을 연 OpenDocs ' + selectedDevice.getAttribute('aria-label') + ' 화면';
    if (image.getAttribute('src') !== src) image.src = src;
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
