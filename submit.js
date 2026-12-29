// Sends Scribhana form data and attachments through the Google Apps Script bridge.
// The Apps Script web app stores files privately in Drive and emails submission details.
(function () {
  if (typeof SCRIPT_URL === 'undefined' || !SCRIPT_URL) return;

  let bridgeFrame;
  let bridgeReady;
  const pending = new Map();

  function getBridge() {
    if (bridgeReady) return bridgeReady;
    bridgeFrame = document.createElement('iframe');
    bridgeFrame.title = 'Secure form submission';
    bridgeFrame.setAttribute('aria-hidden', 'true');
    bridgeFrame.tabIndex = -1;
    bridgeFrame.style.cssText = 'position:absolute;width:1px;height:1px;opacity:0;pointer-events:none;border:0';
    bridgeReady = new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('The secure upload service did not load.')), 30000);
      window.addEventListener('message', function readyListener(event) {
        if (event.source !== bridgeFrame.contentWindow || !event.data || event.data.type !== 'scribhana-ready') return;
        clearTimeout(timer);
        resolve();
      });
      bridgeFrame.src = SCRIPT_URL + (SCRIPT_URL.includes('?') ? '&' : '?') + 'embed=1';
      document.body.appendChild(bridgeFrame);
    });
    return bridgeReady;
  }

  window.addEventListener('message', function (event) {
    if (!bridgeFrame || event.source !== bridgeFrame.contentWindow || !event.data || event.data.type !== 'scribhana-result') return;
    const task = pending.get(event.data.id);
    if (!task) return;
    pending.delete(event.data.id);
    if (event.data.error) task.reject(new Error(event.data.error));
    else task.resolve(event.data.result);
  });

  function send(payload) {
    return getBridge().then(() => new Promise((resolve, reject) => {
      const id = String(Date.now()) + '-' + Math.random().toString(36).slice(2);
      const timer = setTimeout(() => {
        pending.delete(id);
        reject(new Error('The upload took too long. Please try again.'));
      }, 90000);
      pending.set(id, {
        resolve: result => { clearTimeout(timer); resolve(result); },
        reject: error => { clearTimeout(timer); reject(error); }
      });
      bridgeFrame.contentWindow.postMessage({type: 'scribhana-submit', id: id, payload: payload}, '*');
    }));
  }

  function readFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve({
        name: file.name,
        type: file.type || 'application/octet-stream',
        data: String(reader.result).split(',')[1]
      });
      reader.onerror = () => reject(new Error('Could not read the selected file.'));
      reader.readAsDataURL(file);
    });
  }

  document.querySelectorAll('form.s:not([data-email-submit])').forEach(form => {
    form.addEventListener('submit', async event => {
      event.preventDefault();
      const button = form.querySelector('[type=submit]');
      const status = form.querySelector('[role=status]');
      const value = id => (document.getElementById(id) || {}).value || '';
      const isWriter = !!document.getElementById('wname');
      const prefix = isWriter ? 'w' : 'o';
      button.disabled = true;
      status.textContent = 'Uploading securely to Google Drive…';
      try {
        const input = form.querySelector('input[type=file]');
        const file = input && input.files && input.files[0];
        if (file && file.size > 10 * 1024 * 1024) throw new Error('Please choose a file under 10 MB.');
        const payload = {
          kind: isWriter ? 'writer' : 'order',
          name: value(prefix + 'name'),
          contact: value(prefix + 'contact'),
          college: value('wcollege'),
          workType: value('otype'),
          subject: value('osub'),
          deadline: value('odate'),
          details: value('oreq')
        };
        if (file) payload.file = await readFile(file);
        const result = await send(payload);
        if (!result || !result.ok) throw new Error('The submission could not be saved.');
        form.reset();
        form.dispatchEvent(new Event('input', {bubbles: true}));
        status.textContent = result.emailSent === false
          ? 'Your file was saved to Google Drive, but the email notification could not be sent.'
          : '';
        const dialog = document.getElementById('thanks');
        if (dialog && typeof dialog.showModal === 'function') dialog.showModal();
      } catch (error) {
        status.textContent = error && error.message
          ? error.message + ' Please try again, or email scribhana@gmail.com.'
          : 'Not sent. Please try again, or email scribhana@gmail.com.';
      } finally {
        button.disabled = false;
      }
    });
  });
})();
