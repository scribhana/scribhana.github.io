// Sends Scribhana form data to the submission endpoint without navigating away.
(function () {
  if (typeof SCRIPT_URL === 'undefined' || !SCRIPT_URL) return;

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
      if (form.dataset.submitting === 'true') return;
      form.dataset.submitting = 'true';
      const button = form.querySelector('[type=submit]');
      const status = form.querySelector('[role=status]');
      const value = id => (document.getElementById(id) || {}).value || '';
      const isWriter = !!document.getElementById('wname');
      const prefix = isWriter ? 'w' : 'o';
      button.disabled = true;
      const originalButtonText = button.textContent;
      button.textContent = 'Preparing…';
      status.textContent = 'Preparing your submission…';

      try {
        const input = form.querySelector('input[type=file]');
        const file = input && input.files && input.files[0];
        if (file && file.size > 10 * 1024 * 1024) {
          throw new Error('Please choose a file under 10 MB.');
        }
        if (file && file.name.length > 50) throw new Error('File name must be 50 characters or fewer.');
        if (file && !/\.(pdf|doc|docx|png|jpe?g|ppt|pptx)$/i.test(file.name)) {
          throw new Error('Only PDF, DOC, DOCX, PNG, JPG, JPEG, PPT and PPTX files are allowed.');
        }
        const submittedName = value(prefix + 'name').trim();
        if (!/^[A-Za-z ]{1,50}$/.test(submittedName)) throw new Error('Name must contain English letters and spaces only (maximum 50 characters).');
        const contactValue = value(prefix + 'contact').trim();
        const isPhone = /^\d{10}$/.test(contactValue);
        const isEmail = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contactValue);
        if (!isPhone && !isEmail) throw new Error('Enter a valid 10-digit Indian phone number or a valid email address.');
        if (!isWriter) {
          const deadline = value('odate');
          const today = new Date(); today.setHours(0,0,0,0);
          const latest = new Date(today); latest.setFullYear(latest.getFullYear()+1);
          const chosen = new Date(deadline + 'T00:00:00');
          if (!deadline || Number.isNaN(chosen.getTime()) || chosen < today || chosen > latest) {
            throw new Error('Deadline must be between today and one year from today.');
          }
        }

        if (!isWriter) {
          const consent = document.getElementById('termsAccepted');
          if (!consent || !consent.checked) throw new Error('Please read and accept the Scribhana Terms & Conditions before requesting a quotation.');
          if (!window.confirm('By continuing, you confirm that you have read and agree to the Scribhana Terms & Conditions. Do you agree?')) {
            status.textContent = 'Submission cancelled. You can review the Terms & Conditions and try again whenever you are ready.';
            return;
          }
        }

        const requestId = (window.crypto && typeof window.crypto.randomUUID === 'function')
          ? window.crypto.randomUUID()
          : 'req_' + Date.now() + '_' + Math.random().toString(36).slice(2);
        const payload = {
          requestId: requestId,
          kind: isWriter ? 'writer' : 'order',
          name: value(prefix + 'name'),
          contact: contactValue,
          college: value('wcollege'),
          workType: value('otype'),
          subject: value('osub'),
          deadline: value('odate'),
          details: value('oreq'),
          website: value(isWriter ? 'wwebsite' : 'owebsite'),
          termsAccepted: !isWriter,
          termsVersion: !isWriter ? '2027-01-15' : ''
        };
        if (file) payload.file = await readFile(file);
        button.textContent = 'Submitting…';
        status.textContent = 'Sending your request…';

        // text/plain is a CORS-safelisted content type, so this avoids a preflight.
        // no-cors intentionally makes the response unreadable, but the POST reaches Apps Script.
        await fetch(SCRIPT_URL, {
          method: 'POST',
          mode: 'no-cors',
          headers: {'Content-Type': 'text/plain;charset=UTF-8'},
          body: JSON.stringify(payload)
        });

        form.reset();
        form.dispatchEvent(new Event('input', {bubbles: true}));
        status.textContent = '';
        const dialog = document.getElementById('thanks');
        if (dialog && typeof dialog.showModal === 'function') dialog.showModal();
      } catch (error) {
        status.textContent = (error && error.message ? error.message : 'Submission failed.') +
          ' Please try again, or email scribhana@gmail.com.';
      } finally {
        button.disabled = false;
        button.textContent = originalButtonText;
        delete form.dataset.submitting;
      }
    });
  });
})();
