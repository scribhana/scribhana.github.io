// Sends Scribhana form data to the submission endpoint without navigating away.
(function () {
  if (typeof SCRIPT_URL === 'undefined' || !SCRIPT_URL) return;

  function readSubmissionStatus(requestId) {
    const endpoint = SCRIPT_URL + '?api=submission-status&requestId=' + encodeURIComponent(requestId);
    const deadline = Date.now() + 30000;
    return new Promise((resolve, reject) => {
      const poll = () => {
        if (Date.now() >= deadline) {
          reject(new Error('Your request was sent, but Scribhana could not confirm its receipt yet. Please do not submit it again immediately. Check your email or contact scribhana@gmail.com with your name and contact details.'));
          return;
        }
        const callback = 'scribhanaStatus_' + Date.now() + '_' + Math.random().toString(36).slice(2);
        const script = document.createElement('script');
        let finished = false;
        const cleanup = () => {
          if (finished) return;
          finished = true;
          clearTimeout(timer);
          script.remove();
          try { delete window[callback]; } catch (e) { window[callback] = undefined; }
        };
        window[callback] = result => {
          cleanup();
          if (result && result.state === 'complete' && result.ok) {
            resolve(result);
          } else if (result && result.state === 'error') {
            reject(new Error(result.error || 'Scribhana could not accept this submission. Please check the details and try again.'));
          } else {
            setTimeout(poll, 900);
          }
        };
        script.onerror = () => { cleanup(); setTimeout(poll, 900); };
        script.src = endpoint + '&callback=' + callback;
        const timer = setTimeout(() => { cleanup(); setTimeout(poll, 900); }, 5000);
        document.head.appendChild(script);
      };
      poll();
    });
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

        const privacyConsent = document.getElementById('privacyConsent');
        if (!privacyConsent || !privacyConsent.checked) throw new Error('Please read the Privacy Policy and provide consent before submitting.');

        if (!isWriter) {
          const consent = document.getElementById('termsAccepted');
          if (!consent || !consent.checked) throw new Error('Please read and accept the Scribhana Terms & Conditions before requesting a quotation.');
          if (!window.confirm('By continuing, you confirm that you have read and agree to the Scribhana Terms & Conditions, version 2027-01-15. This submits a request for quotation, not a confirmed order. Do you agree?')) {
            status.textContent = 'Submission cancelled. You can review the Terms & Conditions and try again whenever you are ready.';
            return;
          }
        }

        if (isWriter) {
          const role = value('wrole');
          if (!['Writer','Tutor'].includes(role)) throw new Error('Please choose whether you are applying as a writer or tutor.');
          if (role === 'Tutor' && !value('wtutorinfo').trim()) throw new Error('Please tell us which subjects you can teach and about your relevant experience.');
          if (role === 'Writer' && (!file || !file.name)) throw new Error('Please upload a handwriting sample for your writer application.');
        }

        const requestId = (window.crypto && typeof window.crypto.randomUUID === 'function')
          ? window.crypto.randomUUID()
          : 'req_' + Date.now() + '_' + Math.random().toString(36).slice(2);
        const serviceDetails = !isWriter
          ? [...form.querySelectorAll('#serviceFields [data-extra]')]
              .map(field => {
                const answer = String(field.value || '').trim();
                return answer ? field.dataset.extra + ': ' + answer : '';
              })
              .filter(Boolean)
          : [];
        const fullDetails = isWriter
          ? value('wtutorinfo')
          : [value('oreq').trim(), ...serviceDetails].filter(Boolean).join('\n\n');
        const payload = {
          requestId: requestId,
          kind: isWriter ? 'writer' : 'order',
          name: value(prefix + 'name'),
          contact: contactValue,
          college: value('wcollege'),
          location: value('wlocation'),
          workType: isWriter ? value('wrole') : value('otype'),
          subject: value('osub'),
          deadline: value('odate'),
          details: fullDetails,
          website: value(isWriter ? 'wwebsite' : 'owebsite'),
          termsAccepted: !isWriter,
          termsVersion: !isWriter ? '2027-01-15' : '',
          privacyConsent: true,
          privacyNoticeVersion: '2027-01-15'
        };
        if (file) payload.file = await readFile(file);
        button.textContent = 'Submitting…';
        status.textContent = 'Sending your request…';

        // Apps Script's cross-origin POST response is opaque, so confirm the
        // result through a short-lived, request-specific JSONP status endpoint.
        await fetch(SCRIPT_URL, {
          method: 'POST',
          mode: 'no-cors',
          headers: {'Content-Type': 'text/plain;charset=UTF-8'},
          body: JSON.stringify(payload)
        });
        const confirmed = await readSubmissionStatus(requestId);

        form.reset();
        form.dispatchEvent(new Event('input', {bubbles: true}));
        status.textContent = confirmed.orderId ? 'Submission received. Your Order ID is ' + confirmed.orderId + '.' : 'Submission received successfully.';
        const dialog = document.getElementById('thanks');
        if (dialog && confirmed.orderId) {
          const message = dialog.querySelector('p');
          if (message) message.textContent = 'Your request has been received. Your Order ID is ' + confirmed.orderId + '. Keep this reference handy when contacting Scribhana.';
        }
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
