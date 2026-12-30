// Confirm Apps Script POST results through the request-specific JSONP status endpoint.
window.waitForScribhanaStatus = function(requestId, endpoint) {
  const base = endpoint || 'https://script.google.com/macros/s/AKfycbzcTMDY342QlWLLrGN0O3Xmcc3X44xttQRqc9fI04aSnYhSejFa52n2CjuLgjtXqdUMOw/exec';
  const statusUrl = base + '?api=submission-status&requestId=' + encodeURIComponent(requestId);
  const deadline = Date.now() + 30000;
  return new Promise((resolve, reject) => {
    const poll = () => {
      if (Date.now() >= deadline) {
        reject(new Error('Your request was sent, but Scribhana could not confirm its receipt yet. Please do not submit it again immediately. Contact scribhana@gmail.com with your name and contact details.'));
        return;
      }
      const callback = 'scribhanaStatus_' + Date.now() + '_' + Math.random().toString(36).slice(2);
      const script = document.createElement('script');
      let finished = false;
      let timer;
      const cleanup = () => {
        if (finished) return;
        finished = true;
        clearTimeout(timer);
        script.remove();
        try { delete window[callback]; } catch (e) { window[callback] = undefined; }
      };
      window[callback] = result => {
        cleanup();
        if (result && result.state === 'complete' && result.ok) resolve(result);
        else if (result && result.state === 'error') reject(new Error(result.error || 'Scribhana could not accept this request.'));
        else setTimeout(poll, 900);
      };
      script.onerror = () => { cleanup(); setTimeout(poll, 900); };
      script.src = statusUrl + '&callback=' + callback;
      timer = setTimeout(() => { cleanup(); setTimeout(poll, 900); }, 5000);
      document.head.appendChild(script);
    };
    poll();
  });
};
