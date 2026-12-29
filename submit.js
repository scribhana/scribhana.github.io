// Sends the order / writer forms to your Google Sheet. Does nothing until config.js has a URL.
if (SCRIPT_URL) document.querySelectorAll('form.s:not([data-email-submit])').forEach(f => f.addEventListener('submit', async e => {
  e.preventDefault();
  const btn = f.querySelector('[type=submit]'), msg = f.querySelector('[role=status]');
  const val = id => (document.getElementById(id) || {}).value || '';
  const writer = !!document.getElementById('wname'), p = writer ? 'w' : 'o';
  btn.disabled = true; msg.textContent = 'Sending…';
  try {
    const file = f.querySelector('[type=file]').files[0];
    const data = { action: 'submit', kind: writer ? 'writer' : 'order', name: val(p + 'name'), contact: val(p + 'contact'),
      type: val('otype'), subject: val('osub'), deadline: val('odate'), details: val('oreq'), college: val('wcollege') };
    if (file) data.file = { name: file.name, type: file.type, data: await new Promise((ok, no) => {
      const r = new FileReader(); r.onload = () => ok(r.result.split(',')[1]); r.onerror = no; r.readAsDataURL(file); }) };
    const res = await (await fetch(SCRIPT_URL, { method: 'POST', body: JSON.stringify(data) })).json();
    if (!res.ok) throw 0;
    f.reset(); f.dispatchEvent(new Event('input')); msg.textContent = '';
    document.getElementById('thanks').showModal();
  } catch (err) { msg.textContent = 'Not sent. Check your connection and try again, or email scribhana@gmail.com.'; }
  try { sessionStorage.removeItem('sent'); } catch (err) {}
  btn.disabled = false;
}));
