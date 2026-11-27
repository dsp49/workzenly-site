/* Sends any <form data-lead="signup|demo"> to /api/lead and shows the result in place. */
(() => {
  const params = new URLSearchParams(location.search);

  document.querySelectorAll('form[data-lead]').forEach((form) => {
    const plan = params.get('plan');
    if (plan && form.plan) {
      const opt = [...form.plan.options].find((o) => o.value === plan);
      if (opt) form.plan.value = plan;
    }

    const status = form.querySelector('.dialog__status');
    const btn = form.querySelector('button[type="submit"]');
    const label = btn.textContent;
    const say = (msg, isError) => {
      if (!status) return;
      status.textContent = msg;
      status.classList.toggle('is-error', !!isError);
    };

    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!form.reportValidity()) return;
      const data = Object.fromEntries(new FormData(form));
      data.type = form.dataset.lead;
      data.page = location.pathname;

      btn.disabled = true;
      btn.textContent = 'Sending…';
      say('');
      try {
        const res = await fetch('/api/lead', {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify(data),
        });
        const out = await res.json().catch(() => ({}));
        if (!res.ok || !out.ok) throw new Error(out.error || 'Something went wrong.');
        form.innerHTML = '';
        const done = document.createElement('div');
        done.className = 'dialog__done';
        done.setAttribute('role', 'status');
        done.innerHTML = data.type === 'signup'
          ? '<p class="dialog__title">You are on the list</p><p>Thanks, ' + escapeHtml(data.name.split(' ')[0]) + '. We will email <b>' + escapeHtml(data.email) + '</b> to set up your Workzenly workspace.</p>'
          : '<p class="dialog__title">Demo request received</p><p>Thanks, ' + escapeHtml(data.name.split(' ')[0]) + '. We will email <b>' + escapeHtml(data.email) + '</b> to pick a time for your demo.</p>';
        form.appendChild(done);
      } catch (err) {
        btn.disabled = false;
        btn.textContent = label;
        say(err.message + ' You can also email info@workzenly.com.', true);
      }
    });
  });

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }
})();
