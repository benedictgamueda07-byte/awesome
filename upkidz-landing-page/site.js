/* Shared code for every page. You normally don't need to edit this file. */
{
  const S = window.SITE || {};

  // --- Meta Pixel ---------------------------------------------------------
  if (S.PIXEL_ID) {
    !function(f,b,e,v,n,t,s){if(f.fbq)return;n=f.fbq=function(){n.callMethod?
    n.callMethod.apply(n,arguments):n.queue.push(arguments)};if(!f._fbq)f._fbq=n;
    n.push=n;n.loaded=!0;n.version='2.0';n.queue=[];t=b.createElement(e);t.async=!0;
    t.src=v;s=b.getElementsByTagName(e)[0];s.parentNode.insertBefore(t,s)}(window,
    document,'script','https://connect.facebook.net/en_US/fbevents.js');
    fbq('init', S.PIXEL_ID);
    fbq('track', 'PageView');
    // A page can ask for an extra event: <body data-pixel-event="Lead">
    const ev = document.body.dataset.pixelEvent;
    if (ev) fbq('track', ev);
  }
  const track = (name, data) => { try { window.fbq && fbq('track', name, data || {}); } catch (e) {} };

  // --- Sample notice --------------------------------------------------------
  if (S.SHOW_SAMPLE_NOTICE) {
    const n = document.createElement('div');
    n.className = 'notice';
    n.textContent = 'Preview: some details are still to be confirmed. Set SHOW_SAMPLE_NOTICE to false in config.js before going live.';
    document.body.prepend(n);
  }

  // --- Messenger bubble -----------------------------------------------------
  if (S.MESSENGER_URL) {
    const a = document.createElement('a');
    a.className = 'chat';
    a.href = S.MESSENGER_URL;
    a.target = '_blank';
    a.rel = 'noopener';
    a.setAttribute('aria-label', 'Message us on Messenger');
    a.innerHTML = '<svg width="30" height="30" viewBox="0 0 24 24" fill="#fff"><path d="M12 2C6.4 2 2 6.1 2 11.3c0 2.9 1.4 5.5 3.7 7.2V22l3.4-1.9c.9.3 1.9.4 2.9.4 5.6 0 10-4.1 10-9.2S17.6 2 12 2zm1 12.4-2.5-2.7-5 2.7 5.5-5.8 2.6 2.7 4.9-2.7-5.5 5.8z"/></svg>';
    a.addEventListener('click', () => track('Contact'));
    document.body.append(a);
  }

  // --- Next-step link on thank-you page -------------------------------------
  const next = document.getElementById('next');
  if (next) {
    if (S.NEXT_STEP_URL) next.href = S.NEXT_STEP_URL; else next.hidden = true;
  }

  // --- Enrollment form ------------------------------------------------------
  const form = document.getElementById('enroll');
  if (form) {
    // Keep ad tracking info (utm_source, utm_campaign, fbclid…) with each sign-up
    const q = new URLSearchParams(location.search);
    for (const k of ['utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'fbclid']) {
      const el = form.elements[k];
      if (el) el.value = q.get(k) || '';
    }
    // Pre-select a batch when a "Choose this batch" button is clicked
    document.querySelectorAll('[data-batch]').forEach(b => b.addEventListener('click', () => {
      form.elements.batch.value = b.dataset.batch;
    }));

    let started = false;
    form.addEventListener('input', () => {
      if (!started) { started = true; track('InitiateCheckout'); }
    });

    form.addEventListener('submit', async e => {
      e.preventDefault();
      const err = document.getElementById('err');
      const btn = form.querySelector('button[type=submit]');
      err.textContent = '';
      // Check every required field, top to bottom
      for (const f of form.querySelectorAll('[required]')) {
        const empty = f.type === 'checkbox' ? !f.checked : !f.value.trim();
        if (empty) {
          err.textContent = f.type === 'checkbox' ? 'Please tick the agreement box.'
            : (f.tagName === 'SELECT' ? 'Please choose ' : 'Please fill in ') + (f.dataset.label || 'this field') + '.';
          f.focus(); return;
        }
      }
      if (form.elements.birthday && !form.elements.birthday.value) { err.textContent = 'Please check your child\'s birthday.'; document.getElementById('bd_d').focus(); return; }
      const phone = form.elements.phone.value.replace(/[^\d+]/g, '');
      if (phone.length < 10) { err.textContent = 'Please enter a valid contact number.'; form.elements.phone.focus(); return; }
      if (form.elements.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(form.elements.email.value.trim())) {
        err.textContent = 'Please enter a valid email address.'; form.elements.email.focus(); return;
      }

      const body = new URLSearchParams(new FormData(form));

      body.set('submitted_at', new Date().toLocaleString());
      btn.disabled = true;
      btn.textContent = 'Sending…';
      try {
        if (S.FORM_ENDPOINT) {
          // no-cors lets this work with Google Apps Script; Formspree also accepts it.
          await fetch(S.FORM_ENDPOINT, { method: 'POST', mode: 'no-cors', body });
        }
        try {
          sessionStorage.setItem('enrollee', (form.elements.parent_name || form.elements.name).value.trim().split(' ')[0]);
          const v = k => (form.elements[k] ? form.elements[k].value.trim() : '');
          sessionStorage.setItem('reg', JSON.stringify({ child: v('student_name'), program: v('program'), branch: v('branch'), parent: v('parent_name') }));
        } catch (x) {}
        location.href = 'thank-you.html';
      } catch (x) {
        err.textContent = 'Something went wrong. Please check your connection and try again, or message us.';
        btn.disabled = false;
        btn.textContent = 'Continue to payment →';
      }
    });
  }

  // --- Greet by first name on thank-you page --------------------------------
  const hi = document.getElementById('hi');
  if (hi && !hi.dataset.keep) {
    let n = '';
    try { n = sessionStorage.getItem('enrollee') || ''; } catch (x) {}
    if (n) hi.textContent = 'Thank you, ' + n + '!';
  }
}
