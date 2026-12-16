/*
 * Shared site script: MailerLite sign-ups, the Bear Notes form, the footer
 * year and the header shadow.
 *
 * MailerLite: sign-ups post to the same public endpoint a MailerLite embedded
 * form uses. The account and form IDs below are the ones that appear in any
 * embed code; they are not secrets. No API key belongs in this repo.
 */
(function (root) {
    'use strict';

    var doc = root.document;

    var CONFIG = {
        mailerLite: {
            accountId: '2119062',
            // Numeric form IDs, from each form's embed code in MailerLite
            // (the number in the form's action URL). Empty means not connected:
            // the forms show their error message instead of pretending to work.
            forms: {
                healthCheck: '206686733319800151',
                bearNotes: '206688435928302614'
            }
        }
    };

    function post(formId, fields) {
        var ml = CONFIG.mailerLite;
        if (!ml.accountId || !formId) {
            return Promise.reject(new Error('MailerLite form is not connected'));
        }
        var body = new URLSearchParams();
        Object.keys(fields).forEach(function (key) {
            if (fields[key] !== undefined && fields[key] !== null && fields[key] !== '') {
                body.append('fields[' + key + ']', String(fields[key]));
            }
        });
        body.append('ml-submit', '1');
        body.append('anticsrf', 'true');
        body.append('ajax', '1');

        var controller = typeof AbortController === 'function' ? new AbortController() : null;
        var timer = controller ? setTimeout(function () { controller.abort(); }, 15000) : null;
        return fetch('https://assets.mailerlite.com/jsonp/' + ml.accountId + '/forms/' + formId + '/subscribe', {
            method: 'POST',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
            body: body.toString(),
            signal: controller ? controller.signal : undefined
        }).then(function (response) {
            if (timer) { clearTimeout(timer); }
            if (!response.ok) { throw new Error('MailerLite replied ' + response.status); }
            return response.json();
        }).then(function (data) {
            if (!data || data.success !== true) { throw new Error('MailerLite did not accept the sign-up'); }
            return data;
        }, function (error) {
            if (timer) { clearTimeout(timer); }
            throw error;
        });
    }

    // formKey: 'healthCheck' or 'bearNotes'. options.bearNotes: also join Bear Notes
    // (only ever true when the person ticked the box).
    function subscribe(formKey, fields, options) {
        var forms = CONFIG.mailerLite.forms;
        return post(forms[formKey], fields).then(function (data) {
            if (formKey !== 'healthCheck' || !options || !options.bearNotes) { return data; }
            // The results were sent. If the Bear Notes sign-up fails we still report success
            // for the results; the person asked for both, and the first is the one they wait for.
            return post(forms.bearNotes, { name: fields.name, email: fields.email }).then(
                function () { return data; },
                function () { return data; }
            );
        });
    }

    root.CBSite = { subscribe: subscribe, config: CONFIG };

    if (!doc) { return; }

    /* ---------- Bear Notes sign-up ---------- */

    var EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

    Array.prototype.forEach.call(doc.querySelectorAll('form[data-bear-notes]'), function (form) {
        var name = form.querySelector('[name="name"]');
        var email = form.querySelector('[name="email"]');
        var source = form.querySelector('[name="how_did_you_find_us"]'); // homepage only
        var trap = form.querySelector('[name="website"]');
        var button = form.querySelector('button[type="submit"]');
        var message = form.querySelector('.bn-message');
        var label = button.textContent;

        function show(text, success) {
            message.textContent = text;
            message.classList.toggle('is-success', !!success);
            message.hidden = false;
        }

        form.addEventListener('submit', function (event) {
            event.preventDefault();
            if (button.disabled) { return; }
            var nameValue = name.value.trim();
            var emailValue = email.value.trim();
            if (!nameValue) { show('Please add your first name.'); name.focus(); return; }
            if (!EMAIL.test(emailValue)) { show('That email address doesn’t look right. Please check it.'); email.focus(); return; }

            var done = function () {
                form.reset();
                button.disabled = false;
                button.textContent = label;
                show('You’re in. The first one arrives Friday.', true);
            };
            if (trap && trap.value) { done(); return; }

            message.hidden = true;
            button.disabled = true;
            button.textContent = 'Sending…';
            // post() leaves out blank fields, so an unanswered question sends nothing.
            subscribe('bearNotes', {
                name: nameValue,
                email: emailValue,
                how_did_you_find_us: source ? source.value : ''
            }).then(done, function () {
                button.disabled = false;
                button.textContent = label;
                show('That didn’t go through. Try again, or email enquiries@cloudbearconsulting.com.');
            });
        });
    });

    /* ---------- Footer year ---------- */

    Array.prototype.forEach.call(doc.querySelectorAll('[data-year]'), function (node) {
        node.textContent = String(new Date().getFullYear());
    });

    /* ---------- Header shadow on scroll ---------- */

    var header = doc.querySelector('.header');
    if (header) {
        root.addEventListener('scroll', function () {
            header.style.boxShadow = root.pageYOffset > 100 ? '0 2px 20px rgba(0,0,0,0.1)' : 'none';
        }, { passive: true });
    }
})(typeof window !== 'undefined' ? window : globalThis);
