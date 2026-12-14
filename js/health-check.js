/*
 * Microsoft 365 Health Check: scoring, flow and results.
 * Wording and weights live in health-check-data.js.
 *
 * Privacy: answers are scored in the browser. Nothing is sent anywhere
 * unless the person submits the email form on the results. Progress is kept
 * in sessionStorage (key cb_hc_v1) so a refresh doesn't lose it. No cookies.
 */
(function (root) {
    'use strict';

    var DATA = root.CB_HEALTH_CHECK_DATA;
    if (!DATA) { return; }

    var STORAGE_KEY = 'cb_hc_v1';
    var QUESTIONS = [];
    DATA.areas.forEach(function (area, areaIndex) {
        area.questions.forEach(function (q, questionIndex) {
            QUESTIONS.push({ q: q, areaIndex: areaIndex, questionIndex: questionIndex, index: QUESTIONS.length });
        });
    });
    var MAX_WEIGHTED = QUESTIONS.reduce(function (sum, item) { return sum + item.q.weight * 2; }, 0);

    /* ------------------------------------------------------------ */
    /* Scoring (PRD section 6). Pure functions, no page access.      */
    /* ------------------------------------------------------------ */

    // answers: 18 numbers, each 2 (Yes), 1 (Not sure) or 0 (No), in question order.
    function score(answers) {
        var areas = DATA.areas.map(function (area, i) {
            return { index: i, name: area.name, score: 0, lost: 0, starNo: false, band: null };
        });
        var weighted = 0;
        var starNos = 0;
        var notSure = 0;
        var gaps = [];

        QUESTIONS.forEach(function (item) {
            var points = answers[item.index];
            var lost = (2 - points) * item.q.weight;
            var area = areas[item.areaIndex];
            area.score += points;
            area.lost += lost;
            weighted += points * item.q.weight;
            if (points === 1) { notSure += 1; }
            if (points === 0 && item.q.star) { area.starNo = true; starNos += 1; }
            if (points < 2) { gaps.push({ item: item, lost: lost }); }
        });

        areas.forEach(function (area) {
            if (area.starNo) { area.band = 'fix'; }
            else if (area.score >= 5) { area.band = 'good'; }
            else if (area.score >= 3) { area.band = 'look'; }
            else { area.band = 'fix'; }
        });

        var overall = Math.round(weighted / MAX_WEIGHTED * 100);
        var band = overall >= 80 ? 'good' : (overall >= 55 ? 'gaps' : 'attention');
        var capped = false;
        if (starNos >= 2) { band = 'attention'; }
        else if (starNos === 1 && band === 'good') { band = 'gaps'; capped = true; }

        // Fix-first area: most weighted points lost; ties go to the earlier area.
        var fixFirst = null;
        areas.forEach(function (area) {
            if (area.lost > 0 && (fixFirst === null || area.lost > fixFirst.lost)) { fixFirst = area; }
        });

        // First three fixes: weighted points lost, then area order, then question order.
        gaps.sort(function (a, b) { return (b.lost - a.lost) || (a.item.index - b.item.index); });
        var fixes = gaps.slice(0, 3).map(function (gap) {
            return { id: gap.item.q.id, title: gap.item.q.title, fix: gap.item.q.fix };
        });

        return {
            overall: overall,
            band: band,
            bandLabel: DATA.overallBands[band].label,
            capped: capped,
            starNos: starNos,
            notSure: notSure,
            fixFirst: fixFirst ? fixFirst.name : null,
            fixes: fixes,
            areas: areas.map(function (area) {
                return { name: area.name, score: area.score, band: area.band, bandLabel: DATA.areaBands[area.band].label };
            })
        };
    }

    // Results link code: P1 option (0 to 5), P2 option (0 to 2), then 18 answers as 2, 1 or 0.
    function encode(p1, p2, answers) {
        return String(p1) + String(p2) + answers.join('');
    }

    function decode(code) {
        if (!/^[0-4][0-2][0-2]{18}$/.test(code || '')) { return null; }
        return {
            p1: Number(code.charAt(0)),
            p2: Number(code.charAt(1)),
            answers: code.slice(2).split('').map(Number)
        };
    }

    // Fields sent with an emailed copy (PRD section 9). No names or emails in here.
    function buildFields(p1, p2, answers, source, today) {
        var result = score(answers);
        var fields = {
            hc_staff: DATA.profile[0].options[p1],
            hc_sector: DATA.profile[1].shortOptions[p2],
            hc_score: String(result.overall),
            hc_band: result.bandLabel,
            hc_fix_first: result.fixFirst || 'None',
            hc_area_summary: result.areas.map(function (area) { return area.name + ' ' + area.score + '/6'; }).join(', '),
            hc_answers: answers.join(''),
            hc_results_url: DATA.pageUrl + '#r=' + encode(p1, p2, answers),
            hc_completed_at: today,
            hc_source: source
        };
        // One field, under 255 characters (PRD section 9): the numbered titles of the
        // first three fixes. The full fixes are on the results page the email links to.
        var titles = result.fixes.slice(0, 3).map(function (fix, i) { return (i + 1) + '. ' + fix.title; });
        fields.hc_actions = titles.length ? titles.join(' ') : DATA.text.allClear;
        return fields;
    }

    var App = {
        score: score,
        encode: encode,
        decode: decode,
        buildFields: buildFields,
        questions: QUESTIONS,
        maxWeighted: MAX_WEIGHTED,
        // Analytics (PRD section 12). Does nothing until a provider is chosen.
        // When one is, forward name and properties here. Never send names,
        // emails or individual answers.
        track: function (name, properties) {}
    };
    root.CBHealthCheck = App;

    /* ------------------------------------------------------------ */
    /* Page. Everything below needs the Health Check page.           */
    /* ------------------------------------------------------------ */

    var doc = root.document;
    var section = doc && doc.getElementById('start');
    var screenEl = doc && doc.getElementById('hc-screen');
    var statusEl = doc && doc.getElementById('hc-status');
    var barEl = doc && doc.getElementById('hc-bar');
    if (!section || !screenEl) { return; }

    var state = freshState();
    var source = readSource();

    function freshState() {
        var answers = [];
        for (var i = 0; i < QUESTIONS.length; i++) { answers.push(null); }
        return { p1: null, p2: null, answers: answers, screen: 'landing', startedAt: null, completeTracked: false };
    }

    function readSource() {
        var match = /[?&]utm_source=([^&#]*)/.exec(root.location.search);
        if (!match) { return 'website'; }
        var value = '';
        try { value = decodeURIComponent(match[1].replace(/\+/g, ' ')); } catch (e) { value = ''; }
        value = value.toLowerCase().replace(/[^a-z0-9_-]/g, '').slice(0, 40);
        return value || 'website';
    }

    function save() {
        try { root.sessionStorage.setItem(STORAGE_KEY, JSON.stringify(state)); } catch (e) { /* private mode: carry on without resume */ }
    }

    function load() {
        try {
            var saved = JSON.parse(root.sessionStorage.getItem(STORAGE_KEY));
            if (!saved || !Array.isArray(saved.answers) || saved.answers.length !== QUESTIONS.length) { return null; }
            return saved;
        } catch (e) { return null; }
    }

    function clearSaved() {
        try { root.sessionStorage.removeItem(STORAGE_KEY); } catch (e) { /* nothing to clear */ }
    }

    function isComplete() {
        return state.p1 !== null && state.p1 !== DATA.profile[0].exitOption && state.p2 !== null &&
            state.answers.every(function (a) { return a === 0 || a === 1 || a === 2; });
    }

    function currentCode() {
        return isComplete() ? encode(state.p1, state.p2, state.answers) : '';
    }

    /* ---------- Small DOM helpers ---------- */

    function el(tag, attrs, children) {
        var node = doc.createElement(tag);
        Object.keys(attrs || {}).forEach(function (key) {
            var value = attrs[key];
            if (value === null || value === undefined || value === false) { return; }
            if (key === 'text') { node.textContent = value; }
            else if (key === 'class') { node.className = value; }
            else if (value === true) { node.setAttribute(key, ''); }
            else { node.setAttribute(key, value); }
        });
        (children || []).forEach(function (child) {
            if (child === null || child === undefined) { return; }
            node.appendChild(typeof child === 'string' ? doc.createTextNode(child) : child);
        });
        return node;
    }

    var ICON_PATHS = {
        tick: ['M20 6L9 17l-5-5'],
        exclamation: ['M12 6v8', 'M12 18h.01'],
        cross: ['M18 6L6 18', 'M6 6l12 12']
    };

    function icon(name) {
        var ns = 'http://www.w3.org/2000/svg';
        var svg = doc.createElementNS(ns, 'svg');
        svg.setAttribute('viewBox', '0 0 24 24');
        svg.setAttribute('fill', 'none');
        svg.setAttribute('stroke', 'currentColor');
        svg.setAttribute('stroke-width', '3');
        svg.setAttribute('stroke-linecap', 'round');
        svg.setAttribute('stroke-linejoin', 'round');
        svg.setAttribute('aria-hidden', 'true');
        svg.setAttribute('focusable', 'false');
        ICON_PATHS[name].forEach(function (d) {
            var path = doc.createElementNS(ns, 'path');
            path.setAttribute('d', d);
            svg.appendChild(path);
        });
        return svg;
    }

    function bookLink(where, className) {
        return el('a', {
            href: DATA.bookingUrl, target: '_blank', rel: 'noopener noreferrer',
            'class': className, 'data-hc-book': where, text: DATA.text.bookButton
        });
    }

    /* ---------- Navigation and history ---------- */

    function urlFor(screen) {
        var base = root.location.pathname + root.location.search;
        return screen === 'results' && currentCode() ? base + '#r=' + currentCode() : base;
    }

    function historyIndex() {
        return (root.history.state && typeof root.history.state.i === 'number') ? root.history.state.i : 0;
    }

    // mode: 'push' adds a history entry (so the browser's back button goes to the
    // previous screen), 'replace' swaps the current one.
    function go(screen, mode) {
        state.screen = screen;
        save();
        var entry = { hc: screen, i: mode === 'push' ? historyIndex() + 1 : historyIndex() };
        try {
            if (mode === 'push') { root.history.pushState(entry, '', urlFor(screen)); }
            else { root.history.replaceState(entry, '', urlFor(screen)); }
        } catch (e) { /* file:// or a locked-down browser: the check still works */ }
        render(true);
    }

    function previousScreen() {
        var s = state.screen;
        if (s === 'profile') { return 'landing'; }
        if (s === 'exit') { return 'profile'; }
        if (s === 'results') { return 'area-5'; }
        if (s.indexOf('area-') === 0) {
            var i = Number(s.slice(5));
            return i === 0 ? 'profile' : 'area-' + (i - 1);
        }
        return 'landing';
    }

    function goBack() {
        if (historyIndex() > 0) { root.history.back(); }
        else { go(previousScreen(), 'replace'); }
    }

    root.addEventListener('popstate', function (event) {
        var screen = event.state && event.state.hc;
        if (!screen) {
            var fromHash = readHash();
            if (fromHash) { startFromHash(fromHash); return; }
            screen = 'landing';
        }
        if (screen === 'results' && !isComplete()) { screen = 'landing'; }
        state.screen = screen;
        save();
        render(true);
    });

    // A results link pasted into a tab that already has the page open.
    root.addEventListener('hashchange', function () {
        var fromHash = readHash();
        if (fromHash && fromHash.code !== currentCode()) { startFromHash(fromHash); }
    });

    function readHash() {
        var hash = root.location.hash || '';
        if (hash.indexOf('#r=') !== 0) { return null; }
        var code = hash.slice(3);
        return { code: code, decoded: decode(code) };
    }

    function startFromHash(fromHash) {
        if (!fromHash.decoded) {
            state = freshState();
            state.screen = 'badlink';
            render(true);
            return;
        }
        var saved = load();
        if (saved && saved.p1 !== null && saved.p2 !== null &&
            encode(saved.p1, saved.p2, saved.answers) === fromHash.code) {
            state = saved;
        } else {
            state = freshState();
            state.p1 = fromHash.decoded.p1;
            state.p2 = fromHash.decoded.p2;
            state.answers = fromHash.decoded.answers;
            state.completeTracked = true; // opening a shared link isn't a new completion
        }
        go('results', 'replace');
    }

    /* ---------- Rendering ---------- */

    function render(moveFocus) {
        var screen = state.screen;
        var active = screen !== 'landing';
        doc.body.classList.toggle('hc-active', active);
        screenEl.textContent = '';

        var step = 0;
        var status = '';
        if (screen === 'profile') { step = 1; status = 'Getting started'; }
        else if (screen.indexOf('area-') === 0) {
            var areaIndex = Number(screen.slice(5));
            step = areaIndex + 2;
            status = 'Area ' + (areaIndex + 1) + ' of ' + DATA.areas.length + ': ' + DATA.areas[areaIndex].name;
        }
        statusEl.textContent = status;
        statusEl.hidden = !status;
        barEl.parentNode.hidden = !status;
        barEl.style.width = Math.round(step / (DATA.areas.length + 2) * 100) + '%';

        if (!active) {
            if (moveFocus) { root.scrollTo(0, 0); }
            return;
        }

        var focusTarget;
        if (screen === 'profile') { focusTarget = renderProfile(); }
        else if (screen === 'exit') { focusTarget = renderExit(); }
        else if (screen === 'badlink') { focusTarget = renderBadLink(); }
        else if (screen === 'results') { focusTarget = renderResults(); }
        else { focusTarget = renderArea(Number(screen.slice(5))); }

        if (moveFocus && focusTarget) {
            section.scrollIntoView({ block: 'start' });
            focusTarget.focus({ preventScroll: true });
        }
    }

    function heading(text) {
        return el('h2', { 'class': 'hc-heading', tabindex: '-1', text: text });
    }

    function radioGroup(id, legendText, options, selected, className) {
        var fieldset = el('fieldset', { 'class': 'hc-q ' + (className || ''), id: 'q-' + id });
        fieldset.appendChild(el('legend', { text: legendText }));
        var list = el('div', { 'class': 'hc-options' });
        options.forEach(function (option) {
            var input = el('input', { type: 'radio', name: id, value: String(option.value), id: id + '-' + option.value });
            if (selected === option.value) { input.checked = true; }
            list.appendChild(el('label', { 'class': 'hc-option', 'for': id + '-' + option.value }, [input, el('span', { text: option.label })]));
        });
        fieldset.appendChild(list);
        fieldset.appendChild(el('p', { 'class': 'hc-error', id: 'err-' + id, hidden: true, text: 'Please choose an answer. Not sure is fine.' }));
        return fieldset;
    }

    function showMissing(fieldset, message) {
        var error = fieldset.querySelector('.hc-error');
        if (message) { error.textContent = message; }
        error.hidden = false;
        fieldset.classList.add('hc-q--missing');
        fieldset.setAttribute('aria-describedby', error.id);
    }

    function clearMissing(fieldset) {
        fieldset.querySelector('.hc-error').hidden = true;
        fieldset.classList.remove('hc-q--missing');
        fieldset.removeAttribute('aria-describedby');
    }

    function navButtons(nextLabel) {
        var back = el('button', { type: 'button', 'class': 'btn hc-btn-quiet', text: 'Back' });
        back.addEventListener('click', goBack);
        return el('div', { 'class': 'hc-nav' }, [back, el('button', { type: 'submit', 'class': 'btn btn-primary', text: nextLabel })]);
    }

    function renderProfile() {
        var h = heading('About your organization');
        var form = el('form', { novalidate: true });
        var groups = DATA.profile.map(function (item, i) {
            var selected = i === 0 ? state.p1 : state.p2;
            var group = radioGroup(item.id, item.question, item.options.map(function (label, value) {
                return { value: value, label: label };
            }), selected, 'hc-q--stacked');
            group.querySelector('.hc-error').textContent = 'Please choose one.';
            group.addEventListener('change', function (event) {
                if (i === 0) { state.p1 = Number(event.target.value); } else { state.p2 = Number(event.target.value); }
                save();
                clearMissing(group);
            });
            form.appendChild(group);
            return group;
        });
        form.appendChild(navButtons('Next'));
        form.addEventListener('submit', function (event) {
            event.preventDefault();
            var exit = state.p1 === DATA.profile[0].exitOption;
            var missing = [];
            if (state.p1 === null) { missing.push(groups[0]); }
            if (state.p2 === null && !exit) { missing.push(groups[1]); }
            if (missing.length) {
                missing.forEach(function (group) { showMissing(group); });
                missing[0].querySelector('input').focus();
                return;
            }
            if (exit) {
                App.track('hc_exit_no_m365', {});
                go('exit', 'push');
                return;
            }
            App.track('hc_profile_done', {
                staff: DATA.profile[0].options[state.p1],
                sector: DATA.profile[1].shortOptions[state.p2]
            });
            go('area-0', 'push');
        });
        screenEl.appendChild(h);
        screenEl.appendChild(form);
        return h;
    }

    function renderArea(areaIndex) {
        var area = DATA.areas[areaIndex];
        var h = heading(area.name);
        var form = el('form', { novalidate: true });
        screenEl.appendChild(h);
        if (areaIndex === 0) { screenEl.appendChild(el('p', { 'class': 'hc-intro', text: DATA.intro })); }

        var groups = [];
        QUESTIONS.filter(function (item) { return item.areaIndex === areaIndex; }).forEach(function (item) {
            var q = item.q;
            var group = radioGroup(q.id, q.question, DATA.answers.map(function (answer) {
                return { value: answer.points, label: answer.label };
            }), state.answers[item.index]);
            group.addEventListener('change', function (event) {
                state.answers[item.index] = Number(event.target.value);
                save();
                clearMissing(group);
            });

            var helpId = 'help-' + q.id;
            var help = el('p', { 'class': 'hc-help', id: helpId, hidden: true, text: q.help });
            var toggle = el('button', { type: 'button', 'class': 'hc-help-toggle', 'aria-expanded': 'false', 'aria-controls': helpId, text: 'What this means' });
            toggle.addEventListener('click', function () {
                var open = toggle.getAttribute('aria-expanded') === 'true';
                toggle.setAttribute('aria-expanded', open ? 'false' : 'true');
                help.hidden = open;
            });
            group.appendChild(toggle);
            group.appendChild(help);
            form.appendChild(group);
            groups.push({ group: group, item: item });
        });

        var last = areaIndex === DATA.areas.length - 1;
        form.appendChild(navButtons(last ? 'See my results' : 'Next'));
        form.addEventListener('submit', function (event) {
            event.preventDefault();
            var missing = groups.filter(function (entry) { return state.answers[entry.item.index] === null; });
            if (missing.length) {
                missing.forEach(function (entry) { showMissing(entry.group); });
                missing[0].group.querySelector('input').focus();
                return;
            }
            App.track('hc_area_done', { area: areaIndex + 1 });
            if (!last) { go('area-' + (areaIndex + 1), 'push'); return; }
            if (!isComplete()) { go('profile', 'push'); return; }
            go('results', 'push');
        });
        screenEl.appendChild(form);
        return h;
    }

    function renderExit() {
        var message = el('p', { 'class': 'hc-exit', tabindex: '-1', text: DATA.text.exitNoM365 });
        var back = el('button', { type: 'button', 'class': 'btn hc-btn-quiet', text: 'Back' });
        back.addEventListener('click', goBack);
        screenEl.appendChild(message);
        screenEl.appendChild(el('div', { 'class': 'hc-nav' }, [back, bookLink('exit', 'btn btn-primary')]));
        return message;
    }

    function renderBadLink() {
        var h = heading(DATA.text.badLink);
        var start = el('button', { type: 'button', 'class': 'btn btn-primary', text: 'Start the Health Check' });
        start.addEventListener('click', function () { startCheck(); });
        screenEl.appendChild(h);
        screenEl.appendChild(el('div', { 'class': 'hc-nav hc-nav--single' }, [start]));
        return h;
    }

    function renderResults() {
        if (!isComplete()) { state.screen = 'landing'; render(false); return null; }
        var result = score(state.answers);
        var band = DATA.overallBands[result.band];
        var text = DATA.text;

        if (!state.completeTracked) {
            state.completeTracked = true;
            save();
            App.track('hc_complete', {
                band: result.bandLabel,
                fix_first: result.fixFirst || 'None',
                staff: DATA.profile[0].options[state.p1],
                minutes: state.startedAt ? Math.max(1, Math.round((Date.now() - state.startedAt) / 60000)) : null
            });
        }

        var wrap = el('div', { 'class': 'hc-results hc-results--' + result.band });

        // 1 to 3: headline, score line, band paragraph.
        var h = heading(band.headline);
        wrap.appendChild(h);
        var scoreLine = 'Overall score: ' + result.overall + ' out of 100.' + (result.fixFirst ? ' Fix first: ' + result.fixFirst + '.' : '');
        wrap.appendChild(el('p', { 'class': 'hc-score-line', text: scoreLine }));
        wrap.appendChild(el('p', { 'class': 'hc-band-text', text: band.paragraph }));
        if (result.notSure >= 6) {
            wrap.appendChild(el('p', { 'class': 'hc-band-text', text: text.notSureNote.replace('[n]', String(result.notSure)) }));
        }

        // 4: email the results and the checklist.
        wrap.appendChild(renderEmailForm());

        // 5: first three fixes.
        wrap.appendChild(el('h3', { text: 'Your first three fixes' }));
        if (result.fixes.length) {
            wrap.appendChild(el('ol', { 'class': 'hc-fixes' }, result.fixes.map(function (fix) {
                return el('li', {}, [el('strong', { text: fix.title + '.' }), ' ' + fix.fix]);
            })));
        } else {
            wrap.appendChild(el('p', { 'class': 'hc-all-clear', text: text.allClear }));
        }

        // 6: six area cards.
        wrap.appendChild(el('h3', { 'class': 'hc-sr-only', text: 'Your six areas' }));
        wrap.appendChild(el('ul', { 'class': 'hc-cards' }, result.areas.map(function (area, areaIndex) {
            var bandInfo = DATA.areaBands[area.band];
            var answersId = 'hc-card-answers-' + areaIndex;
            var answers = el('ul', { 'class': 'hc-card-answers', id: answersId, hidden: true },
                QUESTIONS.filter(function (item) { return item.areaIndex === areaIndex; }).map(function (item) {
                    var points = state.answers[item.index];
                    var label = DATA.answers.filter(function (a) { return a.points === points; })[0].label;
                    return el('li', {}, [item.q.question + ' ', el('strong', { text: label })]);
                }));
            var toggle = el('button', { type: 'button', 'class': 'hc-card-toggle', 'aria-expanded': 'false', 'aria-controls': answersId },
                ['Show answers', el('span', { 'class': 'hc-sr-only', text: ' for ' + area.name })]);
            toggle.addEventListener('click', function () {
                var open = toggle.getAttribute('aria-expanded') === 'true';
                toggle.setAttribute('aria-expanded', open ? 'false' : 'true');
                toggle.firstChild.textContent = open ? 'Show answers' : 'Hide answers';
                answers.hidden = open;
            });
            return el('li', { 'class': 'hc-card hc-card--' + area.band }, [
                el('h4', { text: area.name }),
                el('p', { 'class': 'hc-card-score', text: area.score + ' out of 6' }),
                el('p', { 'class': 'hc-band hc-band--' + area.band }, [icon(bandInfo.icon), el('span', { text: bandInfo.label })]),
                el('p', { 'class': 'hc-card-line', text: bandInfo.line }),
                toggle,
                answers
            ]);
        })));

        // 7 and 8: talk it through, price line.
        wrap.appendChild(el('div', { 'class': 'hc-talk hc-no-print' }, [
            el('h3', { text: 'Talk it through' }),
            el('p', { text: text.talkItThrough }),
            el('p', {}, [bookLink('results', 'btn btn-secondary')]),
            el('p', { 'class': 'hc-price-line', text: text.priceLines[state.p1] })
        ]));

        // 9: share and print.
        var shareStatus = el('p', { 'class': 'hc-share-status', role: 'status' });
        var linkBox = el('input', { type: 'text', readonly: true, 'class': 'hc-share-link', 'aria-label': 'Link to these results', hidden: true });
        var copy = el('button', { type: 'button', 'class': 'btn hc-btn-quiet', text: 'Copy a link to these results' });
        copy.addEventListener('click', function () {
            var link = DATA.pageUrl + '#r=' + currentCode();
            var done = function () { shareStatus.textContent = 'Link copied.'; App.track('hc_share_copy', {}); };
            var manual = function () {
                linkBox.value = link;
                linkBox.hidden = false;
                linkBox.focus();
                linkBox.select();
                shareStatus.textContent = 'Copy the link below.';
            };
            if (root.navigator.clipboard && root.navigator.clipboard.writeText) {
                root.navigator.clipboard.writeText(link).then(done, manual);
            } else { manual(); }
        });
        var print = el('button', { type: 'button', 'class': 'btn hc-btn-quiet', text: 'Print or save as PDF' });
        print.addEventListener('click', function () { App.track('hc_print', {}); root.print(); });
        var restart = el('button', { type: 'button', 'class': 'btn hc-btn-quiet', text: 'Start again' });
        restart.addEventListener('click', function () {
            App.track('hc_restart', {});
            startCheck();
        });
        wrap.appendChild(el('div', { 'class': 'hc-share hc-no-print' }, [
            el('div', { 'class': 'hc-share-buttons' }, [copy, print, restart]),
            el('p', { 'class': 'hc-share-note', text: text.shareNote }),
            shareStatus,
            linkBox
        ]));

        // 10: small print.
        wrap.appendChild(el('p', { 'class': 'hc-small-print', text: text.smallPrint }));

        screenEl.appendChild(wrap);
        return h;
    }

    function renderEmailForm() {
        var f = DATA.text.form;
        var box = el('div', { 'class': 'hc-email hc-no-print' });
        box.appendChild(el('h3', { text: f.heading }));
        box.appendChild(el('p', { 'class': 'hc-email-intro', text: f.intro }));

        var form = el('form', { novalidate: true });
        var name = el('input', { type: 'text', id: 'hc-name', name: 'name', autocomplete: 'given-name', required: true, maxlength: '80' });
        var email = el('input', { type: 'email', id: 'hc-email', name: 'email', autocomplete: 'email', required: true, maxlength: '254', inputmode: 'email' });
        var company = el('input', { type: 'text', id: 'hc-company', name: 'company', autocomplete: 'organization', maxlength: '120' });
        var nameError = el('p', { 'class': 'hc-error', id: 'hc-name-error', hidden: true, text: 'Please add your first name.' });
        var emailError = el('p', { 'class': 'hc-error', id: 'hc-email-error', hidden: true, text: 'That email address doesn’t look right. Please check it.' });
        // Honeypot: hidden from people, tempting to bots. Anything typed here stops the send.
        var trap = el('input', { type: 'text', id: 'hc-website', name: 'website', tabindex: '-1', autocomplete: 'off' });
        var bearNotes = el('input', { type: 'checkbox', id: 'hc-bear-notes', name: 'bear_notes' });
        var button = el('button', { type: 'submit', 'class': 'btn btn-primary', text: f.button });
        var message = el('p', { 'class': 'hc-form-message', role: 'alert', hidden: true });

        form.appendChild(el('div', { 'class': 'hc-field' }, [el('label', { 'for': 'hc-name', text: 'First name' }), name, nameError]));
        form.appendChild(el('div', { 'class': 'hc-field' }, [el('label', { 'for': 'hc-email', text: 'Email' }), email, emailError]));
        form.appendChild(el('div', { 'class': 'hc-field' }, [el('label', { 'for': 'hc-company' }, ['Organization ', el('span', { 'class': 'hc-optional', text: '(optional)' })]), company]));
        form.appendChild(el('div', { 'class': 'hc-trap', 'aria-hidden': 'true' }, [el('label', { 'for': 'hc-website', text: 'Leave this empty' }), trap]));
        form.appendChild(el('div', { 'class': 'hc-check' }, [bearNotes, el('label', { 'for': 'hc-bear-notes', text: f.bearNotes })]));
        form.appendChild(button);
        form.appendChild(el('p', { 'class': 'hc-notice' }, [f.notice + ' See the ', el('a', { href: 'privacy.html', text: 'privacy policy' }), '.']));
        form.appendChild(message);

        function setInvalid(input, error, invalid) {
            error.hidden = !invalid;
            if (invalid) { input.setAttribute('aria-invalid', 'true'); input.setAttribute('aria-describedby', error.id); }
            else { input.removeAttribute('aria-invalid'); input.removeAttribute('aria-describedby'); }
        }

        form.addEventListener('submit', function (event) {
            event.preventDefault();
            if (button.disabled) { return; }
            var nameValue = name.value.trim();
            var emailValue = email.value.trim();
            var nameBad = !nameValue;
            var emailBad = !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(emailValue);
            setInvalid(name, nameError, nameBad);
            setInvalid(email, emailError, emailBad);
            message.hidden = true;
            if (nameBad) { name.focus(); return; }
            if (emailBad) { email.focus(); return; }

            var showSuccess = function () {
                box.textContent = '';
                box.appendChild(el('h3', { text: f.heading }));
                var done = el('p', { 'class': 'hc-form-success', role: 'status', tabindex: '-1', text: f.success });
                box.appendChild(done);
                done.focus({ preventScroll: true });
            };
            if (trap.value) { showSuccess(); return; }

            var fields = buildFields(state.p1, state.p2, state.answers, source, localDate());
            fields.name = nameValue;
            fields.email = emailValue;
            fields.company = company.value.trim();
            var wantsBearNotes = bearNotes.checked;

            button.disabled = true;
            button.textContent = 'Sending…';
            var send = root.CBSite && root.CBSite.subscribe
                ? root.CBSite.subscribe('healthCheck', fields, { bearNotes: wantsBearNotes })
                : Promise.reject(new Error('Email sending is not set up'));
            send.then(function () {
                App.track('hc_email_submit', { bear_notes: wantsBearNotes ? 'yes' : 'no' });
                showSuccess();
            }, function () {
                App.track('hc_email_error', {});
                button.disabled = false;
                button.textContent = f.button;
                message.textContent = f.error;
                message.hidden = false;
            });
        });

        box.appendChild(form);
        return box;
    }

    function localDate() {
        var d = new Date();
        var pad = function (n) { return (n < 10 ? '0' : '') + n; };
        return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    }

    /* ---------- Start-up ---------- */

    function startCheck() {
        clearSaved();
        state = freshState();
        state.startedAt = Date.now();
        go('profile', 'push');
    }

    doc.addEventListener('click', function (event) {
        var target = event.target.closest ? event.target.closest('[data-hc-start], [data-hc-book]') : null;
        if (!target) { return; }
        if (target.hasAttribute('data-hc-book')) {
            App.track('hc_book_click', { where: target.getAttribute('data-hc-book') });
            return;
        }
        event.preventDefault();
        App.track('hc_start', { source: source });
        // Carry on where they left off if they'd already started in this tab.
        var saved = load();
        if (saved && saved.screen && saved.screen !== 'landing' && saved.screen !== 'badlink') {
            state = saved;
            if (state.screen === 'results' && !isComplete()) { state.screen = 'profile'; }
            go(state.screen, 'push');
        } else {
            startCheck();
        }
    });

    function init() {
        App.track('hc_view', { source: source });
        var fromHash = readHash();
        if (fromHash) { startFromHash(fromHash); return; }
        var saved = load();
        var historyScreen = root.history.state && root.history.state.hc;
        if (saved && historyScreen && historyScreen !== 'landing') {
            // A refresh partway through: reopen at the same screen with answers kept.
            state = saved;
            if (state.screen === 'results' && !isComplete()) { state.screen = 'profile'; }
            go(state.screen, 'replace');
            return;
        }
        if (root.location.hash === '#start') {
            if (saved && saved.screen && saved.screen !== 'landing' && saved.screen !== 'badlink') {
                state = saved;
                go(state.screen, 'replace');
            } else {
                clearSaved();
                state = freshState();
                state.startedAt = Date.now();
                App.track('hc_start', { source: source });
                go('profile', 'replace');
            }
            return;
        }
        render(false);
    }

    init();
})(typeof window !== 'undefined' ? window : globalThis);
