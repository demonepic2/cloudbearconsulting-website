/*
 * Health Check tests. Used by health-check.test.html in a browser, and can be
 * run from the site folder with:  node tests/health-check.tests.js
 */
(function (root) {
    'use strict';

    function runHealthCheckTests(App, DATA) {
        var results = [];
        var ids = App.questions.map(function (item) { return item.q.id; });

        function answersWith(base, overrides) {
            return ids.map(function (id) {
                return Object.prototype.hasOwnProperty.call(overrides || {}, id) ? overrides[id] : base;
            });
        }

        function check(name, expected, got) {
            results.push({ name: name, expected: String(expected), got: String(got), pass: String(expected) === String(got) });
        }

        function describe(result) {
            return [
                result.overall,
                result.bandLabel,
                result.fixFirst || 'None',
                result.areas.map(function (area) { return area.bandLabel; }).join(' / ')
            ].join(' | ');
        }

        var areaNames = DATA.areas.map(function (area) { return area.name; });
        function bands(fixAreas, otherBand) {
            return areaNames.map(function (name) {
                return fixAreas.indexOf(name) !== -1 ? 'Fix this first' : otherBand;
            }).join(' / ');
        }

        // The five cases from PRD section 6.
        check('All Yes',
            '100 | In good shape | None | ' + bands([], 'Good shape'),
            describe(App.score(answersWith(2))));
        check('All Not sure',
            '50 | Needs attention soon | Accounts and admin | ' + bands([], 'Worth a look'),
            describe(App.score(answersWith(1))));
        check('All No',
            '0 | Needs attention soon | Accounts and admin | ' + bands(areaNames, 'Good shape'),
            describe(App.score(answersWith(0))));
        check('All Yes except A1 No',
            '92 | Some gaps to close | Accounts and admin | ' + bands(['Accounts and admin'], 'Good shape'),
            describe(App.score(answersWith(2, { A1: 0 }))));
        check('All Yes except B2 No and C2 No',
            '84 | Needs attention soon | People joining and leaving | ' + bands(['People joining and leaving', 'Backup and recovery'], 'Good shape'),
            describe(App.score(answersWith(2, { B2: 0, C2: 0 }))));

        // Supporting checks.
        check('Maximum weighted score is 76', 76, App.maxWeighted);
        check('18 questions, five starred',
            '18 questions, 5 stars',
            ids.length + ' questions, ' + App.questions.filter(function (item) { return item.q.star; }).length + ' stars');
        check('A1 No caps the band (flag set)', true, App.score(answersWith(2, { A1: 0 })).capped);
        check('First three fixes: weighted loss, then area, then question order',
            'A1, A3, B3',
            App.score(answersWith(2, { C1: 0, B3: 0, A3: 0, A1: 0, F1: 0 })).fixes.map(function (f) { return f.id; }).join(', '));
        check('Fix first matches the first fix, even when another area lost more points',
            'Accounts and admin | Second sign-in step',
            (function (r) { return r.fixFirst + ' | ' + r.fixes[0].title; })(App.score(answersWith(2, { A1: 0, C1: 0, C2: 1, C3: 0 }))));
        check('All Yes has no fixes', 0, App.score(answersWith(2)).fixes.length);
        check('Not sure count', 7, App.score(answersWith(2, { A1: 1, A2: 1, A3: 1, B1: 1, B2: 1, B3: 1, C1: 1 })).notSure);

        // Results link.
        var example = '10222122011122221012';
        var decoded = App.decode(example);
        check('Results link: PRD example decodes and encodes back',
            example,
            decoded ? App.encode(decoded.p1, decoded.p2, decoded.answers) : 'did not decode');
        check('Results link: wrong length rejected', null, App.decode('1022212201112222101'));
        check('Results link: bad digit rejected', null, App.decode('10222122011122221013'));
        check('Results link: "We don\'t use Microsoft 365" rejected', null, App.decode('50222122011122221012'));
        check('Results link: letters rejected', null, App.decode('1022212201112222101x'));

        // Emailed fields.
        var fields = App.buildFields(1, 0, answersWith(0), 'linkedin', '2026-12-14');
        var tooLong = Object.keys(fields).filter(function (key) { return fields[key].length > 255; });
        check('Emailed fields: every value fits in 255 characters (worst case, all No)', 'none too long', tooLong.length ? tooLong.join(', ') : 'none too long');
        check('Emailed fields: answers are 18 digits', true, /^[0-2]{18}$/.test(fields.hc_answers));
        check('Emailed fields: results link', DATA.pageUrl + '#r=10000000000000000000', fields.hc_results_url);
        check('Emailed fields: area summary',
            'Accounts and admin 0/6, People joining and leaving 0/6, Backup and recovery 0/6, Devices 0/6, Files and sharing 0/6, Licences and records 0/6',
            fields.hc_area_summary);
        check('Emailed fields: first three fixes in one field', '1. Second sign-in step 2. Few, separate admins 3. Same-day block', fields.hc_actions);
        check('Emailed fields: all Yes sends the all-clear line', DATA.text.allClear, App.buildFields(1, 0, answersWith(2), 'website', '2026-12-14').hc_actions);

        return results;
    }

    root.runHealthCheckTests = runHealthCheckTests;

    // Node: load the data and logic, run, print, and exit non-zero on failure.
    if (typeof module !== 'undefined' && module.exports && typeof require === 'function' && require.main === module) {
        require('../js/health-check-data.js');
        require('../js/health-check.js');
        var results = runHealthCheckTests(globalThis.CBHealthCheck, globalThis.CB_HEALTH_CHECK_DATA);
        var failed = results.filter(function (r) { return !r.pass; });
        results.forEach(function (r) {
            console.log((r.pass ? 'PASS  ' : 'FAIL  ') + r.name + (r.pass ? '' : '\n      expected: ' + r.expected + '\n      got:      ' + r.got));
        });
        console.log('\n' + (failed.length ? failed.length + ' of ' + results.length + ' failed' : 'All ' + results.length + ' passed'));
        process.exit(failed.length ? 1 : 0);
    }
})(typeof window !== 'undefined' ? window : globalThis);
