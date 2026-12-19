/*
 * Microsoft 365 Health Check: questions, weights, stars and wording.
 * Source of truth is the Health Check PRD, sections 5 to 7.
 * Logic lives in health-check.js. Nothing in this file touches the page.
 */
(function (root) {
    'use strict';

    var DATA = {
        version: 1,

        bookingUrl: 'https://outlook.office.com/book/FreeConsultations@cloudbearconsulting.com/',
        contactEmail: 'enquiries@cloudbearconsulting.com',
        pageUrl: 'https://www.cloudbearconsulting.com/m365-health-check.html',

        intro: 'Answer each question Yes, Not sure or No. Not sure is a fine answer. It usually means it’s worth checking.',

        // Every scored question has the same three answers.
        answers: [
            { points: 2, label: 'Yes' },
            { points: 1, label: 'Not sure' },
            { points: 0, label: 'No' }
        ],

        // About your organization (not scored).
        profile: [
            {
                id: 'P1',
                question: 'How many people use Microsoft 365 at your organization?',
                options: [
                    '1 to 14',
                    '15 to 25',
                    '26 to 50',
                    '51 to 75',
                    'More than 75',
                    'We don’t use Microsoft 365'
                ],
                exitOption: 5
            },
            {
                id: 'P2',
                question: 'What kind of organization is it?',
                options: [
                    'Professional services (accounting, law, engineering, consulting, architecture, insurance or financial advice)',
                    'Non-profit or charity',
                    'Another kind of business'
                ],
                // Short labels sent with an emailed copy (hc_sector).
                shortOptions: [
                    'Professional services',
                    'Non-profit or charity',
                    'Another kind of business'
                ]
            }
        ],

        // Six areas, three questions each. weight 1 to 3. star: a No overrides the area's band.
        areas: [
            {
                name: 'Accounts and admin',
                questions: [
                    {
                        id: 'A1', star: true, weight: 3,
                        title: 'Second sign-in step',
                        question: 'Has anyone checked that everyone is asked for a second step when they sign in, like an app prompt or a code, not just a password?',
                        help: 'This is multi-factor authentication. Microsoft switches it on for newer Microsoft 365 for business accounts through a setting called security defaults, but older or customized setups often have it off or have exceptions.',
                        fix: 'Turn on security defaults, or on Business Premium a Conditional Access policy that requires it for everyone, and check every person has registered.'
                    },
                    {
                        id: 'A2', star: true, weight: 3,
                        title: 'Few, separate admins',
                        question: 'Do only a few named people (two to four) have full admin rights, each using a separate account for admin work only?',
                        help: 'Full admins (Global Administrators) can change anything. Microsoft recommends fewer than five, and admin accounts kept apart from the account used for everyday email.',
                        fix: 'List who has the Global Administrator role, remove anyone who doesn’t need it, and give each admin a separate admin-only account. Admin-only accounts often have no mailbox, so make sure Microsoft’s security alerts reach an inbox someone reads.'
                    },
                    {
                        id: 'A3', star: false, weight: 2,
                        title: 'Security alerts',
                        question: 'If Microsoft spotted a stolen staff password tonight, would a named person in your office get the alert?',
                        help: 'Microsoft emails most security alerts to your admin accounts. If nobody reads those inboxes, nobody is alerted. Some plans can also block sign-ins from places you don’t work, but it has to be set up.',
                        fix: 'On Business Premium, block sign-ins from countries you don’t work in, and send security alerts to someone who reads them.'
                    }
                ]
            },
            {
                name: 'People joining and leaving',
                questions: [
                    {
                        id: 'B1', star: false, weight: 1,
                        title: 'Joiner checklist',
                        question: 'Is there a written checklist for setting up a new person that anyone in the office could follow?',
                        help: 'A checklist means every new person gets the right licence, groups and settings, even when the usual person is away.',
                        fix: 'Write a one-page joiner checklist: account, licence, groups and Teams, device, second sign-in step.'
                    },
                    {
                        id: 'B2', star: true, weight: 3,
                        title: 'Same-day block',
                        question: 'When someone leaves, is their account blocked the same day?',
                        help: 'An account left open after someone leaves is one of the most common ways company data walks out the door.',
                        fix: 'On their last day, block sign-in and sign them out of all sessions, then remove the licence once their files and email are handed over.'
                    },
                    {
                        id: 'B3', star: false, weight: 2,
                        title: 'Leaver files kept',
                        question: 'When someone leaves, can the team still reach their files and email afterwards?',
                        help: 'When an account is deleted, Microsoft keeps that person’s OneDrive for 30 days by default, then 93 more days in a recycle bin, and then it’s gone.',
                        fix: 'Before deleting an account, give a manager access to the OneDrive and turn the mailbox into a shared mailbox or hand it over.'
                    }
                ]
            },
            {
                name: 'Backup and recovery',
                questions: [
                    {
                        id: 'C1', star: false, weight: 2,
                        title: 'Six-month restore',
                        question: 'Could you get back a file that was deleted six months ago?',
                        help: 'Deleted SharePoint and OneDrive files sit in recycle bins for 93 days. After that, without a backup or a retention policy, they’re gone.',
                        fix: 'Check how far back you can restore today, and set up a backup or retention policy that covers what you need.'
                    },
                    {
                        id: 'C2', star: true, weight: 3,
                        title: 'Real backup',
                        question: 'Is your Microsoft 365 email and file data backed up by something beyond Microsoft’s own recycle bins?',
                        help: 'Recycle bins and short retention windows aren’t a backup. Ransomware, a bulk delete or a departing employee can remove data faster than anyone notices.',
                        fix: 'Choose a Microsoft 365 backup that covers email, OneDrive, SharePoint and Teams, and check it runs every day.'
                    },
                    {
                        id: 'C3', star: false, weight: 2,
                        title: 'Tested restore',
                        question: 'Has anyone tested restoring something in the last year?',
                        help: 'A backup nobody has restored from is a hope, not a plan.',
                        fix: 'Restore one file and one email this month, and note how long it took.'
                    }
                ]
            },
            {
                name: 'Devices',
                questions: [
                    {
                        id: 'D1', star: false, weight: 2,
                        title: 'Device list',
                        question: 'Do you know every laptop and phone that can open company email and files?',
                        help: 'Personal phones and old laptops often keep company email long after anyone remembers them.',
                        fix: 'List the company and personal devices that reach work data. On Business Premium, Intune can list them for you.'
                    },
                    {
                        id: 'D2', star: true, weight: 3,
                        title: 'Remote wipe',
                        question: 'Is every company laptop and phone set up in advance so you could remove company data from it today if it went missing?',
                        help: 'If a device goes missing, you want to wipe company data from it without waiting for it to turn up.',
                        fix: 'Enrol company laptops in Intune (included in Business Premium) and protect work apps on phones, so you can wipe company data remotely.'
                    },
                    {
                        id: 'D3', star: false, weight: 2,
                        title: 'Encrypted and updated',
                        question: 'Are company laptops encrypted and updating automatically?',
                        help: 'Encryption (BitLocker on Windows, FileVault on Mac) keeps a stolen laptop’s files unreadable. Automatic updates close known security holes.',
                        fix: 'Turn on encryption and automatic updates on every company laptop, ideally enforced from Intune.'
                    }
                ]
            },
            {
                name: 'Files and sharing',
                questions: [
                    {
                        id: 'E1', star: false, weight: 2,
                        title: 'Files in the cloud',
                        question: 'Do people save work files in OneDrive, SharePoint or Teams rather than only on their own computers?',
                        help: 'Files saved only on a laptop aren’t shared, aren’t backed up and leave with the laptop.',
                        fix: 'Agree where each kind of file lives, and turn on OneDrive’s backup of Desktop and Documents folders.'
                    },
                    {
                        id: 'E2', star: false, weight: 1,
                        title: 'Findable files',
                        question: 'Could a new hire find the main company files without asking anyone?',
                        help: 'If only one person knows where things are, work stalls when they’re away.',
                        fix: 'Set up a simple structure in SharePoint or Teams by team or client, and describe it on one page.'
                    },
                    {
                        id: 'E3', star: false, weight: 2,
                        title: '“Anyone” links',
                        question: 'Do you know which files are shared outside the organization through “anyone with the link”?',
                        help: 'An “anyone” link works for whoever has it, with no sign-in. Forwarded once, it can reach anyone.',
                        fix: 'Review sharing links in SharePoint and OneDrive, and change the default to links for specific people.'
                    }
                ]
            },
            {
                name: 'Licences and records',
                questions: [
                    {
                        id: 'F1', star: false, weight: 1,
                        title: 'Plans by person',
                        question: 'Do you know which Microsoft 365 plan each person has, and why?',
                        help: 'Mixed plans are normal, but each should be a choice. Business Premium includes device management and extra protection that Basic and Standard don’t.',
                        fix: 'Export your licence list from the admin centre and note why each person needs their plan.'
                    },
                    {
                        id: 'F2', star: false, weight: 2,
                        title: 'Leaver licences',
                        question: 'Have you checked in the last six months for licences still assigned to people who have left?',
                        help: 'A licence keeps costing money until someone removes it.',
                        fix: 'In the admin centre, check Active users and Licences, and remove licences from former staff once their data is handed over.'
                    },
                    {
                        id: 'F3', star: false, weight: 2,
                        title: 'Written record',
                        question: 'Is how your Microsoft 365 is set up written down somewhere, not only in one person’s head?',
                        help: 'When the one person who knows is away or leaves, every change becomes guesswork.',
                        fix: 'Start a one-page record: admins, plans, key settings and who to call. Add to it whenever something changes.'
                    }
                ]
            }
        ],

        // Area bands, keyed by band id.
        areaBands: {
            good: { label: 'Good shape', line: 'Looks well looked after', icon: 'tick' },
            look: { label: 'Worth a look', line: 'A gap or two worth checking', icon: 'exclamation' },
            fix: { label: 'Fix this first', line: 'Start here', icon: 'cross' }
        },

        // Overall bands, keyed by band id.
        overallBands: {
            good: {
                label: 'In good shape',
                headline: 'Your Microsoft 365 is in good shape',
                paragraph: 'You’ve covered the basics most small teams miss. Check these settings every few months to keep it that way.'
            },
            gaps: {
                label: 'Some gaps to close',
                headline: 'Your Microsoft 365 has some gaps to close',
                paragraph: 'Most of the basics are there, with a few gaps worth closing. The list below starts with the one that matters most.'
            },
            attention: {
                label: 'Needs attention soon',
                headline: 'Your Microsoft 365 needs attention soon',
                paragraph: 'Several important protections look missing or uncertain. That’s common for teams without an IT department, and many fixes use settings you already pay for.'
            }
        },

        text: {
            allClear: 'Nothing urgent. Keep an eye on new admins, sharing links and leavers.',
            notSureNote: 'You answered Not sure to [n] questions. That’s common, and finding out is a good first step.',
            talkItThrough: 'Want a second opinion? Book a free 20-minute next-step call. Bring these results and I’ll tell you honestly what I’d do first, even if it isn’t hiring me.',
            bookButton: 'Yes, help me pick my next step',
            // Price line by staff count (P1 option index).
            priceLines: [
                'If you’d like me to look properly, the Microsoft 365 Review is $2,500 for up to 25 users, refunded if it isn’t worth it.',
                'If you’d like me to look properly, the Microsoft 365 Review is $2,500 for up to 25 users, refunded if it isn’t worth it.',
                'If you’d like me to look properly, the Microsoft 365 Review is $3,900 for 26 to 50 users, refunded if it isn’t worth it.',
                'If you’d like me to look properly, ask me for a fixed price for the Microsoft 365 Review.',
                'Cloud Bear works best with teams of up to about 75. For a larger organization, book a call and I’ll suggest where to look.'
            ],
            shareNote: 'The link holds your answers, not your name, so you can send it to your owner or manager.',
            smallPrint: 'This check is based on your answers, not a scan of your systems. It points to areas worth checking; it can’t confirm how your Microsoft 365 is actually set up.',
            exitNoM365: 'This check is built for Microsoft 365, so it won’t tell you much yet. If you’re thinking of moving to Microsoft 365, book a free 20-minute next-step call and I’ll tell you what to set up from day one.',
            badLink: 'This results link doesn’t look right',
            form: {
                heading: 'Get your results and the checklist by email',
                intro: 'I’ll send these results and the printable Health Check checklist to your inbox, plus a few short follow-up emails about them. Your results stay on this page either way.',
                bearNotes: 'Also send me Bear Notes: one Microsoft 365 fix a week, Friday mornings. Unsubscribe any time.',
                button: 'Email me my results and the checklist',
                notice: 'I’ll use these details to send your results and a few short follow-up emails about them over the next two weeks. Unsubscribe any time.',
                success: 'Sent. Your results and the checklist should arrive in a few minutes; check your junk folder if they don’t.',
                error: 'That didn’t go through. Your results are still here. Try again, or email enquiries@cloudbearconsulting.com and I’ll send them myself.'
            }
        }
    };

    root.CB_HEALTH_CHECK_DATA = DATA;
})(typeof window !== 'undefined' ? window : globalThis);
