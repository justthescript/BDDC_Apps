/**
 * BDDC: Small & Other Animal Adoption Application, email backend
 * ----------------------------------------------------------------
 * The form lives on GitHub Pages (other-application/index.html).
 * This script receives each submission and emails it to the rescue.
 *
 *   GET  /exec  -> {ok:true}  (health check)
 *   POST /exec  -> body (text/plain JSON):
 *                  {form, website, answers:[{id, section, question, answer}]}
 *                  emails the application to TO_EMAIL, returns {ok:true}
 *
 * Setup (one time, signed in to the Google account that should send the email):
 *   1. script.google.com > New project. Paste this file into Code.gs and
 *      appsscript.json into the manifest (Project Settings > show manifest).
 *   2. Run testEmail() once from the editor and approve the permissions.
 *      A sample application should arrive at TO_EMAIL.
 *   3. Deploy > New deployment > Web app
 *        Execute as: Me
 *        Who has access: Anyone   <-- required so the public form can post
 *   4. Copy the /exec URL into API_URL at the top of other-application/index.html.
 * When you change THIS file, redeploy (Manage deployments > pencil > New version).
 */

const TO_EMAIL = 'bigdogsdontcryrescue@gmail.com';
const APP_VERSION = 'v1';

function doGet() {
  return json_({ ok: true, version: APP_VERSION });
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    // Honeypot: real people never see or fill the "website" field.
    if (payload.website) return json_({ ok: true, version: APP_VERSION });
    sendApplication_(payload);
    return json_({ ok: true, version: APP_VERSION });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sendApplication_(payload) {
  const answers = Array.isArray(payload.answers) ? payload.answers : [];
  if (!answers.length) throw new Error('The application was empty.');
  if (answers.length > 300) throw new Error('Too many answers.');

  const get = id => {
    const a = answers.find(x => x && x.id === id);
    return a ? String(a.answer || '').trim() : '';
  };
  const name = get('name') || 'Unknown applicant';
  const species = get('species') || 'Other animal';
  const pet = get('petName');
  const email = get('email');

  const subject = 'Adoption Application (' + species + ')' + (pet ? ' for ' + pet : '') + ': ' + name;

  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#3F3B3A;max-width:760px">' +
    '<h2 style="color:#C22B6E;margin:0 0 4px">Small &amp; Other Animal Adoption Application</h2>' +
    '<p style="margin:0 0 16px;color:#8A8280">Submitted ' +
    esc_(Utilities.formatDate(new Date(), 'America/Chicago', "MMM d, yyyy 'at' h:mm a z")) +
    ' via board.bigdogsdontcry.com/other-application</p>';
  let text = 'Small & Other Animal Adoption Application\n\n';
  let section = null;

  answers.forEach(a => {
    if (!a) return;
    const sec = String(a.section || '');
    if (sec !== section) {
      if (section !== null) html += '</table>';
      section = sec;
      html += '<h3 style="background:#3F3B3A;color:#fff;padding:6px 12px;border-radius:6px;margin:22px 0 6px;font-size:15px">' +
        esc_(sec) + '</h3><table style="border-collapse:collapse;width:100%">';
      text += '\n== ' + sec + ' ==\n';
    }
    const q = String(a.question || a.id || '');
    const ans = String(a.answer == null ? '' : a.answer);
    html += '<tr><td style="vertical-align:top;padding:6px 10px;border-bottom:1px solid #E7E0DC;width:45%;color:#8A8280">' +
      esc_(q) + '</td><td style="vertical-align:top;padding:6px 10px;border-bottom:1px solid #E7E0DC;white-space:pre-wrap">' +
      (ans ? esc_(ans) : '<span style="color:#bbb">(blank)</span>') + '</td></tr>';
    text += q + '\n  ' + (ans || '(blank)') + '\n';
  });
  if (section !== null) html += '</table>';
  html += '</div>';

  const msg = {
    to: TO_EMAIL,
    subject: subject.slice(0, 250),
    htmlBody: html,
    body: text,
    name: "Big Dogs Don't Cry Applications"
  };
  // Hitting "Reply" in Gmail goes straight to the applicant.
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) msg.replyTo = email;
  MailApp.sendEmail(msg);
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/** Run once from the editor to authorize and send a sample email. */
function testEmail() {
  sendApplication_({ answers: [
    { id: 'name', section: 'About You', question: 'Your Name', answer: 'Test Applicant' },
    { id: 'species', section: 'About You', question: 'This application is for:', answer: 'Guinea Pig' },
    { id: 'email', section: 'About You', question: 'Email', answer: TO_EMAIL },
    { id: 'diet', section: 'Daily Care & Lifestyle', question: 'What do you plan to feed your new pet?', answer: 'Unlimited hay, veggies, pellets' }
  ]});
}
