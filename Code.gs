/**
 * BDDC Board Member Application — JSON API backend (v3)
 * -----------------------------------------------------
 * The UI now lives on GitHub Pages (index.html). This script is a pure API:
 *
 *   GET  /exec  -> JSON: form structure + conditional-section config
 *   POST /exec  -> accepts {answers:{itemId:value}} as a text/plain JSON body,
 *                  writes a real FormResponse into the Google Form
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me
 *   Who has access: Anyone   <-- REQUIRED. Anonymous access is what makes
 *                                Google serve the CORS headers GitHub Pages needs.
 *
 * After deploying, paste the /exec URL into API_URL at the top of index.html.
 * When you change THIS file, redeploy (Manage deployments > pencil > New version).
 *
 * setupNativeBranching() is still here — run it once from the editor if you
 * want the same Yes->section navigation wired into the native Google Form.
 */

const FORM_ID = '1fTQIAyvNF6amt4yYp6HQhkzMzT2QVsRLC1pKqRIyuuE';
const APP_VERSION = 'v3';

/** Conditional logic — single source of truth for the native form AND the web UI. */
const CONDITIONS = [
  {
    question: 'Do you have any experience working with animal welfare organizations?',
    answer: 'Yes',
    showSections: 'Animal Welfare Experience'
  },
  {
    question: 'Do you have any prior commitments that could conflict with your duties as a board member?',
    answer: 'Yes',
    showSections: 'Limited Availability'
  }
];

const norm_ = s => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();

/* ============================ HTTP endpoints ============================ */

function doGet() {
  return json_({
    ok: true,
    version: APP_VERSION,
    form: getFormStructure_(),
    conditions: CONDITIONS
  });
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    submitApplication_(payload);
    return json_({ ok: true, version: APP_VERSION });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ==================== native form branching (one-time) ================== */

function setupNativeBranching() {
  const form = FormApp.openById(FORM_ID);
  const items = form.getItems();

  const breaks = items
    .map((it, idx) => ({ it, idx }))
    .filter(x => x.it.getType() === FormApp.ItemType.PAGE_BREAK)
    .map(x => ({ pb: x.it.asPageBreakItem(), idx: x.idx, title: x.it.getTitle() }));

  CONDITIONS.forEach(cond => {
    const qItem = items.find(it =>
      it.getType() === FormApp.ItemType.MULTIPLE_CHOICE &&
      norm_(it.getTitle()) === norm_(cond.question));
    if (!qItem) { Logger.log('SKIPPED — question not found: ' + cond.question); return; }
    const mc = qItem.asMultipleChoiceItem();

    const startPos = breaks.findIndex(b => norm_(b.title).indexOf(norm_(cond.showSections)) === 0);
    if (startPos === -1) { Logger.log('SKIPPED — section not found: ' + cond.showSections); return; }
    let endPos = startPos;
    while (endPos + 1 < breaks.length &&
           norm_(breaks[endPos + 1].title).indexOf(norm_(cond.showSections)) === 0) endPos++;

    const yesTarget = breaks[startPos].pb;
    const afterRun = breaks[endPos + 1] ? breaks[endPos + 1].pb : null;

    mc.setChoices(mc.getChoices().map(c => {
      if (norm_(c.getValue()) === norm_(cond.answer)) {
        return mc.createChoice(c.getValue(), yesTarget);
      }
      return afterRun
        ? mc.createChoice(c.getValue(), afterRun)
        : mc.createChoice(c.getValue(), FormApp.PageNavigationType.SUBMIT);
    }));

    breaks[endPos].pb.setGoToPage(FormApp.PageNavigationType.CONTINUE);

    Logger.log('Wired: "%s" [%s] -> "%s"%s', cond.question, cond.answer,
      breaks[startPos].title, afterRun ? ' | other answers -> "' + afterRun.getTitle() + '"' : ' | other answers -> Submit');

    const qIdx = qItem.getIndex();
    const nextItem = items.find(it => it.getIndex() === qIdx + 1);
    if (nextItem && nextItem.getType() !== FormApp.ItemType.PAGE_BREAK) {
      Logger.log('WARNING: "%s" is not the last question in its section — ' +
        'navigation only fires at the end of a section, so move it to the end.', cond.question);
    }
  });
}

/* ========================== form structure ============================= */

function getFormStructure_() {
  const form = FormApp.openById(FORM_ID);
  const out = { title: form.getTitle(), description: form.getDescription(), sections: [] };
  let current = { title: '', helpText: '', items: [] };
  out.sections.push(current);

  form.getItems().forEach(function (item) {
    const type = item.getType();
    if (type === FormApp.ItemType.PAGE_BREAK) {
      current = { title: item.getTitle(), helpText: item.getHelpText() || '', items: [] };
      out.sections.push(current);
      return;
    }

    const base = { id: item.getId(), type: String(type), title: item.getTitle(), helpText: item.getHelpText() || '' };
    switch (type) {
      case FormApp.ItemType.TEXT:
        base.required = item.asTextItem().isRequired(); break;
      case FormApp.ItemType.PARAGRAPH_TEXT:
        base.required = item.asParagraphTextItem().isRequired(); break;
      case FormApp.ItemType.MULTIPLE_CHOICE: {
        const mc = item.asMultipleChoiceItem();
        base.required = mc.isRequired();
        base.choices = mc.getChoices().map(c => c.getValue());
        base.hasOther = mc.hasOtherOption();
        break;
      }
      case FormApp.ItemType.CHECKBOX: {
        const cb = item.asCheckboxItem();
        base.required = cb.isRequired();
        base.choices = cb.getChoices().map(c => c.getValue());
        base.hasOther = cb.hasOtherOption();
        break;
      }
      case FormApp.ItemType.LIST: {
        const li = item.asListItem();
        base.required = li.isRequired();
        base.choices = li.getChoices().map(c => c.getValue());
        break;
      }
      case FormApp.ItemType.SCALE: {
        const sc = item.asScaleItem();
        base.required = sc.isRequired();
        base.scale = { min: sc.getLowerBound(), max: sc.getUpperBound(),
                       minLabel: sc.getLeftLabel(), maxLabel: sc.getRightLabel() };
        break;
      }
      case FormApp.ItemType.DATE:
        base.required = item.asDateItem().isRequired(); break;
      case FormApp.ItemType.TIME:
        base.required = item.asTimeItem().isRequired(); break;
      case FormApp.ItemType.SECTION_HEADER:
        base.type = 'HEADER'; break;
      case FormApp.ItemType.FILE_UPLOAD:
        base.type = 'FILE_NOTICE'; break;
      default:
        base.type = 'UNSUPPORTED';
    }
    current.items.push(base);
  });

  return out;
}

/* ============================ submission =============================== */

function hiddenItemIds_(structure, answers) {
  const titleToId = {};
  structure.sections.forEach(s => s.items.forEach(it => { titleToId[norm_(it.title)] = String(it.id); }));

  const hidden = {};
  CONDITIONS.forEach(cond => {
    const qId = titleToId[norm_(cond.question)];
    const val = qId ? answers[qId] : undefined;
    const shown = norm_(val) === norm_(cond.answer);
    if (shown) return;
    structure.sections.forEach(s => {
      if (norm_(s.title).indexOf(norm_(cond.showSections)) === 0) {
        s.items.forEach(it => { hidden[String(it.id)] = true; });
      }
    });
  });
  return hidden;
}

function submitApplication_(payload) {
  const form = FormApp.openById(FORM_ID);
  const answers = (payload && payload.answers) || {};
  const structure = getFormStructure_();
  const hidden = hiddenItemIds_(structure, answers);
  const response = form.createResponse();

  form.getItems().forEach(function (item) {
    const id = String(item.getId());
    if (hidden[id]) return;

    const type = item.getType();
    const raw = answers[id];
    const isEmpty = raw === undefined || raw === null || raw === '' ||
      (Array.isArray(raw) && raw.length === 0);
    const requireCheck = (it) => {
      if (it.isRequired() && isEmpty) throw new Error('Missing required answer: ' + item.getTitle());
    };
    let itemResp = null;

    switch (type) {
      case FormApp.ItemType.TEXT: {
        const it = item.asTextItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(String(raw)); break;
      }
      case FormApp.ItemType.PARAGRAPH_TEXT: {
        const it = item.asParagraphTextItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(String(raw)); break;
      }
      case FormApp.ItemType.MULTIPLE_CHOICE: {
        const it = item.asMultipleChoiceItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(String(raw)); break;
      }
      case FormApp.ItemType.CHECKBOX: {
        const it = item.asCheckboxItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse([].concat(raw).map(String)); break;
      }
      case FormApp.ItemType.LIST: {
        const it = item.asListItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(String(raw)); break;
      }
      case FormApp.ItemType.SCALE: {
        const it = item.asScaleItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(Number(raw)); break;
      }
      case FormApp.ItemType.DATE: {
        const it = item.asDateItem(); requireCheck(it);
        if (!isEmpty) itemResp = it.createResponse(new Date(raw + 'T12:00:00')); break;
      }
      case FormApp.ItemType.TIME: {
        const it = item.asTimeItem(); requireCheck(it);
        if (!isEmpty) {
          const p = String(raw).split(':');
          itemResp = it.createResponse(Number(p[0]), Number(p[1]));
        }
        break;
      }
      default: break;
    }

    if (itemResp) response.withItemResponse(itemResp);
  });

  response.submit();
}
