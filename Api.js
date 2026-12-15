/**
 * JSON API for the externally hosted front end (GitHub Pages, docs/index.html).
 * The page POSTs  {action, ...args}  as text/plain (avoids CORS preflight)
 * and gets back   {ok: true, data}  or  {ok: false, error}.
 */

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, data: routeApi_(req) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function routeApi_(req) {
  switch (req.action) {
    case 'getNames':
      return apiGetNames_();
    case 'processForm':
      return processForm(req.form);
    default:
      throw new Error('Unknown action');
  }
}

function apiGetNames_() {
  return getEmployeeNames();
}
