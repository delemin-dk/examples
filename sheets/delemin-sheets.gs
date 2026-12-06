/**
 * delemin for Google Sheets (#193) – paste into Extensions → Apps Script, save, reload the spreadsheet, and choose
 * delemin → Log ind med delemin (#460: sign in and approve once – no key to copy; delemin → Angiv API-nøgle still works as a
 * fallback). Then: =DELEMIN("54562519"; "EBIT"; 2024), =DELEMIN_SERIE(59388517; "Bruttofortjeneste"; 2020; 2024),
 * =DELEMIN_NAVN(59388517), =DELEMIN_CVR("Kamstrup"), =DELEMIN_FELT(59388517; "Ejere"). DELEMIN also takes a range of companies,
 * e.g. =DELEMIN(A2:A50; "EBIT"; 2024).
 *
 * The sign-in (an access token for one hour and a refresh token, renewed by itself) or the key is kept in your own user
 * properties (not visible to other editors) and is sent only to https://delemin.com. Each company costs one API call per six hours (2 credits with Pro and Team);
 * a look-up by name one more (5 credits). DELEMIN_FELT keeps its answers one hour, so a new owner, chief executive or
 * round shows when you open or recalculate the spreadsheet after the nightly load. Documentation: https://delemin.com/developers/docs/excel
 * Version 1.2.0 – delemin.tech_ ApS.
 */

var DELEMIN_API = "https://delemin.com/api/v1";
var DELEMIN_KEY = "delemin.apiKey";
// #460 »Log ind med delemin« – OAuth 2.1 with PKCE against delemin's own authorization server, for deleminAPI (scope »api«)
var DELEMIN_BASE = "https://delemin.com";
var DELEMIN_OAUTH = "delemin.oauth";        // {access, refresh, expires} in your user properties
var DELEMIN_OAUTH_CLIENT = "delemin.oauthClient"; // {id, redirect}: this script's own registration (made on first sign-in)
var DELEMIN_TTL = 21600; // seconds the figures are kept (six hours, the longest Apps Script allows)
var DELEMIN_FELT_TTL = 3600; // seconds DELEMIN_FELT keeps an answer (one hour – owners, management and rounds change)

var DELEMIN_FIELDS = {
  revenue: ["Omsætning", "Nettoomsætning", "Revenue", "Turnover", "Sales"],
  gross_profit: ["Bruttofortjeneste", "Bruttoresultat", "Bruttoavance", "Gross profit"],
  employee_expenses: ["Personaleomkostninger", "Lønomkostninger", "Staff costs", "Employee expenses", "Personnel expenses"],
  depreciation: ["Af- og nedskrivninger", "Afskrivninger", "Depreciation", "D&A", "Depreciation and amortisation"],
  ebitda: ["EBITDA"],
  ebit: ["EBIT", "Resultat af primær drift", "Driftsresultat", "Operating profit", "Operating result"],
  profit_before_tax: ["Resultat før skat", "Ordinært resultat før skat", "Profit before tax", "PBT", "EBT"],
  tax: ["Skat", "Skat af årets resultat", "Tax", "Income tax"],
  net_profit: ["Årets resultat", "Resultat", "Nettoresultat", "Net profit", "Net income", "Profit for the year", "Net result"],
  employees: ["Ansatte", "Antal ansatte", "Medarbejdere", "Employees", "Headcount"],
  noncurrent_assets: ["Anlægsaktiver", "Non-current assets", "Fixed assets"],
  current_assets: ["Omsætningsaktiver", "Current assets"],
  cash: ["Likvide midler", "Likvider", "Kontanter", "Cash", "Cash and cash equivalents"],
  total_assets: ["Aktiver i alt", "Balancesum", "Balance", "Total assets"],
  share_capital: ["Selskabskapital", "Aktiekapital", "Anpartskapital", "Share capital"],
  equity: ["Egenkapital", "Equity", "Shareholders' equity"],
  provisions: ["Hensatte forpligtelser", "Hensættelser", "Provisions"],
  longterm_liabilities: ["Langfristet gæld", "Langfristede gældsforpligtelser", "Long-term liabilities", "Non-current liabilities", "Long-term debt"],
  shortterm_liabilities: ["Kortfristet gæld", "Kortfristede gældsforpligtelser", "Short-term liabilities", "Current liabilities", "Short-term debt"],
  intangible_assets: ["Immaterielle anlægsaktiver", "Intangible assets", "Intangibles"],
  property_plant_equipment: ["Materielle anlægsaktiver", "Property, plant and equipment", "PPE", "Tangible assets"],
  financial_noncurrent_assets: ["Finansielle anlægsaktiver", "Financial non-current assets", "Financial fixed assets", "Long-term investments"],
  inventories: ["Varebeholdninger", "Varelager", "Inventories", "Inventory"],
  receivables: ["Tilgodehavender", "Receivables", "Current receivables"],
  trade_receivables: ["Tilgodehavender fra salg", "Tilgodehavender fra salg og tjenesteydelser", "Debitorer", "Trade receivables", "Accounts receivable", "Debtors"],
  securities: ["Værdipapirer", "Værdipapirer og kapitalandele", "Securities", "Short-term investments"],
  prepayments: ["Periodeafgrænsningsposter", "Forudbetalinger", "Prepayments", "Prepaid expenses"],
  trade_payables: ["Leverandørgæld", "Leverandører af varer og tjenesteydelser", "Kreditorer", "Trade payables", "Accounts payable", "Creditors"],
  payables_group: ["Gæld til koncernselskaber", "Gæld til tilknyttede virksomheder", "Gæld til koncernforbundne virksomheder", "Payables to group companies", "Amounts owed to group companies"],
  dividend_proposed: ["Foreslået udbytte", "Udbytte", "Proposed dividend", "Dividend"],
  dividend_paid: ["Udbetalt udbytte", "Betalt udbytte", "Dividend paid", "Dividends paid"],
  cf_operating: ["Pengestrømme fra driftsaktivitet", "Pengestrøm fra drift", "Driftens pengestrømme", "Cash flow from operating activities", "Operating cash flow", "CFO"],
  cf_investing: ["Pengestrømme fra investeringsaktivitet", "Pengestrøm fra investering", "Investeringernes pengestrømme", "Cash flow from investing activities", "Investing cash flow", "CFI"],
  cf_financing: ["Pengestrømme fra finansieringsaktivitet", "Pengestrøm fra finansiering", "Finansieringens pengestrømme", "Cash flow from financing activities", "Financing cash flow", "CFF"],
  loans: ["Udlån", "Loans"],
  deposits: ["Indlån", "Deposits"],
  impairments: ["Nedskrivninger på udlån", "Loan impairments", "Impairments"],
  staff_and_admin: ["Udgifter til personale og administration", "Staff and administrative expenses"],
  technical_result: ["Forsikringsteknisk resultat", "Technical result"],
  investment_return: ["Investeringsafkast", "Investment return"],
  insurance_provisions: ["Forsikringsmæssige hensættelser", "Insurance provisions"],
  solvency: ["Soliditetsgrad", "Soliditet", "Equity ratio", "Solvency"],
  gross_margin: ["Bruttomargin", "Gross margin"],
  ebitda_margin: ["EBITDA-margin", "EBITDA margin"],
  ebit_margin: ["Overskudsgrad", "EBIT-margin", "EBIT margin", "Operating margin"],
  net_margin: ["Nettomargin", "Net margin"],
  current_ratio: ["Likviditetsgrad", "Current ratio"],
  payout_ratio: ["Udbytteandel", "Udbyttegrad", "Payout ratio", "Dividend payout ratio"],
  growth: ["Vækst", "Vækst i toplinjen", "Growth", "Top-line growth"],
  revenue_growth: ["Vækst i omsætningen", "Omsætningsvækst", "Revenue growth"],
  gross_profit_growth: ["Vækst i bruttofortjenesten", "Gross profit growth", "Gross-profit growth"],
  top_line: ["Omsætning eller bruttofortjeneste", "Toplinje", "Revenue or gross profit", "Top line"],
  top_line_kind: ["Slags", "Toplinje, slags", "Kind", "Top line kind"],
  period_start: ["Periodestart", "Regnskabsår start", "Period start"],
  period_end: ["Periodeslut", "Regnskabsår slut", "Balancedag", "Period end", "Balance sheet date"],
  currency: ["Valuta", "Currency"]
};

// DELEMIN_FELT: [operation, year rule ("statement", "date" or null), names] – each read from an existing deleminAPI
// operation (get_valuation, get_company_people, get_company_register, get_credit_score, get_financials), as in Excel.
var DELEMIN_FELT_FIELDS = {
  valuation: ["valuation", "date", ["Værdiansættelse", "Værdi", "Seneste værdiansættelse", "Post-money", "Valuation", "Latest valuation", "Post-money valuation"]],
  round_date: ["valuation", "date", ["Runde_dato", "Rundedato", "Dato for seneste runde", "Seneste runde", "Round date", "Latest round", "Date of latest round"]],
  owners: ["people", "date", ["Ejere", "Legale ejere", "Owners", "Legal owners", "Shareholders"]],
  top_owner: ["people", "date", ["Største_ejer", "Største ejer", "Hovedejer", "Top owner", "Largest owner", "Main owner", "Main shareholder"]],
  ceo: ["people", "date", ["Direktør", "Adm. direktør", "Administrerende direktør", "Direktion", "CEO", "Chief executive", "Managing director"]],
  chair: ["people", "date", ["Formand", "Bestyrelsesformand", "Chair", "Chairman", "Chairperson", "Board chair"]],
  board: ["people", "date", ["Bestyrelse", "Bestyrelsen", "Bestyrelsesmedlemmer", "Board", "Board of directors", "Board members"]],
  status: ["register", "date", ["Status", "Selskabsstatus", "Company status"]],
  industry: ["register", null, ["Branche", "Hovedbranche", "Industry", "Main industry"]],
  employees: ["financials", "statement", ["Ansatte", "Antal ansatte", "Medarbejdere", "Employees", "Headcount"]],
  strength: ["credit", null, ["Finansiel_styrke", "Finansiel styrke", "Styrke", "Strength", "Financial strength", "Grade"]]
};

/** Adds the delemin menu. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("delemin")
    .addItem("Log ind med delemin / Sign in with delemin", "deleminSignIn")
    .addItem("Log ud / Sign out", "deleminSignOut")
    .addSeparator()
    .addItem("Angiv API-nøgle / Set API key", "deleminSetKey")
    .addItem("Fjern API-nøgle / Remove API key", "deleminRemoveKey")
    .addItem("Hent tallene igen / Fetch again", "deleminClearCache")
    .addToUi();
}

// ── »Log ind med delemin« (#460) ─────────────────────────────────────────────────────────────────────────────────────
// Each copy of the script has its own address (https://script.google.com/macros/d/<script id>/usercallback), so it registers
// itself once with delemin (Dynamic Client Registration, a public client) and keeps the client id. The sign-in opens delemin's
// consent page in a new tab; delemin sends the browser back to Apps Script, which calls deleminAuthCallback with the code.

function deleminRedirect_() { return "https://script.google.com/macros/d/" + ScriptApp.getScriptId() + "/usercallback"; }

function deleminClient_() {
  var props = PropertiesService.getUserProperties(), redirect = deleminRedirect_(), saved = null;
  try { saved = JSON.parse(props.getProperty(DELEMIN_OAUTH_CLIENT) || "null"); } catch (e) { saved = null; }
  if (saved && saved.id && saved.redirect === redirect) return saved.id;
  var res = UrlFetchApp.fetch(DELEMIN_BASE + "/api/public/oauth/register", { method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ client_name: "delemin for Google Sheets", client_uri: "https://delemin.com/developers/docs/excel", redirect_uris: [redirect],
      token_endpoint_auth_method: "none", grant_types: ["authorization_code", "refresh_token"], response_types: ["code"] }) });
  var body = null;
  try { body = JSON.parse(res.getContentText()); } catch (e) { body = null; }
  if (res.getResponseCode() !== 201 || !body || !body.client_id) throw new Error(deleminMsg_("delemin kunne ikke registrere regnearket. Prøv igen om lidt.", "delemin could not register the spreadsheet. Try again shortly."));
  props.setProperty(DELEMIN_OAUTH_CLIENT, JSON.stringify({ id: body.client_id, redirect: redirect }));
  return body.client_id;
}

/** A small HTML element for the sign-in dialog and the callback page (text only from this script). */
function deleminEl_(tag, attrs, inner) { return "<" + tag + attrs + ">" + inner + "</" + tag + ">"; }

function deleminB64url_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ""); }

/** Opens the sign-in: a small dialog with one button that opens delemin's consent page in a new tab. */
function deleminSignIn() {
  var clientId = deleminClient_();
  var verifier = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");   // 64 characters of [0-9a-f]
  var challenge = deleminB64url_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verifier, Utilities.Charset.US_ASCII));
  var state = ScriptApp.newStateToken().withMethod("deleminAuthCallback").withTimeout(600).createToken();
  CacheService.getUserCache().put("delemin.pkce", verifier, 600);
  var en = deleminLang_() === "en";
  var p = { response_type: "code", client_id: clientId, redirect_uri: deleminRedirect_(), scope: "api", resource: DELEMIN_BASE + "/api/v1",
    code_challenge: challenge, code_challenge_method: "S256", state: state, ui_locales: en ? "en" : "da" };
  var url = DELEMIN_BASE + "/oauth/authorize?" + Object.keys(p).map(function (k) { return encodeURIComponent(k) + "=" + encodeURIComponent(p[k]); }).join("&");
  var link = deleminEl_("a", ' href="' + url.replace(/&/g, "&amp;").replace(/"/g, "&quot;") + '" target="_blank" rel="noopener" onclick="google.script.host.close()"' +
    ' style="display:inline-block;background:#1D5C61;color:#fff;padding:9px 16px;border-radius:999px;text-decoration:none"', en ? "Sign in with delemin" : "Log ind med delemin");
  var html = HtmlService.createHtmlOutput(deleminEl_("div", ' style="font:14px/1.5 Arial,sans-serif;padding:4px 2px"',
    deleminEl_("p", "", en ? "Sign in with your delemin account and click Allow. Then come back here." : "Log ind med din delemin-konto, og klik på Tillad. Kom derefter tilbage hertil.") +
    deleminEl_("p", "", link))).setWidth(380).setHeight(150);
  SpreadsheetApp.getUi().showModalDialog(html, "delemin");
}

/** delemin's answer comes back here (through the state token): the code is swapped for tokens. */
function deleminAuthCallback(request) {
  var q = (request && request.parameter) || {};
  var en = deleminLang_() === "en";
  function page(da, eng) { return HtmlService.createHtmlOutput(deleminEl_("p", ' style="font:15px/1.5 Arial,sans-serif;padding:16px"', en ? eng : da)); }
  if (q.error) return page(q.error === "access_denied" ? "Forbindelsen blev afvist. Du kan lukke fanen." : "Log ind lykkedes ikke. Luk fanen, og prøv igen.",
    q.error === "access_denied" ? "The connection was declined. You can close this tab." : "Sign-in did not succeed. Close this tab and try again.");
  var verifier = CacheService.getUserCache().get("delemin.pkce");
  if (!q.code || !verifier) return page("Siden er udløbet. Luk fanen, og vælg delemin → Log ind med delemin igen.", "The page has expired. Close this tab and choose delemin → Sign in with delemin again.");
  CacheService.getUserCache().remove("delemin.pkce");
  var t = deleminToken_({ grant_type: "authorization_code", code: q.code, redirect_uri: deleminRedirect_(), client_id: deleminClient_(), code_verifier: verifier, resource: DELEMIN_BASE + "/api/v1" });
  if (!t || !t.access) return page("Log ind lykkedes ikke. Luk fanen, og prøv igen.", "Sign-in did not succeed. Close this tab and try again.");
  deleminClearCache();
  return page("Forbundet. Luk fanen, og gå tilbage til regnearket.", "Connected. Close this tab and return to the spreadsheet.");
}

/** POST to the token endpoint; keeps and returns the new pair, or null. */
function deleminToken_(params) {
  var res = UrlFetchApp.fetch(DELEMIN_BASE + "/api/public/oauth/token", { method: "post", payload: params, muteHttpExceptions: true });
  var body = null;
  try { body = JSON.parse(res.getContentText()); } catch (e) { body = null; }
  if (res.getResponseCode() !== 200 || !body || !body.access_token || !body.refresh_token) return { failed: res.getResponseCode() };
  var t = { access: body.access_token, refresh: body.refresh_token, expires: Date.now() + (Number(body.expires_in) > 0 ? Number(body.expires_in) : 3600) * 1000 };
  PropertiesService.getUserProperties().setProperty(DELEMIN_OAUTH, JSON.stringify(t));
  return t;
}

function deleminTokens_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(DELEMIN_OAUTH) || "null"); } catch (e) { return null; }
}

/** The signed-in reader's access token, renewed when it has under a minute left; null when not signed in. Many cells
 *  recalculate at once, so the renewal runs under the user lock and re-reads the pair first – a refresh token is used once. */
function deleminAccess_() {
  var t = deleminTokens_();
  if (!t || !t.refresh) return null;
  if (t.access && t.expires - Date.now() > 60000) return t.access;
  var lock = LockService.getUserLock();
  if (!lock.tryLock(20000)) throw new Error(deleminMsg_("delemin er optaget. Genberegn om lidt.", "delemin is busy. Recalculate shortly."));
  try {
    t = deleminTokens_();
    if (!t || !t.refresh) return null;
    if (t.access && t.expires - Date.now() > 60000) return t.access;
    var next = deleminToken_({ grant_type: "refresh_token", refresh_token: t.refresh, client_id: deleminClient_(), resource: DELEMIN_BASE + "/api/v1" });
    if (next && next.access) return next.access;
    if (next && (next.failed === 400 || next.failed === 401)) {
      PropertiesService.getUserProperties().deleteProperty(DELEMIN_OAUTH);
      throw new Error(deleminMsg_("Du er logget ud af delemin. Vælg delemin → Log ind med delemin.", "You have been signed out of delemin. Choose delemin → Sign in with delemin."));
    }
    throw new Error(deleminMsg_("delemin svarede ikke. Genberegn om lidt.", "delemin did not respond. Recalculate shortly."));
  } finally { lock.releaseLock(); }
}

/** Sign out: the grant is revoked at delemin and the tokens are forgotten here. */
function deleminSignOut() {
  var t = deleminTokens_(), props = PropertiesService.getUserProperties(), saved = null;
  try { saved = JSON.parse(props.getProperty(DELEMIN_OAUTH_CLIENT) || "null"); } catch (e) { saved = null; }
  props.deleteProperty(DELEMIN_OAUTH);
  if (t && t.refresh) {
    try { UrlFetchApp.fetch(DELEMIN_BASE + "/api/public/oauth/revoke", { method: "post", payload: { token: t.refresh, client_id: saved && saved.id ? saved.id : "" }, muteHttpExceptions: true }); } catch (e) { /* offline: the grant ends in 30 days */ }
  }
  deleminClearCache();
}

function deleminSetKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt("delemin", "Indsæt din API-nøgle (dlm_…) / Paste your API key (dlm_…)", ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var key = r.getResponseText().trim();
  if (!/^(dlm|vlr)_/.test(key)) { ui.alert("delemin", "Nøglen skal begynde med dlm_ / The key must begin with dlm_", ui.ButtonSet.OK); return; }
  PropertiesService.getUserProperties().setProperty(DELEMIN_KEY, key);
  ui.alert("delemin", "Nøglen er gemt / The key has been saved", ui.ButtonSet.OK);
}

function deleminRemoveKey() { var props = PropertiesService.getUserProperties(); props.deleteProperty(DELEMIN_KEY); }

function deleminClearCache() {
  var props = PropertiesService.getUserProperties();
  props.setProperty("delemin.cacheGen", String(Date.now()));
}

/**
 * A figure from the accounts of a Danish company, from delemin.
 * @param {string|number} selskab CVR number (8 digits) or name, or a range of them.
 * @param {string} felt Field in Danish, English or as API key, e.g. "EBIT", "Bruttofortjeneste", "equity".
 * @param {number|string} aar Financial year (end year), e.g. 2024 or "2023/24". Blank or 0 = latest; -1 = the year before.
 * @return The figure.
 * @customfunction
 */
function DELEMIN(selskab, felt, aar) {
  var field = deleminField_(felt), spec = deleminYear_(aar);
  if (Array.isArray(selskab)) {
    var flat = [];
    selskab.forEach(function (row) { row.forEach(function (c) { if (c !== "" && c !== null) flat.push(c); }); });
    deleminPrefetch_(flat);
    return selskab.map(function (row) {
      return row.map(function (c) {
        if (c === "" || c === null) return "";
        try { return deleminFigure_(deleminRecord_(c), field, spec); } catch (e) { return "#N/A " + e.message; }
      });
    });
  }
  return deleminFigure_(deleminRecord_(selskab), field, spec);
}

/**
 * A field over several financial years as a row.
 * @param {string|number} selskab CVR number or name.
 * @param {string} felt Field.
 * @param {number} fra First year (blank = four years before the last).
 * @param {number} til Last year (blank = latest).
 * @return A row of figures.
 * @customfunction
 */
function DELEMIN_SERIE(selskab, felt, fra, til) {
  var field = deleminField_(felt), list = deleminByYear_(deleminRecord_(selskab).statements);
  if (!list.length) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
  var newest = deleminEnd_(list[list.length - 1]);
  var to = til === "" || til === null || til === undefined ? newest : deleminYearOf_(list, deleminYear_(til));
  var from = fra === "" || fra === null || fra === undefined ? to - 4 : deleminYearOf_(list, deleminYear_(fra));
  if (from > to) { var t = from; from = to; to = t; }
  if (to - from > 39) throw new Error(deleminMsg_("Højst 40 år i én serie.", "At most 40 years in one series."));
  var out = [], kind = null;
  // top_line: the whole row in the kind of the latest year in the range that reports one
  if (field === "top_line" || field === "top_line_kind") {
    for (var j = list.length - 1; j >= 0 && !kind; j--) { var ey = deleminEnd_(list[j]); if (ey >= from && ey <= to) kind = deleminKind_(list[j]); }
  }
  for (var y = from; y <= to; y++) {
    var i = -1;
    for (var k = 0; k < list.length; k++) if (deleminEnd_(list[k]) === y) i = k;
    var v = i < 0 ? null : deleminValue_(field, list[i], i > 0 ? list[i - 1] : null, kind);
    out.push(v === null ? "" : v);
  }
  return [out];
}

/**
 * The company's name.
 * @param {string|number} selskab CVR number or name.
 * @return The name.
 * @customfunction
 */
function DELEMIN_NAVN(selskab) {
  var cvr = deleminResolve_(deleminCompany_(selskab));
  var c = deleminCache_(), hit = c.get(deleminGen_() + ":name:" + cvr);
  if (hit) return hit;
  var body = deleminGet_("/companies/" + cvr);
  var name = String((body.data && body.data.name) || "");
  c.put(deleminGen_() + ":name:" + cvr, name, DELEMIN_TTL);
  return name;
}

/**
 * The CVR number of the best match for a name.
 * @param {string} navn The company's name.
 * @return The CVR number.
 * @customfunction
 */
function DELEMIN_CVR(navn) { return deleminResolve_(deleminCompany_(navn)); }

/**
 * A non-financial field of a Danish company: valuation, round date, owners, top owner, CEO, chair, board, status, industry,
 * employees or financial strength. Kept one hour, so it updates when you open or recalculate the spreadsheet.
 * @param {string|number} selskab CVR number or name.
 * @param {string} felt Field, e.g. "Værdiansættelse", "Ejere", "Direktør", "Formand", "Status".
 * @param {number|string} aar Blank = today. A year = as it stood at the end of that year (owners, management, status, rounds) or the financial year (employees).
 * @return The value.
 * @customfunction
 */
function DELEMIN_FELT(selskab, felt, aar) {
  var key = deleminFelt_(felt), def = DELEMIN_FELT_FIELDS[key], spec = deleminYear_(aar);
  if (!def[1] && (spec.year !== undefined || spec.latest)) throw new Error(deleminMsg_(def[2][0] + " har intet år – udelad året.", deleminFeltEn_(key) + " takes no year – leave the year out."));
  var cvr = deleminResolve_(deleminCompany_(selskab));
  if (def[0] === "financials") return deleminFeltEmployees_(deleminFeltGet_("/companies/" + cvr + "/financials", true), spec);
  var day = def[1] === "date" ? deleminFeltDay_(spec) : null;
  var path = "/companies/" + cvr + "/" + def[0];
  if (def[0] === "people" || key === "status") path = day ? "/companies/" + cvr + "/people?as_of=" + day : "/companies/" + cvr + "/" + (key === "status" ? "register" : "people");
  return deleminFeltValue_(key, deleminFeltGet_(path), day);
}

// --- internals ------------------------------------------------------------------------------------------------------

function deleminMsg_(da, en) {
  try { return /^da/i.test(SpreadsheetApp.getActive().getSpreadsheetLocale()) ? da : en; } catch (e) { return da; }
}
function deleminNorm_(s) {
  return String(s).toLowerCase().replace(/æ/g, "ae").replace(/ø/g, "oe").replace(/å/g, "aa")
    .normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-z0-9]/g, "");
}
function deleminLoose_(n) { return n.replace(/aa/g, "a").replace(/ae/g, "a").replace(/oe/g, "o"); }
function deleminField_(raw) {
  if (raw === null || raw === undefined || String(raw).trim() === "") throw new Error(deleminMsg_("Angiv et felt, fx \"EBIT\".", "State a field, for example \"EBIT\"."));
  var n = deleminNorm_(raw), keys = Object.keys(DELEMIN_FIELDS);
  for (var pass = 0; pass < 2; pass++) {
    for (var i = 0; i < keys.length; i++) {
      var names = [keys[i]].concat(DELEMIN_FIELDS[keys[i]]);
      for (var j = 0; j < names.length; j++) {
        var m = deleminNorm_(names[j]);
        if (pass === 0 ? m === n : deleminLoose_(m) === deleminLoose_(n)) return keys[i];
      }
    }
  }
  throw new Error(deleminMsg_("Ukendt felt »" + raw + "«.", "Unknown field “" + raw + "”."));
}
function deleminYear_(raw) {
  if (raw === null || raw === undefined || raw === "") return { latest: 0 };
  var s = String(raw).trim(), split = /^(\d{4})\s*\/\s*(\d{2}|\d{4})$/.exec(s);
  if (split) { var a = Number(split[1]), b = split[2].length === 2 ? Math.floor(a / 100) * 100 + Number(split[2]) : Number(split[2]); if (b < a) b += 100; return { year: b }; }
  var n = Number(s);
  if (Number.isInteger(n) && n <= 0 && n >= -50) return { latest: -n };
  if (Number.isInteger(n) && n >= 1990 && n <= 2100) return { year: n };
  throw new Error(deleminMsg_("Ugyldigt år »" + raw + "«.", "Invalid year “" + raw + "”."));
}
function deleminCompany_(raw) {
  if (raw === null || raw === undefined || raw === "" || raw === 0) throw new Error(deleminMsg_("Angiv et selskab – CVR-nummer eller navn.", "State a company – CVR number or name."));
  var s = String(raw).trim(), digits = s.replace(/^dk[\s-]*/i, "").replace(/[\s.-]/g, "");
  if (/^\d+$/.test(digits)) {
    if (digits.length === 8 && Number(digits) >= 10000000) return { cvr: Number(digits) };
    throw new Error(deleminMsg_("»" + s + "« er ikke et CVR-nummer på 8 cifre.", "“" + s + "” is not an 8-digit CVR number."));
  }
  return { name: s };
}
function deleminCache_() { return CacheService.getUserCache(); }
function deleminGen_() { return PropertiesService.getUserProperties().getProperty("delemin.cacheGen") || "0"; }
function deleminKey_() {
  var access = deleminAccess_();   // #460: a signed-in reader's token wins over a pasted key
  if (access) return access;
  var props = PropertiesService.getUserProperties();
  var key = props.getProperty(DELEMIN_KEY);
  if (!key) throw new Error(deleminMsg_("Ikke forbundet. Vælg delemin → Log ind med delemin (eller Angiv API-nøgle).", "Not connected. Choose delemin → Sign in with delemin (or Set API key)."));
  return key;
}
function deleminRequest_(path) {
  return { url: DELEMIN_API + path, headers: { Authorization: "Bearer " + deleminKey_() }, muteHttpExceptions: true };
}
function deleminParse_(res) {
  var body = null;
  try { body = JSON.parse(res.getContentText()); } catch (e) { /* not JSON */ }
  if (res.getResponseCode() === 200 && body && body.data !== undefined) return body;
  var msg = body && body.error && body.error.message ? body.error.message : "HTTP " + res.getResponseCode();
  var err = new Error("delemin: " + msg);
  err.status = res.getResponseCode();
  throw err;
}
function deleminGet_(path) { return deleminParse_(UrlFetchApp.fetch(DELEMIN_API + path, deleminRequest_(path))); }
function deleminResolve_(company) {
  if (company.cvr) return company.cvr;
  var c = deleminCache_(), k = deleminGen_() + ":q:" + deleminNorm_(company.name), hit = c.get(k);
  if (hit) return Number(hit);
  var body = deleminGet_("/companies?q=" + encodeURIComponent(company.name) + "&limit=5");
  var results = (body.data && body.data.results) || [];
  if (!results.length && body.data && body.data.base_form) results = body.data.base_form.results || [];
  if (!results.length) throw new Error(deleminMsg_("Intet selskab fundet for »" + company.name + "«.", "No company found for “" + company.name + "”."));
  c.put(k, String(results[0].cvr), DELEMIN_TTL);
  return Number(results[0].cvr);
}
function deleminRecordFrom_(cvr, body) {
  return { cvr: cvr, statements: (body.data && body.data.statements) || [], truncated: !!(body.meta && body.meta.truncated) };
}
function deleminRecord_(raw) {
  var cvr = deleminResolve_(deleminCompany_(raw));
  var c = deleminCache_(), k = deleminGen_() + ":fin:" + cvr, hit = c.get(k);
  if (hit) return JSON.parse(hit);
  var rec;
  try { rec = deleminRecordFrom_(cvr, deleminGet_("/companies/" + cvr + "/financials")); }
  catch (e) { if (e.status === 404) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company.")); throw e; }
  try { c.put(k, JSON.stringify(rec), DELEMIN_TTL); } catch (e) { /* over 100 KB: not cached */ }
  return rec;
}
/** One call per company for a whole range, in parallel (UrlFetchApp.fetchAll). */
function deleminPrefetch_(companies) {
  var c = deleminCache_(), gen = deleminGen_(), todo = [], seen = {};
  companies.forEach(function (raw) {
    try {
      var cvr = deleminResolve_(deleminCompany_(raw));
      if (!seen[cvr] && !c.get(gen + ":fin:" + cvr)) { seen[cvr] = true; todo.push(cvr); }
    } catch (e) { /* reported per cell */ }
  });
  for (var i = 0; i < todo.length; i += 10) {
    var batch = todo.slice(i, i + 10);
    var res = UrlFetchApp.fetchAll(batch.map(function (cvr) { return deleminRequest_("/companies/" + cvr + "/financials"); }));
    res.forEach(function (r, j) {
      try { c.put(gen + ":fin:" + batch[j], JSON.stringify(deleminRecordFrom_(batch[j], deleminParse_(r))), DELEMIN_TTL); } catch (e) { /* reported per cell */ }
    });
  }
}
function deleminEnd_(st) { return st && typeof st.period_end === "string" ? Number(st.period_end.slice(0, 4)) : null; }
function deleminByYear_(statements) {
  var sorted = (statements || []).filter(function (s) { return deleminEnd_(s) !== null; }).sort(function (a, b) { return a.period_end < b.period_end ? -1 : a.period_end > b.period_end ? 1 : 0; });
  var out = [];
  sorted.forEach(function (s) { if (out.length && deleminEnd_(out[out.length - 1]) === deleminEnd_(s)) out[out.length - 1] = s; else out.push(s); });
  return out;
}
function deleminYearOf_(list, spec) { return spec.year !== undefined ? spec.year : deleminEnd_(list[Math.max(0, list.length - 1 - spec.latest)]); }
function deleminNum_(v) { if (v === null || v === undefined || String(v).trim() === "") return null; var n = Number(v); return isFinite(n) ? n : null; }
function deleminItem_(st, k) { return st && st.items ? deleminNum_(st.items[k]) : null; }
function deleminRatio_(a, b) { return a !== null && b !== null && b !== 0 ? a / b : null; }
// n30: a figure's kind (revenue, else gross profit); growth only between two figures of the same kind
function deleminKind_(st) { return deleminItem_(st, "revenue") !== null ? "revenue" : deleminItem_(st, "gross_profit") !== null ? "gross_profit" : null; }
function deleminTop_(st, kind) { var k = kind || deleminKind_(st); return k ? deleminItem_(st, k) : null; }
function deleminGrowth_(st, prev, k) { var a = deleminItem_(st, k), b = deleminItem_(prev, k); return a !== null && b !== null && b > 0 ? a / b - 1 : null; }
function deleminEbitda_(st) {
  if (st && st.ebitda !== undefined && st.ebitda !== null) return deleminNum_(st.ebitda);
  var e = deleminItem_(st, "ebit"), d = deleminItem_(st, "depreciation");
  return e !== null && d !== null ? e + Math.abs(d) : null;
}
function deleminValue_(key, st, prev, kind) {
  switch (key) {
    case "ebitda": return deleminEbitda_(st);
    case "top_line": return deleminTop_(st, kind);
    case "top_line_kind": return kind ? (deleminItem_(st, kind) !== null ? kind : null) : deleminKind_(st);
    case "revenue_growth": return prev ? deleminGrowth_(st, prev, "revenue") : null;
    case "gross_profit_growth": return prev ? deleminGrowth_(st, prev, "gross_profit") : null;
    case "solvency": return deleminRatio_(deleminItem_(st, "equity"), deleminItem_(st, "total_assets"));
    case "gross_margin": return deleminRatio_(deleminItem_(st, "gross_profit"), deleminItem_(st, "revenue"));
    case "ebitda_margin": return deleminRatio_(deleminEbitda_(st), deleminItem_(st, "revenue"));
    case "ebit_margin": return deleminRatio_(deleminItem_(st, "ebit"), deleminItem_(st, "revenue"));
    case "net_margin": return deleminRatio_(deleminItem_(st, "net_profit"), deleminItem_(st, "revenue"));
    case "current_ratio": return deleminRatio_(deleminItem_(st, "current_assets"), deleminItem_(st, "shortterm_liabilities"));
    case "payout_ratio": {
      var dv = deleminItem_(st, "dividend_proposed"), pn = st && st.parent_items ? deleminNum_(st.parent_items.net_profit) : null;
      var np = pn !== null ? pn : deleminItem_(st, "net_profit");
      return dv !== null && dv > 0 && np !== null && np > 0 ? dv / np : null;
    }
    case "growth": {
      if (!prev) return null;
      var k = deleminItem_(st, "revenue") !== null && deleminItem_(prev, "revenue") !== null ? "revenue"
        : deleminItem_(st, "gross_profit") !== null && deleminItem_(prev, "gross_profit") !== null ? "gross_profit" : null;
      return k ? deleminGrowth_(st, prev, k) : null;
    }
    case "period_start": case "period_end": case "currency": { var v = st ? st[key] : null; return v === null || v === undefined || v === "" ? null : String(v); }
    default: return deleminItem_(st, key);
  }
}
function deleminFigure_(rec, key, spec) {
  var list = deleminByYear_(rec.statements);
  if (!list.length) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
  var newest = deleminEnd_(list[list.length - 1]);
  var first = deleminEnd_(list[0]);
  if (rec.truncated && (spec.year !== undefined ? spec.year < first : spec.latest > list.length - 1))
    throw new Error(deleminMsg_("Gratis-nøgler giver de nyeste 10 regnskabsår (fra " + first + "). Ældre år kræver Pro eller Team.", "Free keys return the newest 10 financial years (from " + first + "). Older years require Pro or Team."));
  var i = -1;
  if (spec.year !== undefined) { for (var k = 0; k < list.length; k++) if (deleminEnd_(list[k]) === spec.year) i = k; }
  else i = list.length - 1 - spec.latest;
  if (i < 0 || i >= list.length) throw new Error(deleminMsg_("Intet regnskab for " + (spec.year !== undefined ? spec.year : -spec.latest) + ". delemin har " + deleminEnd_(list[0]) + "–" + newest + ".", "No statement for " + (spec.year !== undefined ? spec.year : -spec.latest) + ". delemin has " + deleminEnd_(list[0]) + "–" + newest + "."));
  var v = deleminValue_(key, list[i], i > 0 ? list[i - 1] : null);
  if (v === null) throw new Error(deleminMsg_("Feltet er ikke oplyst i regnskabet for " + deleminEnd_(list[i]) + ".", "The field is not reported in the statement for " + deleminEnd_(list[i]) + "."));
  return v;
}

// --- DELEMIN_FELT internals -----------------------------------------------------------------------------------------

function deleminLang_() { try { return /^da/i.test(SpreadsheetApp.getActive().getSpreadsheetLocale()) ? "da" : "en"; } catch (e) { return "da"; } }
var DELEMIN_FELT_EN = { valuation: "Valuation", round_date: "Round date", owners: "Owners", top_owner: "Top owner", ceo: "CEO", chair: "Chair", board: "Board", status: "Company status", industry: "Industry", employees: "Employees", strength: "Financial strength" };
function deleminFeltEn_(key) { return DELEMIN_FELT_EN[key]; }
function deleminFelt_(raw) {
  if (raw === null || raw === undefined || String(raw).trim() === "") throw new Error(deleminMsg_("Angiv et felt, fx \"Værdiansættelse\", \"Ejere\" eller \"Direktør\".", "State a field, for example \"Valuation\", \"Owners\" or \"CEO\"."));
  var n = deleminNorm_(raw), keys = Object.keys(DELEMIN_FELT_FIELDS);
  for (var pass = 0; pass < 2; pass++) {
    for (var i = 0; i < keys.length; i++) {
      var names = [keys[i]].concat(DELEMIN_FELT_FIELDS[keys[i]][2]);
      for (var j = 0; j < names.length; j++) {
        var m = deleminNorm_(names[j]);
        if (pass === 0 ? m === n : deleminLoose_(m) === deleminLoose_(n)) return keys[i];
      }
    }
  }
  throw new Error(deleminMsg_("Ukendt felt »" + raw + "«.", "Unknown field “" + raw + "”."));
}
/** The end of the year asked for (YYYY-12-31), or null for today – never a day after today. */
function deleminFeltDay_(spec) {
  if (spec.year === undefined && !spec.latest) return null;
  var today = new Date(), t = today.toISOString().slice(0, 10);
  var d = (spec.year !== undefined ? spec.year : today.getUTCFullYear() - spec.latest) + "-12-31";
  return d < t ? d : null;
}
function deleminFeltGet_(path, statements) {
  var c = deleminCache_(), k = deleminGen_() + ":felt:" + path, hit = c.get(k);
  if (hit) return JSON.parse(hit);
  var data;
  try { data = deleminGet_(path).data; }
  catch (e) {
    if (e.status === 404 && statements) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
    if (e.status === 404) throw new Error(deleminMsg_("Intet selskab fundet.", "No company found."));
    throw e;
  }
  try { c.put(k, JSON.stringify(data), DELEMIN_FELT_TTL); } catch (e) { /* over 100 KB: not cached */ }
  return data;
}
var DELEMIN_COMPANY_LIKE = /\b(ApS|A\/S|I\/S|K\/S|P\/S|IVS|AMBA|LLC|L\.L\.C\.|Ltd\.?|Limited|Inc\.?|Corp\.?|Corporation|GmbH|AG|AB|AS|ASA|Oy|Oyj|B\.?V\.?|N\.?V\.?|S\.?A\.?|S\.?A\.?S\.?|SE|PLC|LP|L\.P\.|LLP|Trust|Fund|Fonden?|Foundation|Holding|Holdings|Capital|Partners|Invest\w*|Group|Company|Co\.)(?=$|[\s,.)])/i;
/** An owner for a cell: a company by name; a private person never – always »privatperson«. */
function deleminOwner_(r) {
  var name = r && typeof r.name === "string" ? r.name.trim() : "";
  var company = r && r.hidden !== true && name && (r.kind === "company" || (r.kind === "other" && DELEMIN_COMPANY_LIKE.test(name)));
  return company ? name : (deleminLang_() === "en" ? "private individual" : "privatperson");
}
function deleminPct_(v) { var s = String(Math.round(v * 10000) / 100); return deleminLang_() === "en" ? s : s.replace(".", ","); }
function deleminBand_(low, high) {
  var lo = deleminNum_(low), hi = deleminNum_(high);
  if (lo === null) return "";
  if (lo >= 0.999) return "100 %";
  if (hi === null || hi >= 0.999) return deleminPct_(lo) + "–100 %";
  if (Math.abs(hi - lo) < 0.00005) return deleminPct_(lo) + " %";
  return deleminPct_(lo) + "–" + deleminPct_(hi) + " %";
}
function deleminFeltRows_(data) { return (data && Array.isArray(data.current) ? data.current : []).filter(function (r) { return r && !r.until; }); }
function deleminPerson_(r) { return r && r.hidden !== true && typeof r.name === "string" && r.name.trim() ? r.name.trim() : null; }
function deleminChair_(r) { var t = String(r.title || "").toLowerCase(); return /formand|chair/.test(t) && !/n(æ|ae)stformand|vice/.test(t); }
function deleminManaging_(r) { var t = String(r.title || "").toLowerCase(); return /adm|administrerende|ceo/.test(t); }
function deleminNames_(rows) { var out = []; rows.forEach(function (r) { var n = deleminPerson_(r); if (n && out.indexOf(n) < 0) out.push(n); }); return out; }
var DELEMIN_STATUS_LABELS = {
  NORMAL: ["Aktiv", "Active"], AKTIV: ["Aktiv", "Active"], FREMTID: ["Starter senere", "Starts later"],
  UNDERKONKURS: ["Under konkurs", "In bankruptcy"], "OPLØSTEFTERKONKURS": ["Opløst efter konkurs", "Dissolved after bankruptcy"],
  "UNDERTVANGSOPLØSNING": ["Under tvangsopløsning", "In compulsory dissolution"], "TVANGSOPLØST": ["Tvangsopløst", "Compulsorily dissolved"],
  UNDERFRIVILLIGLIKVIDATION: ["Under frivillig likvidation", "In voluntary liquidation"],
  "OPLØSTEFTERFRIVILLIGLIKVIDATION": ["Opløst efter frivillig likvidation", "Dissolved after voluntary liquidation"],
  "OPLØSTEFTERERKLÆRING": ["Opløst efter erklæring", "Dissolved by declaration"], UNDERREKONSTRUKTION: ["Under rekonstruktion", "In reconstruction"],
  UNDERREASSUMERING: ["Under reassumering", "Under reassumption"], "OPLØSTEFTERFUSION": ["Opløst ved fusion", "Dissolved by merger"],
  "OPLØSTEFTERGRÆNSEOVERSKRIDENDEFUSION": ["Opløst ved grænseoverskridende fusion", "Dissolved by cross-border merger"],
  "OPLØSTEFTERSPALTNING": ["Opløst ved spaltning", "Dissolved by demerger"],
  "OPLØSTEFTERGRÆNSEOVERSKRIDENDEHJEMSTEDSFLYTNING": ["Hjemsted flyttet til udlandet", "Registered office moved abroad"],
  SLETTET: ["Slettet", "Deleted"], "OPHØRT": ["Ophørt", "Ceased"], "OPLØST": ["Opløst", "Dissolved"], UDENRETSVIRKNING: ["Uden retsvirkning", "Without legal effect"]
};
function deleminStatus_(s) {
  var pair = DELEMIN_STATUS_LABELS[String(s).toUpperCase().replace(/\s+/g, "").replace("REASUMMERING", "REASSUMERING")];
  return pair ? pair[deleminLang_() === "en" ? 1 : 0] : String(s);
}
function deleminFeltValue_(key, data, day) {
  var label = DELEMIN_FELT_FIELDS[key][2][0], labelEn = deleminFeltEn_(key);
  var none = function () { return new Error(deleminMsg_(label + ": intet registreret i CVR.", labelEn + ": nothing registered in CVR.")); };
  var missing = function () { return new Error(deleminMsg_(label + " findes ikke for selskabet.", labelEn + " is not available for the company.")); };
  var paid = function () { return new Error(deleminMsg_(label + " for dette år kræver Pro eller Team.", labelEn + " for this year requires Pro or Team.")); };
  if (data && data.locked === true) throw paid();
  if (key === "valuation" || key === "round_date") {
    var rounds = (data && Array.isArray(data.rounds) ? data.rounds : []).filter(function (r) { return r && deleminNum_(r.post) !== null && typeof r.to === "string"; });
    if (!rounds.length) throw new Error(deleminMsg_("delemin har ingen prissat markedsrunde for selskabet.", "delemin has no priced market round for the company."));
    var best = null;
    rounds.forEach(function (r) { if (!day || r.to <= day) { if (!best || r.to >= best.to) best = r; } });
    if (!best) { if (data.limited) throw paid(); throw new Error(deleminMsg_("Ingen prissat markedsrunde til og med " + day.slice(0, 4) + ".", "No priced market round up to and including " + day.slice(0, 4) + ".")); }
    return key === "valuation" ? deleminNum_(best.post) : best.to;
  }
  var rows = deleminFeltRows_(data);
  if (key === "owners" || key === "top_owner") {
    var owners = rows.filter(function (r) { return r.role === "ejer"; }).sort(function (a, b) {
      return (deleminNum_(b.ownership_low) || 0) - (deleminNum_(a.ownership_low) || 0) || (deleminNum_(b.ownership_high) || 0) - (deleminNum_(a.ownership_high) || 0);
    });
    if (!owners.length) throw none();
    if (key === "top_owner") return deleminOwner_(owners[0]);
    return owners.slice(0, 5).map(function (r) { var b = deleminBand_(r.ownership_low, r.ownership_high); return deleminOwner_(r) + (b ? " (" + b + ")" : ""); }).join("; ") + (owners.length > 5 ? "; …" : "");
  }
  if (key === "ceo") {
    var ceo = rows.filter(function (r) { return r.role === "direktion"; });
    var c = deleminNames_(ceo.filter(deleminManaging_).concat(ceo.filter(function (r) { return !deleminManaging_(r); })));
    if (!c.length) throw none();
    return c.join("; ");
  }
  if (key === "chair" || key === "board") {
    var board = rows.filter(function (r) { return r.role === "bestyrelse"; }), chairs = board.filter(deleminChair_);
    var list = deleminNames_(key === "chair" ? chairs : chairs.concat(board.filter(function (r) { return !deleminChair_(r); })));
    if (!list.length) throw none();
    return key === "chair" ? list[0] : list.join("; ");
  }
  if (key === "status") { if (!data || !data.status) throw missing(); return deleminStatus_(data.status); }
  if (key === "industry") {
    var reg = data && data.register ? data.register : {};
    var text = reg.industry_text || null, code = reg.industry_code || (data && data.industry_code) || null;
    if (!text && !code) throw missing();
    return String(text || code);
  }
  if (key === "strength") { if (!data || typeof data.grade !== "string" || !data.grade) throw missing(); return data.grade; }
  throw missing();
}
function deleminFeltEmployees_(rec, spec) {
  var list = deleminByYear_(rec.statements);
  if (!list.length) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
  var i = -1;
  if (spec.year !== undefined) { for (var k = 0; k < list.length; k++) if (deleminEnd_(list[k]) === spec.year) i = k; }
  else i = list.length - 1 - spec.latest;
  if (i < 0 || i >= list.length) throw new Error(deleminMsg_("Intet regnskab for " + (spec.year !== undefined ? spec.year : -spec.latest) + ".", "No statement for " + (spec.year !== undefined ? spec.year : -spec.latest) + "."));
  var v = deleminItem_(list[i], "employees");
  if (v === null) throw new Error(deleminMsg_("Ansatte er ikke oplyst i regnskabet for " + deleminEnd_(list[i]) + ".", "Employees is not reported in the statement for " + deleminEnd_(list[i]) + "."));
  return v;
}
