/**
 * delemin for Google Sheets (#193) – paste into Extensions → Apps Script, save, reload the spreadsheet, and choose
 * delemin → Log ind med delemin (#460: sign in and approve once – no key to copy; delemin → Angiv API-nøgle still works as a
 * fallback). Then: =DELEMIN("54562519"; "EBIT"; 2024), =DELEMIN_SERIE(59388517; "Bruttofortjeneste"; 2020; 2024),
 * =DELEMIN_NAVN(59388517), =DELEMIN_CVR("Kamstrup"), =DELEMIN_FELT(59388517; "Ejere"). DELEMIN also takes a range of companies,
 * e.g. =DELEMIN(A2:A50; "EBIT"; 2024).
 *
 * The sign-in (an access token for one hour and a refresh token, renewed by itself) or the key is kept in your own user
 * properties and is sent only to https://delemin.com. Whoever may EDIT the spreadsheet may also change this script:
 *   DA: Del kun arket med redigeringsadgang til folk, du stoler på: de kan ændre scriptet og dermed bruge din adgang. Andre giver du »Kan se«.
 *   EN: Share the spreadsheet with edit access only with people you trust: they can change the script and so use your access. Give others view access only.
 *   SV: Dela bara kalkylarket med redigeringsåtkomst med personer du litar på: de kan ändra skriptet och därmed använda din åtkomst. Andra ger du »Kan visa«.
 *   NO: Del regnearket med redigeringstilgang bare med folk du stoler på: de kan endre skriptet og dermed bruke tilgangen din. Andre gir du «Kan se».
 * Each company costs one API call per six hours (2 credits with Pro and Team);
 * a look-up by name one more (5 credits). DELEMIN_FELT keeps its answers one hour, so a new owner, chief executive or
 * round shows when you open or recalculate the spreadsheet after the nightly load. Documentation: https://delemin.com/developers/docs/excel
 * Version 1.2.2 – delemin.tech_ ApS.
 */

var DELEMIN_API = "https://delemin.com/api/v1";
var DELEMIN_KEY = "delemin.apiKey";
// #460 »Log ind med delemin« – OAuth 2.1 with PKCE against delemin's own authorization server, for deleminAPI (scope »api«)
var DELEMIN_BASE = "https://delemin.com";
var DELEMIN_OAUTH = "delemin.oauth";        // {access, refresh, expires} in your user properties
var DELEMIN_OAUTH_CLIENT = "delemin.oauthClient"; // {id, redirect}: this script's own registration (made on first sign-in)
var DELEMIN_TTL = 21600; // seconds the figures are kept (six hours, the longest Apps Script allows)
var DELEMIN_FELT_TTL = 3600; // seconds DELEMIN_FELT keeps an answer (one hour – owners, management and rounds change)
var DELEMIN_RANGE_SECONDS = 20; // a formula over a range asks for no more companies after this (Google stops it after 30)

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
  investments_group: ["Kapitalandele i dattervirksomheder", "Kapitalandele i tilknyttede virksomheder", "Investments in subsidiaries", "Investments in group enterprises"],
  investments_associates: ["Kapitalandele i associerede virksomheder", "Investments in associates"],
  goodwill: ["Goodwill", "Goodwill"],
  income_group: ["Indtægter af kapitalandele i dattervirksomheder", "Indtægter af kapitalandele i tilknyttede virksomheder", "Income from investments in subsidiaries", "Income from group enterprises"],
  income_associates: ["Indtægter af kapitalandele i associerede virksomheder", "Income from investments in associates", "Income from associates"],
  income_group_associates: ["Indtægter af kapitalandele i dattervirksomheder og associerede virksomheder", "Income from investments in subsidiaries and associates"],
  gain_disposal_investments: ["Avance ved salg af kapitalandele", "Gevinst ved salg af kapitalandele", "Gain on disposal of investments"],
  acquisitions_paid: ["Køb af virksomheder", "Betaling for overtagne virksomheder", "Acquisitions of companies", "Cash paid for acquisitions"],
  disposals_received: ["Salg af virksomheder", "Modtaget ved salg af virksomheder", "Disposals of companies", "Cash received from disposals"],
  acquisition_cost: ["Købesum for overtagne virksomheder", "Købesum ved opkøb", "Acquisition consideration", "Consideration for acquisitions"],
  acquisition_goodwill: ["Goodwill ved årets opkøb", "Goodwill on acquisitions", "Goodwill arising on acquisitions"],
  acquisition_net_assets: ["Overtagne nettoaktiver", "Net assets acquired", "Identifiable net assets acquired"],
  additions_investments_group: ["Tilgang af kapitalandele i dattervirksomheder", "Additions to investments in subsidiaries"],
  additions_investments_associates: ["Tilgang af kapitalandele i associerede virksomheder", "Additions to investments in associates"],
  disposals_investments_group: ["Afgang af kapitalandele i dattervirksomheder", "Disposals of investments in subsidiaries"],
  disposals_investments_associates: ["Afgang af kapitalandele i associerede virksomheder", "Disposals of investments in associates"],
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
/** what stands at the end of the year (the closing rate); everything else is earned, paid or invested over it (the year's average) */
var DELEMIN_STANDING = { noncurrent_assets: 1, current_assets: 1, cash: 1, total_assets: 1, share_capital: 1, equity: 1, provisions: 1, longterm_liabilities: 1, shortterm_liabilities: 1,
  intangible_assets: 1, property_plant_equipment: 1, financial_noncurrent_assets: 1, inventories: 1, receivables: 1, trade_receivables: 1, securities: 1, prepayments: 1,
  trade_payables: 1, payables_group: 1, investments_group: 1, investments_associates: 1, goodwill: 1, loans: 1, deposits: 1, insurance_provisions: 1 };
/** the fields »… i kroner« says nothing about */
var DELEMIN_NO_MONEY = { employees: 1, solvency: 1, gross_margin: 1, ebitda_margin: 1, ebit_margin: 1, net_margin: 1, current_ratio: 1, payout_ratio: 1, top_line_kind: 1, period_start: 1, period_end: 1, currency: 1 };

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
    .addItem("Hent tallene igen / Fetch again", "deleminFetchAgain")
    .addToUi();
}

// ── »Log ind med delemin« (#460) ─────────────────────────────────────────────────────────────────────────────────────
// Each copy of the script has its own address (https://script.google.com/macros/d/<script id>/usercallback), so it registers
// itself once with delemin (Dynamic Client Registration, a public client) and keeps the client id. The sign-in opens delemin's
// consent page in a new tab; delemin sends the browser back to Apps Script, which calls deleminAuthCallback with the code.

function deleminRedirect_() { return "https://script.google.com/macros/d/" + ScriptApp.getScriptId() + "/usercallback"; }

/** The registration as it was kept: {id, redirect}, or null. A cell may read it, but not ask Google for the script's address. */
function deleminSaved_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(DELEMIN_OAUTH_CLIENT) || "null"); } catch (e) { return null; }
}

function deleminClient_() {
  var props = PropertiesService.getUserProperties(), redirect = deleminRedirect_(), saved = deleminSaved_();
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

/** POST to the token endpoint; keeps and returns the new pair, or {failed: status} (0 = no connection). */
function deleminToken_(params) {
  var res, body = null;
  try { res = UrlFetchApp.fetch(DELEMIN_BASE + "/api/public/oauth/token", { method: "post", payload: params, muteHttpExceptions: true }); } catch (e) { return { failed: 0 }; }   // no connection
  try { body = JSON.parse(res.getContentText()); } catch (e) { body = null; }
  if (res.getResponseCode() !== 200 || !body || !body.access_token || !body.refresh_token) return { failed: res.getResponseCode() };
  var t = { access: body.access_token, refresh: body.refresh_token, expires: Date.now() + (Number(body.expires_in) > 0 ? Number(body.expires_in) : 3600) * 1000 };
  PropertiesService.getUserProperties().setProperty(DELEMIN_OAUTH, JSON.stringify(t));
  return t;
}

function deleminTokens_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(DELEMIN_OAUTH) || "null"); } catch (e) { return null; }
}

/** Keeps the pair; false when Google lets this run keep nothing. In a cell, everybody the spreadsheet is shared with uses the owner's
 *  sign-in and cannot change it, and a renewal that is not kept would end the connection: the old token is refused the next time. */
function deleminKeep_(t) {
  t.mark = Utilities.getUuid();
  try { PropertiesService.getUserProperties().setProperty(DELEMIN_OAUTH, JSON.stringify(t)); } catch (e) { return false; }
  return (deleminTokens_() || {}).mark === t.mark;
}

/** The signed-in reader's access token, renewed when it has under a minute left (or when asked for afresh); null when not signed in. Many
 *  cells recalculate at once, so the renewal runs under the user lock and re-reads the pair first – a refresh token is used once. */
function deleminAccess_(afresh) {
  var t = deleminTokens_(), had = t && t.access;
  if (!t || !t.refresh) return null;
  if (!afresh && t.access && t.expires - Date.now() > 60000) return t.access;
  var lock = LockService.getUserLock();
  if (!lock.tryLock(20000)) throw new Error(deleminMsg_("delemin er optaget. Genberegn om lidt.", "delemin is busy. Recalculate shortly."));
  try {
    t = deleminTokens_();
    if (!t || !t.refresh) return null;
    if (t.access && t.expires - Date.now() > 60000 && !(afresh && t.access === had)) return t.access;
    if (!deleminKeep_(t)) throw deleminErr_("owner");
    var saved = deleminSaved_();
    var next = deleminToken_({ grant_type: "refresh_token", refresh_token: t.refresh, client_id: saved && saved.id ? saved.id : deleminClient_(), resource: DELEMIN_BASE + "/api/v1" });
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
  var t = deleminTokens_(), saved = deleminSaved_();
  PropertiesService.getUserProperties().deleteProperty(DELEMIN_OAUTH);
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

/** From the menu: forgets the figures and renews the sign-in, so the people the spreadsheet is shared with can fetch for another hour. */
function deleminFetchAgain() {
  deleminClearCache();
  deleminAccess_(true);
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
    var record = deleminRange_(selskab);
    return selskab.map(function (row) {
      return row.map(function (c) {
        if (c === "" || c === null) return "";
        try { return deleminFigure_(record(c), field, spec); } catch (e) { return "#N/A " + e.message; }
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
  var field = deleminField_(felt), rec = deleminRecord_(selskab), list = deleminByYear_(rec.statements);
  if (!list.length) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
  var newest = deleminEnd_(list[list.length - 1]);
  var to = til === "" || til === null || til === undefined ? newest : deleminYearOf_(list, deleminYear_(til));
  var from = fra === "" || fra === null || fra === undefined ? to - 4 : deleminYearOf_(list, deleminYear_(fra));
  if (from > to) { var t = from; from = to; to = t; }
  if (to - from > 39) throw new Error(deleminMsg_("Højst 40 år i én serie.", "At most 40 years in one series."));
  if (rec.truncated && to < deleminEnd_(list[0])) throw deleminFreeRows_(deleminEnd_(list[0]));
  var out = [], kind = null;
  // top_line: the whole row in the kind of the latest year in the range that reports one
  if (field === "top_line" || field === "top_line_dkk" || field === "top_line_kind") {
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
  var n = deleminNorm_(raw), key = deleminKeyOf_(n);
  if (key) return key;
  // »Omsætning i kroner«, "Revenue in DKK", revenue_dkk: an amount or a growth in kroner, whatever the accounts are in
  var m = /^(.+?)(?:ikroner|ikronor|ikr|inkroner|indkk|dkk)$/.exec(n), own = m && deleminKeyOf_(m[1]);
  if (own && !DELEMIN_NO_MONEY[own]) return own + "_dkk";
  throw new Error(deleminMsg_("Ukendt felt »" + raw + "«.", "Unknown field “" + raw + "”."));
}
function deleminKeyOf_(n) {
  var keys = Object.keys(DELEMIN_FIELDS);
  for (var pass = 0; pass < 2; pass++) {
    for (var i = 0; i < keys.length; i++) {
      var names = [keys[i]].concat(DELEMIN_FIELDS[keys[i]]);
      for (var j = 0; j < names.length; j++) {
        var m = deleminNorm_(names[j]);
        if (pass === 0 ? m === n : deleminLoose_(m) === deleminLoose_(n)) return keys[i];
      }
    }
  }
  return null;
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
  if (Array.isArray(raw)) {
    if (raw.length === 1 && raw[0].length === 1) return deleminCompany_(raw[0][0]);
    throw new Error(deleminMsg_("Angiv ét selskab – kun DELEMIN tager et område med flere.", "State one company – only DELEMIN takes a range of them."));
  }
  if (raw === null || raw === undefined || raw === "" || raw === 0) throw new Error(deleminMsg_("Angiv et selskab – CVR-nummer eller navn.", "State a company – CVR number or name."));
  var s = String(raw).trim(), digits = s.replace(/^dk[\s-]*/i, "").replace(/[\s.-]/g, "");
  if (/^\d+$/.test(digits)) {
    if (digits.length === 8 && Number(digits) >= 10000000) return { cvr: Number(digits) };
    throw new Error(deleminMsg_("»" + s + "« er ikke et CVR-nummer på 8 cifre.", "“" + s + "” is not an 8-digit CVR number."));
  }
  if (s.length < 2 || s.length > 100) throw new Error(deleminMsg_("Et selskabsnavn er på 2–100 tegn.", "A company name has 2–100 characters."));
  return { name: s };
}
function deleminCache_() { return CacheService.getUserCache(); }
function deleminGen_() { return PropertiesService.getUserProperties().getProperty("delemin.cacheGen") || "0"; }
function deleminKey_() {
  var access = deleminAccess_();   // #460: a signed-in reader's token wins over a pasted key
  if (access) return access;
  var props = PropertiesService.getUserProperties();
  var key = props.getProperty(DELEMIN_KEY);
  if (!key) throw new Error(deleminMsg_("Ikke forbundet. Vælg delemin → Log ind med delemin (eller Angiv API-nøgle). I et delt regneark er det ejeren, der skal gøre det.", "Not connected. Choose delemin → Sign in with delemin (or Set API key). In a shared spreadsheet, the owner does it."));
  return key;
}
// deleminAPI's error codes and the script's own, in Danish and English.
var DELEMIN_ERRORS = {
  not_found: ["Intet selskab med det CVR-nummer.", "No company with that CVR number."],
  invalid_key: ["API-nøglen er ugyldig eller tilbagekaldt.", "The API key is invalid or has been revoked."],
  signed_out: ["Du er logget ud af delemin. Vælg delemin → Log ind med delemin.", "You have been signed out of delemin. Choose delemin → Sign in with delemin."],
  owner: ["Regnearket er delt, og ejerens forbindelse til delemin skal fornyes. Ejeren skal gøre det: Vælg delemin → Hent tallene igen.", "The spreadsheet is shared, and its owner's connection to delemin must be renewed. The owner does it: Choose delemin → Fetch again."],
  rate_limited: ["For mange kald i minuttet. Genberegn om lidt.", "Too many calls this minute. Recalculate shortly."],
  quota_exceeded: ["Månedens kvote er brugt. Den nulstilles den 1.", "This month's quota is used up. It resets on the 1st."],
  daily_quota_exceeded: ["Dagens 100 gratis kald er brugt. Tælleren nulstilles ved midnat.", "Today's 100 free calls are used up. The count resets at midnight."],
  pool_empty: ["Kontoens kreditter er brugt for denne måned. Køb flere under Forbrug.", "The account's credits are used up for this month. Buy more under Usage."],
  cap_reached: ["Kontoens loft for købte kreditter er nået.", "The account's cap on bought credits has been reached."],
  trial_cap: ["Prøveperiodens kreditter er brugt. Vælg et abonnement på delemin.com.", "The trial's credits are used up. Choose a plan at delemin.com."],
  sandbox: ["En testnøgle (dlm_test_…) svarer kun om selskaberne i demo-datasættet. Log ind med delemin, eller brug en almindelig API-nøgle.", "A test key (dlm_test_…) answers only about the companies in the demo data set. Sign in with delemin, or use a regular API key."],
  network: ["Ingen forbindelse til delemin. Genberegn om lidt.", "No connection to delemin. Recalculate shortly."],
  time: ["Google giver en formel 30 sekunder. Genberegn for at hente resten.", "Google gives a formula 30 seconds. Recalculate to fetch the rest."],
  upstream: ["delemin svarede ikke som ventet. Prøv igen om lidt.", "delemin did not respond as expected. Try again shortly."]
};
function deleminErr_(code, status) {
  var pair = DELEMIN_ERRORS[/^sandbox/.test(code) ? "sandbox" : code] || DELEMIN_ERRORS.upstream;
  var e = new Error(deleminMsg_(pair[0], pair[1]));
  e.code = code;
  e.status = status;
  return e;
}
/** UrlFetchApp's own error: one that names the address is a lost connection; the others (a permission, Google's daily limit) say it themselves. */
function deleminFetchErr_(e) { return /delemin\.com/.test(e.message) ? deleminErr_("network") : e; }

function deleminRequest_(path, key) {
  return { url: DELEMIN_API + path, headers: { Authorization: "Bearer " + (key || deleminKey_()) }, muteHttpExceptions: true };
}
function deleminParse_(res) {
  var body = null, status = res.getResponseCode();
  try { body = JSON.parse(res.getContentText()); } catch (e) { /* not JSON */ }
  if (status === 200 && body && body.data !== undefined) return body;
  var code = body && body.error && body.error.code ? body.error.code : "upstream";
  if (status === 401) {
    var t = deleminTokens_();   // a refused sign-in is renewed at the next call – and forgotten if delemin refuses that too
    if (t && t.refresh) { t.expires = 0; code = deleminKeep_(t) ? "signed_out" : "owner"; }
  }
  throw deleminErr_(code, status);
}
function deleminGet_(path) {
  var req = deleminRequest_(path), res;
  try { res = UrlFetchApp.fetch(req.url, req); } catch (e) { throw deleminFetchErr_(e); }
  return deleminParse_(res);
}

// The name as it is written, in lower case and with single spaces: »Kvist+ ApS« and »Kvist ApS« can be two companies.
function deleminNameKey_(name) { return deleminGen_() + ":q:" + name.toLowerCase().replace(/\s+/g, " "); }
function deleminSearch_(name) { return "/companies?q=" + encodeURIComponent(name) + "&limit=5"; }
/** The best match of a search, kept six hours; »0« = nobody has the name, kept one hour. */
function deleminKeepName_(name, body) {
  var results = (body.data && body.data.results) || [];
  if (!results.length && body.data && body.data.base_form) results = body.data.base_form.results || [];
  var best = results.length ? String(results[0].cvr) : "0";
  deleminCache_().put(deleminNameKey_(name), best, best === "0" ? DELEMIN_FELT_TTL : DELEMIN_TTL);
  return best;
}
function deleminHit_(name, best) {
  if (best === "0") throw new Error(deleminMsg_("Intet selskab fundet for »" + name + "«.", "No company found for “" + name + "”."));
  return Number(best);
}
function deleminResolve_(company) {
  if (company.cvr) return company.cvr;
  return deleminHit_(company.name, deleminCache_().get(deleminNameKey_(company.name)) || deleminKeepName_(company.name, deleminGet_(deleminSearch_(company.name))));
}
function deleminRecordKey_(cvr) { return deleminGen_() + ":fin:" + cvr; }
/** The company's statements from read() (deleminAPI's answer), kept six hours; a company without any is kept one hour as an empty list. */
function deleminKeepRecord_(cvr, read) {
  var rec, ttl = DELEMIN_TTL;
  try {
    var body = read();
    rec = { cvr: cvr, statements: (body.data && body.data.statements) || [], truncated: !!(body.meta && body.meta.truncated) };
  } catch (e) {
    if (e.code !== "not_found") throw e;
    rec = { cvr: cvr, statements: [], truncated: false };
  }
  if (!rec.statements.length) ttl = DELEMIN_FELT_TTL;
  try { deleminCache_().put(deleminRecordKey_(cvr), JSON.stringify(rec), ttl); } catch (e) { /* over 100 KB: not cached */ }
  return rec;
}
function deleminRecord_(raw) {
  var cvr = deleminResolve_(deleminCompany_(raw)), hit = deleminCache_().get(deleminRecordKey_(cvr));
  return hit ? JSON.parse(hit) : deleminKeepRecord_(cvr, function () { return deleminGet_("/companies/" + cvr + "/financials"); });
}
/**
 * A range of companies: one search per name and one call per company, ten at a time (UrlFetchApp.fetchAll) – once, whatever
 * the answer is. Returns what a cell reads: its company's record, or the error the company was answered with. When the key, the
 * credits or a limit says no, nothing more is asked for; after DELEMIN_RANGE_SECONDS neither, because Google stops a formula
 * after 30 seconds and would show none of the figures – those fetched are kept, and the next recalculation takes the rest.
 */
function deleminRange_(rows) {
  var until = Date.now() + DELEMIN_RANGE_SECONDS * 1000, key = null, stop = null, cache = deleminCache_();
  var known = {};   // cache key → {v: value} or {err: error}
  function ask(items) {   // items: [{k: cache key, path, keep: read → value}]
    for (var i = 0; i < items.length; i += 10) {
      var batch = items.slice(i, i + 10), res = null;
      if (!stop && Date.now() > until) stop = deleminErr_("time");
      if (!stop) {
        key = key || deleminKey_();   // not connected: the whole formula says so
        try { res = UrlFetchApp.fetchAll(batch.map(function (x) { return deleminRequest_(x.path, key); })); } catch (e) { stop = deleminFetchErr_(e); }
      }
      batch.forEach(function (x, j) {
        try {
          if (!res) throw stop;
          known[x.k] = { v: x.keep(function () { return deleminParse_(res[j]); }) };
        } catch (e) {
          known[x.k] = { err: e };
          if (e.status === 401 || e.status === 402 || e.status === 429) stop = e;
        }
      });
    }
  }
  function each(what) {
    var items = [];
    rows.forEach(function (row) {
      row.forEach(function (c) {
        var item = null;
        if (c === "" || c === null) return;
        try { item = what(deleminCompany_(c)); } catch (e) { /* the cell says it */ }
        if (!item || known[item.k]) return;
        var hit = cache.get(item.k);
        known[item.k] = { v: hit ? item.read(hit) : null };
        if (!hit) items.push(item);
      });
    });
    ask(items);
  }
  function take(k) { if (known[k].err) throw known[k].err; return known[k].v; }
  function cvrOf(company) { return company.cvr || deleminHit_(company.name, take(deleminNameKey_(company.name))); }
  each(function (company) {
    return company.cvr ? null : { k: deleminNameKey_(company.name), path: deleminSearch_(company.name), read: String,
      keep: function (read) { return deleminKeepName_(company.name, read()); } };
  });
  each(function (company) {
    var cvr = cvrOf(company);
    return { k: deleminRecordKey_(cvr), path: "/companies/" + cvr + "/financials", read: JSON.parse,
      keep: function (read) { return deleminKeepRecord_(cvr, read); } };
  });
  return function (raw) { return take(deleminRecordKey_(cvrOf(deleminCompany_(raw)))); };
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
// growth only between two years that can be set against each other: the same currency and kind of accounts, 11–13 months in both, one after the other
function deleminDays_(from, to) { var a = Date.parse(from || ""), b = Date.parse(to || ""); return isNaN(a) || isNaN(b) ? null : Math.round((b - a) / 86400000); }
function deleminFullYear_(st) { var d = deleminDays_(st.period_start, st.period_end); return d === null || (d >= 333 && d <= 396); }
function deleminComparable_(st, prev) {
  var apart = deleminDays_(prev.period_end, st.period_end);
  return String(st.currency || "DKK").toUpperCase() === String(prev.currency || "DKK").toUpperCase() && !(st.scope && prev.scope && st.scope !== prev.scope)
    && deleminFullYear_(st) && deleminFullYear_(prev) && (apart === null || Math.abs(apart / 365.25 - 1) <= 0.3);
}
function deleminGrowth_(st, prev, k) { var a = deleminItem_(st, k), b = deleminItem_(prev, k); return a !== null && b !== null && b > 0 && deleminComparable_(st, prev) ? a / b - 1 : null; }
function deleminEbitda_(st) {
  if (st && st.ebitda !== undefined && st.ebitda !== null) return deleminNum_(st.ebitda);
  var e = deleminItem_(st, "ebit"), d = deleminItem_(st, "depreciation");
  return e !== null && d !== null ? e + Math.abs(d) : null;
}
/** The statement in whole kroner by the rates deleminAPI gives with it, as the company page works them out: the year's average for the result, the
 *  closing rate for the balance sheet. It keeps the currency it was filed in, so growth never runs from one currency to another. null = no rate. */
function deleminKroner_(st) {
  if (!st || String(st.currency || "DKK").toUpperCase() === "DKK") return st;
  var flow = deleminNum_(st.dkk_rate_average), stock = deleminNum_(st.dkk_rate_closing), items = {}, ebitda = deleminNum_(st.ebitda);
  if (flow === null || stock === null) return null;
  Object.keys(st.items || {}).forEach(function (k) {
    var v = deleminItem_(st, k);
    items[k] = v === null || k === "employees" ? v : Math.round(v * (DELEMIN_STANDING[k] ? stock : flow));
  });
  return { period_start: st.period_start, period_end: st.period_end, currency: st.currency, scope: st.scope, items: items, ebitda: ebitda === null ? null : Math.round(ebitda * flow) };
}
function deleminValue_(key, st, prev, kind) {
  if (/_dkk$/.test(key)) {
    st = deleminKroner_(st); prev = deleminKroner_(prev); key = key.slice(0, -4);
    if (!st) return null;
  }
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
function deleminFreeRows_(first) { return new Error(deleminMsg_("Gratis-nøgler giver de nyeste 10 regnskabsår (fra " + first + "). Ældre år kræver Pro eller Team.", "Free keys return the newest 10 financial years (from " + first + "). Older years require Pro or Team.")); }
function deleminFigure_(rec, key, spec) {
  var list = deleminByYear_(rec.statements);
  if (!list.length) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
  var newest = deleminEnd_(list[list.length - 1]);
  var first = deleminEnd_(list[0]);
  if (rec.truncated && (spec.year !== undefined ? spec.year < first : spec.latest > list.length - 1)) throw deleminFreeRows_(first);
  var i = -1;
  if (spec.year !== undefined) { for (var k = 0; k < list.length; k++) if (deleminEnd_(list[k]) === spec.year) i = k; }
  else i = list.length - 1 - spec.latest;
  if (i < 0 || i >= list.length) throw new Error(deleminMsg_("Intet regnskab for " + (spec.year !== undefined ? spec.year : -spec.latest) + ". delemin har " + deleminEnd_(list[0]) + "–" + newest + ".", "No statement for " + (spec.year !== undefined ? spec.year : -spec.latest) + ". delemin has " + deleminEnd_(list[0]) + "–" + newest + "."));
  var v = deleminValue_(key, list[i], i > 0 ? list[i - 1] : null);
  if (v === null && /_dkk$/.test(key) && !deleminKroner_(list[i])) throw new Error(deleminMsg_("Danmarks Nationalbank har ingen kurs for " + list[i].currency + ", som regnskabet er i.", "Danmarks Nationalbank has no rate for " + list[i].currency + ", the currency of the accounts."));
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
    if (e.code === "not_found" && statements) throw new Error(deleminMsg_("delemin har ingen regnskaber for selskabet.", "delemin has no statements for the company."));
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
  var paid = function () { return new Error(deleminMsg_(label + (day ? " for dette år" : "") + " kræver Pro eller Team.", labelEn + (day ? " for this year" : "") + " requires Pro or Team.")); };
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
