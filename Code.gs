/**
 * GlobalCostCalc — 2026–2027 Google Sheets Custom Functions (Code.gs)
 * Powered by GlobalCostCalc's free zero-auth REST API:
 *   https://globalcostcalc.com/api/v1/calculate
 *
 * Interactive calculators & offline templates:
 *   - Import Duty & Landed Cost: https://globalcostcalc.com/
 *   - Freelance / 1099 Tax:      https://globalcostcalc.com/freelance-tax/
 *   - S-Corp vs. LLC Savings:    https://globalcostcalc.com/scorp-vs-llc/
 *   - Marketplace Seller Margin: https://globalcostcalc.com/marketplace-fees/
 *   - Spreadsheet Templates:     https://globalcostcalc.com/templates/
 *   - Public REST API Docs:      https://globalcostcalc.com/api-docs/
 *
 * Caching & Quota Protection:
 *   - Every successful API response is cached for 6 hours (21,600 seconds) via
 *     CacheService.getScriptCache() using a deterministic SHA-256 cache key.
 *   - Query parameters are sorted alphabetically so identical logical calls hit
 *     both Google Apps Script script cache (6h) and Cloudflare edge cache (1h).
 *   - Blank required inputs immediately return "" with zero HTTP calls, so
 *     dragging formulas down empty template rows never wastes requests.
 *
 * License: MIT (https://github.com/evanspirk-art/globalcostcalc-sheets-formulas)
 * Contact: contact@globalcostcalc.com
 */

var GCC_API_ENDPOINT_ = 'https://globalcostcalc.com/api/v1/calculate';
var GCC_CACHE_TTL_SECONDS_ = 21600; // 6 hours (Google Apps Script CacheService maximum)
var GCC_CACHE_PREFIX_ = 'gcc_v1_';

var GCC_DUTY_DESTS_ = ['US', 'DE', 'FR', 'ES', 'UK', 'JP', 'AU'];
var GCC_INCOTERMS_ = ['FOB', 'CIF', 'DDP', 'EXW'];
var GCC_FREELANCE_COUNTRIES_ = ['US', 'GB', 'ES', 'FR', 'DE', 'JP'];
var GCC_MARKETPLACE_PRESETS_ = ['US_MKT', 'DE_MKT', 'ES_MKT', 'FR_MKT', 'JP_MKT'];
var GCC_MARKETPLACE_CHANNELS_ = ['amazon', 'shopify', 'etsy', 'tiktok'];
var GCC_ZERO_TAX_US_STATES_ = ['TX', 'FL', 'WA', 'NV', 'TN', 'WY', 'SD', 'AK', 'NH'];
var GCC_FLAT_US_STATE_RATES_ = {
  PA: 3.07,
  NC: 3.49,
  CO: 4.4,
  IL: 4.95,
  GA: 4.99
};

/**
 * Calculates 2026–2027 landed cost per unit including customs duty, VAT/GST,
 * CBP FY2027 MPF, EU €3+€2 rules, UK £135 waiver, AU ABF fees, and freight.
 *
 * @param {number} unitCost Unit product cost in destination currency (e.g. 45).
 * @param {number} [qty=1] Number of units in the shipment (default 1).
 * @param {string} [dest="US"] Destination country: US, DE, FR, ES, UK, JP, or AU.
 * @param {string} [origin="CN"] 2-letter origin ISO country code (e.g. CN, VN, MX).
 * @param {number} [shipping=0] Total freight & shipping cost for the shipment.
 * @param {number} [baseDuty] Base customs duty rate % (blank uses country default).
 * @param {number} [extraTariff=0] Additional tariff % (e.g. 25 for Section 301).
 * @param {string} [incoterm="FOB"] Incoterm: FOB, CIF, DDP, or EXW.
 * @return {number} Landed cost per unit in destination currency.
 * @customfunction
 */
function LANDED_COST_2027(unitCost, qty, dest, origin, shipping, baseDuty, extraTariff, incoterm) {
  var params = buildDutyParams_(unitCost, qty, dest, origin, shipping, baseDuty, extraTariff, incoterm);
  if (params === null) return '';
  params.field = 'landedCostPerUnit';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2026–2027 total shipment landed cost (goods + freight + duty + import tax + fees).
 *
 * @param {number} unitCost Unit product cost in destination currency (e.g. 45).
 * @param {number} [qty=1] Number of units in the shipment (default 1).
 * @param {string} [dest="US"] Destination country: US, DE, FR, ES, UK, JP, or AU.
 * @param {string} [origin="CN"] 2-letter origin ISO country code (e.g. CN, VN, MX).
 * @param {number} [shipping=0] Total freight & shipping cost for the shipment.
 * @param {number} [baseDuty] Base customs duty rate % (blank uses country default).
 * @param {number} [extraTariff=0] Additional tariff % (e.g. 25 for Section 301).
 * @param {string} [incoterm="FOB"] Incoterm: FOB, CIF, DDP, or EXW.
 * @return {number} Total shipment landed cost in destination currency.
 * @customfunction
 */
function TOTAL_LANDED_COST_2027(unitCost, qty, dest, origin, shipping, baseDuty, extraTariff, incoterm) {
  var params = buildDutyParams_(unitCost, qty, dest, origin, shipping, baseDuty, extraTariff, incoterm);
  if (params === null) return '';
  params.field = 'totalLandedCost';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2026–2027 total customs import duty for a shipment (excluding VAT/GST and broker fees).
 *
 * @param {number} unitCost Unit product cost in destination currency (e.g. 45).
 * @param {number} [qty=1] Number of units in the shipment (default 1).
 * @param {string} [dest="US"] Destination country: US, DE, FR, ES, UK, JP, or AU.
 * @param {string} [origin="CN"] 2-letter origin ISO country code (e.g. CN, VN, MX).
 * @param {number} [baseDuty] Base customs duty rate % (blank uses country default).
 * @param {number} [extraTariff=0] Additional tariff % (e.g. 25 for Section 301).
 * @return {number} Total customs import duty in destination currency.
 * @customfunction
 */
function IMPORT_DUTY_2027(unitCost, qty, dest, origin, baseDuty, extraTariff) {
  var params = buildDutyParams_(unitCost, qty, dest, origin, 0, baseDuty, extraTariff, 'FOB');
  if (params === null) return '';
  params.field = 'dutyTotal';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2026–2027 annual freelance / self-employed net take-home pay after income tax,
 * social security / SE tax, and health premiums across 6 countries.
 *
 * @param {number} gross Annual gross freelance revenue in local currency (e.g. 150000).
 * @param {number} [expenses=0] Annual deductible business expenses (default 0).
 * @param {string} [country="US"] Country code: US, GB (or UK), ES, FR, DE, or JP.
 * @param {string} [usState=""] Optional US state code when country is US (e.g. CA, NY, TX, FL, PA).
 * @param {number|string} [taxYear=2027] Tax year: 2027 (default) or 2026.
 * @return {number} Annual net take-home pay in local currency.
 * @customfunction
 */
function FREELANCE_NET_2027(gross, expenses, country, usState, taxYear) {
  var params = buildFreelanceParams_(gross, expenses, country, usState, taxYear);
  if (params === null) return '';
  params.field = 'netTakeHomeAnnual';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2026–2027 total annual freelance / self-employed taxes, social security, and health reserve.
 *
 * @param {number} gross Annual gross freelance revenue in local currency (e.g. 150000).
 * @param {number} [expenses=0] Annual deductible business expenses (default 0).
 * @param {string} [country="US"] Country code: US, GB (or UK), ES, FR, DE, or JP.
 * @param {string} [usState=""] Optional US state code when country is US (e.g. CA, NY, TX, FL, PA).
 * @param {number|string} [taxYear=2027] Tax year: 2027 (default) or 2026.
 * @return {number} Total annual taxes, social security, and health contributions.
 * @customfunction
 */
function FREELANCE_TAX_2027(gross, expenses, country, usState, taxYear) {
  var params = buildFreelanceParams_(gross, expenses, country, usState, taxYear);
  if (params === null) return '';
  params.field = 'totalTaxesAndSocial';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2026–2027 annual net tax savings of an S-Corp (Form 1120-S) vs. Single-Member LLC
 * (Schedule C), including IRS Rev. Proc. 2026-35 brackets, $192,300 SSA cap, and Section 199A QBI impact.
 *
 * @param {number} netProfit Annual net business profit before owner salary (e.g. 150000).
 * @param {number} [w2Salary] Owner reasonable W-2 salary (blank uses 45% benchmark, min $40k).
 * @param {string} [state="AVG"] US state preset: TX, FL, WA, CA, NY, PA, NC, CO, IL, GA, or AVG.
 * @param {number} [scorpOverhead=2500] Annual payroll + 1120-S CPA overhead (default 2500).
 * @param {number|string} [taxYear=2027] Tax year: 2027 (default) or 2026.
 * @return {number} Annual net S-Corp savings vs. LLC in USD (negative if LLC wins).
 * @customfunction
 */
function SCORP_SAVINGS_2027(netProfit, w2Salary, state, scorpOverhead, taxYear) {
  var profitVal = unwrapScalar_(netProfit, 'netProfit');
  if (isBlank_(profitVal)) return '';
  var cleanProfit = parseNumber_(profitVal, 'netProfit', 0, 5000000);

  var params = {
    tool: 'scorp',
    format: 'value',
    field: 'netSavings',
    profit: cleanProfit,
    taxYear: parseTaxYear_(taxYear)
  };

  var salVal = unwrapScalar_(w2Salary, 'w2Salary');
  if (!isBlank_(salVal)) {
    params.w2Salary = parseNumber_(salVal, 'w2Salary', 0, 5000000);
  }

  var stateVal = unwrapScalar_(state, 'state');
  var cleanState = isBlank_(stateVal) ? 'AVG' : String(stateVal).trim().toUpperCase();
  if (cleanState !== 'AVG' && !/^[A-Z]{2}$/.test(cleanState)) {
    throw new Error('Invalid state "' + cleanState + '". Use a 2-letter US state code (e.g. TX, CA, NY) or AVG.');
  }
  params.state = cleanState;
  if (cleanState !== 'TX' && GCC_ZERO_TAX_US_STATES_.indexOf(cleanState) !== -1) {
    params.stateTaxPct = 0;
  }

  var ovhVal = unwrapScalar_(scorpOverhead, 'scorpOverhead');
  if (!isBlank_(ovhVal)) {
    params.scorpOverhead = parseNumber_(ovhVal, 'scorpOverhead', 0, 50000);
  }

  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Identifies the highest-profit e-commerce channel (amazon, shopify, etsy, or tiktok)
 * using 2027 fee schedules (including Jan 15, 2027 Amazon US FBA $5.59 benchmark).
 *
 * @param {number} sellingPrice Retail selling price per unit (e.g. 49).
 * @param {number} landedCost Landed unit cost / COGS per unit (e.g. 13).
 * @param {string} [preset="US_MKT"] Regional preset: US_MKT, DE_MKT, ES_MKT, FR_MKT, or JP_MKT.
 * @return {string} Winning channel ID ("amazon", "shopify", "etsy", or "tiktok").
 * @customfunction
 */
function MARKETPLACE_BEST_CHANNEL_2027(sellingPrice, landedCost, preset) {
  var params = buildMarketplaceParams_(sellingPrice, landedCost, preset);
  if (params === null) return '';
  params.field = 'bestChannelId';
  return fetchGlobalCostCalc_(params, 'string');
}

/**
 * Calculates the highest unit net profit across Amazon FBA, Shopify DTC, Etsy, and TikTok Shop
 * using 2027 fee schedules.
 *
 * @param {number} sellingPrice Retail selling price per unit (e.g. 49).
 * @param {number} landedCost Landed unit cost / COGS per unit (e.g. 13).
 * @param {string} [preset="US_MKT"] Regional preset: US_MKT, DE_MKT, ES_MKT, FR_MKT, or JP_MKT.
 * @return {number} Highest net profit per unit across the 4 channels.
 * @customfunction
 */
function MARKETPLACE_BEST_PROFIT_2027(sellingPrice, landedCost, preset) {
  var params = buildMarketplaceParams_(sellingPrice, landedCost, preset);
  if (params === null) return '';
  params.field = 'bestNetProfit';
  return fetchGlobalCostCalc_(params, 'number');
}

/**
 * Calculates 2027 net profit margin % for a specific marketplace channel ("amazon", "shopify",
 * "etsy", "tiktok") or the best channel when channel is omitted or "best".
 *
 * @param {number} sellingPrice Retail selling price per unit (e.g. 49).
 * @param {number} landedCost Landed unit cost / COGS per unit (e.g. 13).
 * @param {string} [channel="best"] Channel: amazon, shopify, etsy, tiktok, or best (default).
 * @param {string} [preset="US_MKT"] Regional preset: US_MKT, DE_MKT, ES_MKT, FR_MKT, or JP_MKT.
 * @return {number} Net profit margin in percentage points (e.g. 34.1 means 34.1%).
 * @customfunction
 */
function MARKETPLACE_MARGIN_2027(sellingPrice, landedCost, channel, preset) {
  var params = buildMarketplaceParams_(sellingPrice, landedCost, preset);
  if (params === null) return '';
  var chVal = unwrapScalar_(channel, 'channel');
  var cleanCh = isBlank_(chVal) ? 'best' : String(chVal).trim().toLowerCase();
  if (cleanCh === 'best') {
    params.field = 'bestNetMarginPct';
  } else if (GCC_MARKETPLACE_CHANNELS_.indexOf(cleanCh) !== -1) {
    params.field = 'byId.' + cleanCh + '.netMarginPct';
  } else {
    throw new Error('Invalid channel "' + cleanCh + '". Use amazon, shopify, etsy, tiktok, or best.');
  }
  return fetchGlobalCostCalc_(params, 'number');
}

/* ========================================================================== *
 * Internal Helpers (trailing underscore hides helpers from Apps Script menus)
 * ========================================================================== */

function buildDutyParams_(unitCost, qty, dest, origin, shipping, baseDuty, extraTariff, incoterm) {
  var costVal = unwrapScalar_(unitCost, 'unitCost');
  if (isBlank_(costVal)) return null;
  var cleanCost = parseNumber_(costVal, 'unitCost', 0, 100000000);

  var qtyVal = unwrapScalar_(qty, 'qty');
  var cleanQty = isBlank_(qtyVal) ? 1 : parseNumber_(qtyVal, 'qty', 1, 10000000);

  var destVal = unwrapScalar_(dest, 'dest');
  var cleanDest = isBlank_(destVal) ? 'US' : String(destVal).trim().toUpperCase();
  if (cleanDest === 'GB') cleanDest = 'UK';
  if (GCC_DUTY_DESTS_.indexOf(cleanDest) === -1) {
    throw new Error('Unsupported dest "' + cleanDest + '". Use US, DE, FR, ES, UK, JP, or AU.');
  }

  var originVal = unwrapScalar_(origin, 'origin');
  var cleanOrigin = isBlank_(originVal) ? 'CN' : String(originVal).trim().toUpperCase();
  if (!/^[A-Z]{2}$/.test(cleanOrigin)) {
    throw new Error('Invalid origin "' + cleanOrigin + '". Use a 2-letter ISO code (e.g. CN, VN, MX).');
  }

  var shipVal = unwrapScalar_(shipping, 'shipping');
  var cleanShip = isBlank_(shipVal) ? 0 : parseNumber_(shipVal, 'shipping', 0, 100000000);

  var extraVal = unwrapScalar_(extraTariff, 'extraTariff');
  var cleanExtra = isBlank_(extraVal) ? 0 : parseNumber_(extraVal, 'extraTariff', 0, 500);

  var incoVal = unwrapScalar_(incoterm, 'incoterm');
  var cleanInco = isBlank_(incoVal) ? 'FOB' : String(incoVal).trim().toUpperCase();
  if (GCC_INCOTERMS_.indexOf(cleanInco) === -1) {
    throw new Error('Unsupported incoterm "' + cleanInco + '". Use FOB, CIF, DDP, or EXW.');
  }

  var params = {
    tool: 'duty',
    format: 'value',
    dest: cleanDest,
    origin: cleanOrigin,
    unitCost: cleanCost,
    qty: cleanQty,
    shipping: cleanShip,
    extraTariff: cleanExtra,
    incoterm: cleanInco
  };

  var baseVal = unwrapScalar_(baseDuty, 'baseDuty');
  if (!isBlank_(baseVal)) {
    params.baseDuty = parseNumber_(baseVal, 'baseDuty', 0, 200);
  }

  return params;
}

function buildFreelanceParams_(gross, expenses, country, usState, taxYear) {
  var grossVal = unwrapScalar_(gross, 'gross');
  if (isBlank_(grossVal)) return null;
  var cleanGross = parseNumber_(grossVal, 'gross', 0, 100000000);

  var expVal = unwrapScalar_(expenses, 'expenses');
  var cleanExpenses = isBlank_(expVal) ? 0 : parseNumber_(expVal, 'expenses', 0, 100000000);

  var countryVal = unwrapScalar_(country, 'country');
  var cleanCountry = isBlank_(countryVal) ? 'US' : String(countryVal).trim().toUpperCase();
  if (cleanCountry === 'UK') cleanCountry = 'GB';
  if (GCC_FREELANCE_COUNTRIES_.indexOf(cleanCountry) === -1) {
    throw new Error('Unsupported country "' + cleanCountry + '". Use US, GB, ES, FR, DE, or JP.');
  }

  var params = {
    tool: 'freelance',
    format: 'value',
    country: cleanCountry,
    taxYear: parseTaxYear_(taxYear),
    gross: cleanGross,
    expenses: cleanExpenses
  };

  var stVal = unwrapScalar_(usState, 'usState');
  if (!isBlank_(stVal) && cleanCountry === 'US') {
    var cleanState = String(stVal).trim().toUpperCase();
    if (!/^[A-Z]{2}$/.test(cleanState)) {
      throw new Error('Invalid usState "' + cleanState + '". Use a 2-letter US state code (e.g. CA, NY, TX).');
    }
    params.usState = cleanState;
    if (GCC_ZERO_TAX_US_STATES_.indexOf(cleanState) !== -1) {
      params.extraTaxPct = 0;
    } else if (Object.prototype.hasOwnProperty.call(GCC_FLAT_US_STATE_RATES_, cleanState)) {
      params.extraTaxPct = GCC_FLAT_US_STATE_RATES_[cleanState];
    }
  }

  return params;
}

function buildMarketplaceParams_(sellingPrice, landedCost, preset) {
  var priceVal = unwrapScalar_(sellingPrice, 'sellingPrice');
  var costVal = unwrapScalar_(landedCost, 'landedCost');
  if (isBlank_(priceVal) || isBlank_(costVal)) return null;

  var cleanPrice = parseNumber_(priceVal, 'sellingPrice', 0.01, 100000000);
  var cleanCost = parseNumber_(costVal, 'landedCost', 0, 100000000);

  var presetVal = unwrapScalar_(preset, 'preset');
  var cleanPreset = isBlank_(presetVal) ? 'US_MKT' : String(presetVal).trim().toUpperCase();
  if (/^(US|DE|ES|FR|JP)$/.test(cleanPreset)) {
    cleanPreset = cleanPreset + '_MKT';
  }
  if (GCC_MARKETPLACE_PRESETS_.indexOf(cleanPreset) === -1) {
    throw new Error('Unsupported preset "' + cleanPreset + '". Use US_MKT, DE_MKT, ES_MKT, FR_MKT, or JP_MKT.');
  }

  return {
    tool: 'marketplace',
    format: 'value',
    preset: cleanPreset,
    price: cleanPrice,
    landedCost: cleanCost
  };
}

function unwrapScalar_(val, name) {
  if (Array.isArray(val)) {
    if (val.length === 1 && Array.isArray(val[0]) && val[0].length === 1) {
      return val[0][0];
    }
    throw new Error('Pass a single cell value (not a multi-cell range) for "' + name + '".');
  }
  return val;
}

function isBlank_(val) {
  return val === undefined || val === null || (typeof val === 'string' && val.trim() === '');
}

function parseNumber_(val, name, min, max) {
  var n = typeof val === 'number' ? val : Number(String(val).replace(/[$,%\s,]/g, ''));
  if (!isFinite(n)) {
    throw new Error('Parameter "' + name + '" must be a valid number.');
  }
  if (n < min || n > max) {
    throw new Error('Parameter "' + name + '" must be between ' + min + ' and ' + max + '.');
  }
  return n;
}

function parseTaxYear_(val) {
  var raw = unwrapScalar_(val, 'taxYear');
  if (isBlank_(raw)) return '2027';
  var s = String(raw).trim();
  if (s === '2026' || s === '2027') return s;
  throw new Error('Unsupported taxYear "' + s + '". Use 2026 or 2027.');
}

function buildCanonicalUrl_(params) {
  var keys = Object.keys(params).sort();
  var parts = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    var v = params[k];
    if (v !== undefined && v !== null && v !== '') {
      parts.push(encodeURIComponent(k) + '=' + encodeURIComponent(String(v)));
    }
  }
  return GCC_API_ENDPOINT_ + '?' + parts.join('&');
}

function makeCacheKey_(url) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, url, Utilities.Charset.UTF_8);
  return GCC_CACHE_PREFIX_ + Utilities.base64EncodeWebSafe(digest);
}

function fetchGlobalCostCalc_(params, expectedType) {
  var url = buildCanonicalUrl_(params);
  var cacheKey = makeCacheKey_(url);
  var cache = null;

  try {
    cache = CacheService.getScriptCache();
    if (cache) {
      var cached = cache.get(cacheKey);
      if (cached !== null) {
        return parseReturnValue_(cached, expectedType);
      }
    }
  } catch (e) {
    cache = null;
  }

  var response = UrlFetchApp.fetch(url, {
    method: 'get',
    muteHttpExceptions: true,
    headers: {
      'Accept': 'text/plain, application/json'
    }
  });

  var status = response.getResponseCode();
  var body = response.getContentText().trim();

  if (status === 429) {
    throw new Error('GlobalCostCalc API rate limit reached. Wait 1 minute and retry.');
  }
  if (status !== 200) {
    var detail = 'HTTP ' + status;
    try {
      var errObj = JSON.parse(body);
      if (errObj && errObj.error) detail = errObj.error;
    } catch (ignore) {}
    throw new Error('GlobalCostCalc API error: ' + detail);
  }

  var parsed = parseReturnValue_(body, expectedType);

  if (cache) {
    try {
      cache.put(cacheKey, String(body), GCC_CACHE_TTL_SECONDS_);
    } catch (ignore) {}
  }

  return parsed;
}

function parseReturnValue_(raw, expectedType) {
  if (expectedType === 'number') {
    var num = Number(raw);
    if (!isFinite(num)) {
      throw new Error('Unexpected non-numeric API response: "' + raw + '".');
    }
    return num;
  }
  return String(raw);
}
