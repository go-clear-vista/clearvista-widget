// =====================================================
// PRICE CHECK MODE (2026-12-16)
// Opened by the "Price Check" Client Script on a Sales Quote (Edit or
// Create/Clone page) with { action: "price_check", lines: [...] }.
// Looks up each line's current price at the distributor it was quoted from,
// shows what changed, and returns the user's choice to the Client Script:
//   keep    - leave the quote alone
//   update  - new MSRP, cost and discount for every changed line (margin % kept)
//   manual  - only flag the changed lines; the user edits them
// The Client Script writes into the unsaved form; nothing is saved here.
// Plan: clearvista-product-catalog/docs/quote-price-refresh-plan.md
//
// Uses from widget.js: engQuoteFetchRows, engQuoteMpnVariants,
// engQuoteMatchKey, engQuoteMfrMatches, ENG_QUOTE_MPN_COLUMNS,
// ENG_QUOTE_BATCH_SIZE, mapUniversalRow, liveCostLookup, escapeHtml.
// =====================================================

// Vendor_Lookup ids written by cs-dist-search-popup.js (buildQuoteRow).
// Any other vendor is a Vendor Direct manufacturer account (Snap One, ...).
const PC_VENDOR_DISTRIBUTOR = {
    '5439147000009501607': 'ingram',
    '5439147000006794722': 'tdsynnex',
    '5439147000009502488': 'sonypro',
    '5439147000006675221': 'sonyconsumer',
    '5439147000006633030': 'adi',
    '5439147000009501602': 'almo',
    '5439147000013510011': 'teledynamics',
    '5439147000009504387': 'dandh'
};

const PC_DIST_LABEL = {
    ingram: 'Ingram Micro',
    tdsynnex: 'TD Synnex',
    sonypro: 'Sony Pro',
    sonyconsumer: 'Sony Consumer',
    adi: 'ADI',
    almo: 'Almo',
    teledynamics: 'Teledynamics',
    dandh: 'D&H',
    vendordirect: 'Vendor Direct'
};

// Product fields holding the distributor's own SKU (set by the create functions)
const PC_SKU_FIELD = {
    ingram: 'Ingram_Micro_SKU',
    tdsynnex: 'TDSynnex_SKU',
    sonypro: 'TDSynnex_SKU',
    sonyconsumer: 'TDSynnex_SKU',
    adi: 'ADI_SKU',
    almo: 'Almo_SKU',
    teledynamics: 'Teledynamics_SKU',
    dandh: 'D_H_SKU'
};

// Most live price calls in one Price Check (user-triggered, see pcCheckLive)
const PC_LIVE_LIMIT = 25;

const pcState = {
    quote: {},
    lines: [],          // from the Client Script, plus product/lookup results
    liveRunning: false,
    liveDone: false
};

function pcDistributorFor(vendorId) {
    if (!vendorId) return null;
    return PC_VENDOR_DISTRIBUTOR[String(vendorId)] || 'vendordirect';
}

function pcRound2(n) {
    return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}

function pcNum(v) {
    const n = parseFloat(v);
    return Number.isFinite(n) ? n : 0;
}

function pcMoney(n) {
    if (n === null || n === undefined || !Number.isFinite(Number(n))) return '-';
    return '$' + Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function pcPct(n) {
    if (n === null || n === undefined || !Number.isFinite(n)) return '-';
    return (n * 100).toFixed(1) + '%';
}

/**
 * New List_Price / Unit_Cost_1 / Discount for one quote line, keeping its
 * margin %. Quoted_Items.Discount is a dollar amount for the whole line, so
 * the math works per unit and converts back with qty.
 *   line:    { qty, listPrice, unitCost, discount }   (values on the quote)
 *   current: { msrp, cost }                           (price sheet / live)
 * Returns the new values, before/after sell and margin, and flags.
 */
function repriceLine(line, current) {
    const qty = pcNum(line.qty) > 0 ? pcNum(line.qty) : 1;
    const oldList = pcNum(line.listPrice);
    const oldCost = pcNum(line.unitCost);
    const oldDisc = pcNum(line.discount);
    const oldSell = pcRound2((oldList * qty - oldDisc) / qty);
    const flags = [];

    const newCost = pcRound2(pcNum(current.cost));
    let newMsrp = pcRound2(pcNum(current.msrp));
    if (newMsrp <= 0) {
        newMsrp = oldList;
        if (newMsrp > 0) flags.push('No MSRP in the price sheet - kept the quoted list price');
    }

    const oldMargin = oldSell > 0 ? (oldSell - oldCost) / oldSell : null;
    let newSell;
    if (oldCost > 0 && oldSell > 0 && oldMargin < 1) {
        newSell = pcRound2(newCost / (1 - oldMargin));
    } else {
        // Margin can't be carried over: keep the line's discount % off MSRP instead
        const discPct = oldList > 0 ? oldDisc / (oldList * qty) : 0;
        newSell = pcRound2((newMsrp > 0 ? newMsrp : oldSell) * (1 - discPct));
        flags.push(oldCost <= 0
            ? 'Quoted cost was $0 - kept the discount % instead of the margin'
            : 'Quoted sell price was $0 - kept the discount % instead of the margin');
    }

    let listPrice = newMsrp;
    if (listPrice <= 0) {
        // No MSRP anywhere: list at the sell price with no discount
        listPrice = newSell;
        if (newSell > 0) flags.push('No MSRP - list price set to the sell price');
    } else if (newSell > listPrice) {
        const capped = (listPrice - newCost) / listPrice;
        flags.push(`Sell price capped at MSRP - margin ${pcPct(oldMargin)} -> ${pcPct(capped)}`);
        newSell = listPrice;
    }

    const discount = Math.max(0, pcRound2((listPrice - newSell) * qty));
    const sellEach = pcRound2((listPrice * qty - discount) / qty);
    const newMargin = sellEach > 0 ? (sellEach - newCost) / sellEach : null;
    if (newCost > 0 && newMargin !== null && newMargin < 0.05) {
        flags.push(`Margin ${pcPct(newMargin)} is under 5%`);
    }

    return {
        qty,
        old: { listPrice: oldList, unitCost: oldCost, discount: oldDisc, sellEach: oldSell, margin: oldMargin },
        next: { listPrice, unitCost: newCost, discount, sellEach, margin: newMargin },
        costChanged: Math.abs(newCost - oldCost) >= 0.01,
        msrpChanged: Math.abs(listPrice - oldList) >= 0.01,
        flags
    };
}

// =====================================================
// ENTRY POINT (called from widget.js PageLoad)
// =====================================================
function startPriceCheck(pageData) {
    pcState.quote = pageData.quote || {};
    pcState.lines = (pageData.lines || []).map(l => ({
        row: l.row,
        productId: l.product_id || null,
        productName: l.product_name || '',
        productCode: l.product_code || '',
        description: l.description || '',
        qty: pcNum(l.qty) || 1,
        listPrice: pcNum(l.list_price),
        unitCost: pcNum(l.unit_cost),
        discount: pcNum(l.discount),
        vendorId: l.vendor_id || null,
        vendorName: l.vendor_name || '',
        dist: pcDistributorFor(l.vendor_id),
        status: 'pending',     // pending | checked | not_found | skipped | failed
        reason: '',
        match: null,           // mapped product row from the price sheet
        current: null,         // { msrp, cost, live }
        reprice: null
    }));
    pcState.liveRunning = false;
    pcState.liveDone = false;

    document.body.classList.add('price-check-active');
    const view = document.getElementById('priceCheckView');
    if (view) view.style.display = 'flex';
    pcRender();
    pcRun().catch(err => {
        console.error('[PriceCheck] failed:', err);
        pcSetStatus('Price Check failed: ' + (err && err.message ? err.message : err), 'error');
    });
}

function pcSetStatus(text, type) {
    const el = document.getElementById('pcStatus');
    if (!el) return;
    el.textContent = text;
    el.className = 'pc-status pc-status-' + (type || 'info');
}

async function pcRun() {
    const lines = pcState.lines;
    lines.forEach(l => {
        if (!l.productId) { l.status = 'skipped'; l.reason = 'No product'; }
        else if (!l.dist) { l.status = 'skipped'; l.reason = 'No vendor on the line (labor, service or manual item)'; }
    });
    const todo = lines.filter(l => l.status === 'pending');
    pcSetStatus(`Loading ${todo.length} products...`, 'loading');
    await pcLoadProducts(todo);

    pcSetStatus(`Checking current prices for ${todo.length} lines...`, 'loading');
    const byDist = {};
    todo.forEach(l => {
        if (!l.productCode) { l.status = 'skipped'; l.reason = 'Product has no part number'; return; }
        (byDist[l.dist] = byDist[l.dist] || []).push(l);
    });
    await Promise.all(Object.keys(byDist).map(dist => pcLookupDistributor(dist, byDist[dist])));

    lines.forEach(pcReprice);
    pcRender();
    const changed = lines.filter(l => l.reprice && (l.reprice.costChanged || l.reprice.msrpChanged)).length;
    const checked = lines.filter(l => l.status === 'checked').length;
    pcSetStatus(changed
        ? `${changed} of ${checked} checked lines have a new price.`
        : `No price changes on the ${checked} checked lines.`, changed ? 'warning' : 'success');
}

// Product_Code, manufacturer and distributor SKUs for each line's product
async function pcLoadProducts(lines) {
    const ids = [...new Set(lines.map(l => l.productId))];
    const products = {};
    const canFetch = typeof ZOHO !== 'undefined' && ZOHO.CRM && ZOHO.CRM.API && ZOHO.CRM.API.getRecord;
    if (canFetch) {
        for (let i = 0; i < ids.length; i += 5) {
            await Promise.all(ids.slice(i, i + 5).map(async id => {
                try {
                    // The SDK call never settles if the parent frame doesn't answer: give up after 10 s
                    const resp = await Promise.race([
                        ZOHO.CRM.API.getRecord({ Entity: 'Products', RecordID: id }),
                        new Promise((_, reject) => setTimeout(() => reject(new Error('timed out')), 10000))
                    ]);
                    const rec = resp && resp.data && resp.data[0];
                    if (rec) products[id] = rec;
                } catch (err) {
                    console.warn('[PriceCheck] getRecord failed for product', id, err);
                }
            }));
        }
    }
    lines.forEach(l => {
        const rec = products[l.productId] || {};
        l.productCode = rec.Product_Code || l.productCode;
        l.manufacturer = (rec.Manufacturer_Lookup && rec.Manufacturer_Lookup.name) || rec.Manufacturer || '';
        const skuField = PC_SKU_FIELD[l.dist];
        l.distSku = skuField && rec[skuField] ? String(rec[skuField]).trim() : '';
    });
}

function pcRowIds(product) {
    return [product.distributorPartNumber, product.ingramPartNumber, product.adiSku, product.almoSku,
        product.dandhItemNumber, product.teledynamicsPn, product.tdSynnexSkuNumber]
        .filter(v => v !== null && v !== undefined && v !== '')
        .map(v => engQuoteMatchKey(v));
}

async function pcLookupDistributor(dist, lines) {
    const candidates = new Map();   // line -> [products]
    lines.forEach(l => {
        l.keys = new Set(engQuoteMpnVariants(l.productCode).map(engQuoteMatchKey).filter(Boolean));
        candidates.set(l, []);
    });
    let failed = false;
    for (let i = 0; i < lines.length; i += ENG_QUOTE_BATCH_SIZE) {
        const chunk = lines.slice(i, i + ENG_QUOTE_BATCH_SIZE);
        const values = [...new Set(chunk.flatMap(l => engQuoteMpnVariants(l.productCode)))];
        const rows = await engQuoteFetchRows(dist, values);
        if (rows === null) { failed = true; continue; }
        rows.forEach(row => {
            const product = mapUniversalRow(dist, row);
            product._source = product._source || dist;
            const partKeys = (ENG_QUOTE_MPN_COLUMNS[dist] || []).map(col => engQuoteMatchKey(row[col])).filter(Boolean);
            chunk.forEach(l => {
                if (partKeys.some(k => l.keys.has(k))) candidates.get(l).push(product);
            });
        });
    }
    lines.forEach(l => {
        const found = candidates.get(l);
        if (!found.length) {
            l.status = failed ? 'failed' : 'not_found';
            l.reason = failed
                ? `${PC_DIST_LABEL[dist]} price sheet lookup failed - try again`
                : `Not in the ${PC_DIST_LABEL[dist]} price sheet (discontinued or renamed?)`;
            return;
        }
        let pick = null;
        if (l.distSku) {
            const skuKey = engQuoteMatchKey(l.distSku);
            pick = found.find(p => pcRowIds(p).includes(skuKey)) || null;
        }
        if (!pick && l.manufacturer) {
            const sameMfr = found.filter(p => engQuoteMfrMatches(l.manufacturer, p.vendorName));
            if (sameMfr.length) pick = sameMfr[0];
            else if (dist === 'vendordirect') {
                // Vendor Direct sheets are per manufacturer: a different maker's part is a different product
                l.status = 'not_found';
                l.reason = `Not in the Vendor Direct sheet for ${l.manufacturer}`;
                return;
            }
        }
        if (!pick) {
            const exact = engQuoteMatchKey(l.productCode);
            pick = found.find(p => engQuoteMatchKey(p.vendorPartNumber) === exact) || found[0];
            if (found.length > 1) l.reason = `${found.length} matches at ${PC_DIST_LABEL[dist]} - used ${pick.distributorPartNumber || pick.vendorPartNumber}`;
        }
        l.match = pick;
        l.status = 'checked';
        const pricing = (pick.pricingData && pick.pricingData.pricing) || {};
        l.current = {
            msrp: pcNum(pricing.retailPrice || pick.retailPrice),
            cost: pcNum(pick.resellerPrice || pricing.customerPrice || pick.contractPrice || pick.unitCost),
            live: false
        };
        if (!(l.current.cost > 0)) {
            l.status = 'not_found';
            l.reason = `No cost in the ${PC_DIST_LABEL[dist]} price sheet`;
            l.current = null;
        }
    });
}

function pcReprice(l) {
    l.reprice = l.status === 'checked' && l.current ? repriceLine(l, l.current) : null;
}

function pcChangedLines() {
    return pcState.lines.filter(l => l.reprice && (l.reprice.costChanged || l.reprice.msrpChanged));
}

// Live distributor prices for the changed (or all checked) lines, on request.
// Capped at PC_LIVE_LIMIT calls so one click never floods the distributor APIs.
async function pcCheckLive() {
    if (pcState.liveRunning) return;
    const targets = pcState.lines
        .filter(l => l.status === 'checked' && l.match && typeof liveCostLookup === 'function' && liveCostLookup(l.match))
        .slice(0, PC_LIVE_LIMIT);
    if (!targets.length) {
        pcSetStatus('None of these lines have a live price API (Almo and Vendor Direct are price sheet only).', 'info');
        return;
    }
    pcState.liveRunning = true;
    pcRender();
    let done = 0, updated = 0;
    pcSetStatus(`Checking live prices (0 of ${targets.length})...`, 'loading');
    for (let i = 0; i < targets.length; i += 3) {
        await Promise.all(targets.slice(i, i + 3).map(async l => {
            try {
                const price = await liveCostLookup(l.match)();
                if (price !== null && price > 0) {
                    l.current = { ...l.current, cost: price, live: true };
                    pcReprice(l);
                    updated++;
                }
            } catch (err) {
                console.warn('[PriceCheck] live price failed', l.productCode, err);
            }
            done++;
            pcSetStatus(`Checking live prices (${done} of ${targets.length})...`, 'loading');
        }));
    }
    pcState.liveRunning = false;
    pcState.liveDone = true;
    pcRender();
    const skipped = pcState.lines.filter(l => l.status === 'checked').length - targets.length;
    pcSetStatus(`Live prices: ${updated} of ${targets.length} lines updated from the distributor` +
        (skipped > 0 ? ` (${skipped} lines kept price sheet values)` : '') + '.', 'success');
}

// =====================================================
// RENDER
// =====================================================
function pcTotals(useNext) {
    let cost = 0, sell = 0;
    pcState.lines.forEach(l => {
        if (!l.reprice) {
            cost += l.unitCost * l.qty;
            sell += l.listPrice * l.qty - l.discount;
            return;
        }
        const v = useNext ? l.reprice.next : l.reprice.old;
        cost += v.unitCost * l.reprice.qty;
        sell += v.sellEach * l.reprice.qty;
    });
    return { cost, sell, margin: sell > 0 ? (sell - cost) / sell : null };
}

function pcDelta(oldV, newV) {
    if (Math.abs(newV - oldV) < 0.01) return `<span class="pc-same">${pcMoney(newV)}</span>`;
    const up = newV > oldV;
    const pct = oldV > 0 ? ` (${up ? '+' : ''}${(((newV - oldV) / oldV) * 100).toFixed(1)}%)` : '';
    return `<span class="pc-old">${pcMoney(oldV)}</span> &rarr; <span class="${up ? 'pc-up' : 'pc-down'}">${pcMoney(newV)}${pct}</span>`;
}

function pcLineRow(l) {
    const r = l.reprice;
    const part = escapeHtml(l.productCode || l.productName);
    const desc = escapeHtml((l.description || l.productName || '').slice(0, 70));
    const dist = escapeHtml(l.dist ? (l.dist === 'vendordirect' ? (l.vendorName || 'Vendor Direct') : PC_DIST_LABEL[l.dist]) : '-');
    const head = `<td class="pc-num">${l.row + 1}</td>
        <td><div class="pc-part">${part}</div><div class="pc-desc">${desc}</div></td>
        <td>${dist}${l.current && l.current.live ? ' <span class="price-source-live">LIVE</span>' : ''}</td>
        <td class="pc-num">${l.qty}</td>`;
    if (!r) {
        return `<tr class="pc-row pc-row-${l.status}">${head}<td colspan="4" class="pc-reason">${escapeHtml(l.reason || '')}</td></tr>`;
    }
    const notes = [...(l.reason && l.status === 'checked' ? [l.reason] : []), ...r.flags];
    return `<tr class="pc-row ${r.costChanged || r.msrpChanged ? 'pc-row-changed' : ''}">${head}
        <td class="pc-num">${pcDelta(r.old.unitCost, r.next.unitCost)}</td>
        <td class="pc-num">${pcDelta(r.old.listPrice, r.next.listPrice)}</td>
        <td class="pc-num">${pcDelta(r.old.sellEach, r.next.sellEach)}</td>
        <td class="pc-num">${pcPct(r.old.margin)}${Math.abs((r.next.margin || 0) - (r.old.margin || 0)) >= 0.0005 ? ' &rarr; ' + pcPct(r.next.margin) : ''}</td>
        </tr>${notes.length ? `<tr class="pc-flag-row"><td></td><td colspan="7">${notes.map(n => `<span class="pc-flag">${escapeHtml(n)}</span>`).join(' ')}</td></tr>` : ''}`;
}

function pcSection(title, lines, open) {
    if (!lines.length) return '';
    return `<details class="pc-section" ${open ? 'open' : ''}>
        <summary>${escapeHtml(title)} <span class="pc-count">${lines.length}</span></summary>
        <table class="pc-table">
            <thead><tr><th>#</th><th>Part</th><th>Source</th><th class="pc-num">Qty</th>
                <th class="pc-num">Cost each</th><th class="pc-num">MSRP each</th><th class="pc-num">Sell each</th><th class="pc-num">Margin</th></tr></thead>
            <tbody>${lines.map(pcLineRow).join('')}</tbody>
        </table></details>`;
}

function pcRender() {
    const body = document.getElementById('pcBody');
    if (!body) return;
    const lines = pcState.lines;
    const changed = pcChangedLines();
    const unchanged = lines.filter(l => l.reprice && !changed.includes(l));
    const notChecked = lines.filter(l => !l.reprice && l.status !== 'pending');
    const pending = lines.some(l => l.status === 'pending');

    const q = pcState.quote;
    const title = document.getElementById('pcTitle');
    if (title) title.textContent = 'Price Check' + (q.subject ? ' - ' + q.subject : '');
    const sub = document.getElementById('pcSubtitle');
    if (sub) {
        const created = q.created_time ? new Date(q.created_time) : null;
        sub.textContent = (created && !isNaN(created) ? `Quote created ${created.toLocaleDateString()}. ` : '') +
            'Each line is compared with the distributor it was quoted from. Updating keeps each line\'s margin %.';
    }

    const before = pcTotals(false), after = pcTotals(true);
    const summary = document.getElementById('pcSummary');
    if (summary) {
        summary.innerHTML = pending ? '' : `
            <div class="pc-stat"><span>Lines checked</span><b>${lines.filter(l => l.status === 'checked').length} / ${lines.length}</b></div>
            <div class="pc-stat"><span>Changed</span><b>${changed.length}</b></div>
            <div class="pc-stat"><span>Cost total</span><b>${pcDelta(before.cost, after.cost)}</b></div>
            <div class="pc-stat"><span>Sell total</span><b>${pcDelta(before.sell, after.sell)}</b></div>
            <div class="pc-stat"><span>Margin</span><b>${pcPct(before.margin)}${Math.abs((after.margin || 0) - (before.margin || 0)) >= 0.0005 ? ' &rarr; ' + pcPct(after.margin) : ''}</b></div>
            <div class="pc-stat pc-stat-note"><span>Margin if you keep quote pricing (at today's costs)</span><b>${pcPct(pcKeepMargin())}</b></div>`;
    }

    body.innerHTML = pending
        ? '<div class="pc-loading"><div class="spinner"></div></div>'
        : (pcSection('Changed', changed, true) +
           pcSection('Unchanged', unchanged, false) +
           pcSection('Not checked', notChecked, changed.length === 0 && unchanged.length === 0)) ||
          '<div class="pc-empty">This quote has no lines.</div>';

    const hasChanges = changed.length > 0;
    const set = (id, disabled) => { const b = document.getElementById(id); if (b) b.disabled = disabled; };
    set('pcBtnUpdate', pending || !hasChanges || pcState.liveRunning);
    set('pcBtnManual', pending || !hasChanges || pcState.liveRunning);
    set('pcBtnKeep', pending || pcState.liveRunning);
    set('pcBtnLive', pending || pcState.liveRunning || !lines.some(l => l.status === 'checked'));
    const liveBtn = document.getElementById('pcBtnLive');
    if (liveBtn) liveBtn.textContent = pcState.liveDone ? 'Check live prices again' : 'Check live prices';
}

// Margin the quote would have if sold at the quoted prices but bought at today's cost
function pcKeepMargin() {
    let cost = 0, sell = 0;
    pcState.lines.forEach(l => {
        const r = l.reprice;
        const qty = r ? r.qty : l.qty;
        cost += (r ? r.next.unitCost : l.unitCost) * qty;
        sell += r ? r.old.sellEach * qty : l.listPrice * l.qty - l.discount;
    });
    return sell > 0 ? (sell - cost) / sell : null;
}

// =====================================================
// FINISH
// =====================================================
function pcUpdatePayload() {
    return pcChangedLines().map(l => ({
        row: l.row,
        product_code: l.productCode,
        List_Price: l.reprice.next.listPrice,
        Unit_Cost_1: l.reprice.next.unitCost,
        Discount: l.reprice.next.discount,
        old: {
            List_Price: l.reprice.old.listPrice,
            Unit_Cost_1: l.reprice.old.unitCost,
            Discount: l.reprice.old.discount
        },
        sell_each: l.reprice.next.sellEach,
        old_sell_each: l.reprice.old.sellEach,
        live: !!(l.current && l.current.live),
        flags: l.reprice.flags
    }));
}

function pcFinish(choice) {
    const result = {
        action: 'price_check',
        choice,
        updates: choice === 'keep' || choice === 'cancel' ? [] : pcUpdatePayload(),
        checked: pcState.lines.filter(l => l.status === 'checked').length,
        not_checked: pcState.lines.filter(l => l.status !== 'checked').length
    };
    console.log('[PriceCheck] closing with', result);
    if (typeof $Client !== 'undefined') {
        $Client.close(result);
    }
}
