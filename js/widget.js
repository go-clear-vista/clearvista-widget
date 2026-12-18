/**
 * Distributor Product Lookup Widget
 * For Zoho CRM Quotes module integration
 * Version: 3.13
 * Updated: April 14, 2026 — Fix TD Synnex partial category filter — corrected condition checks for cat2/cat3 assignment
 * Supports: TD Synnex, Ingram Micro, ADI Global
 * Features: Single & Bulk search modes, MSRP comparison, manufacturer resolution,
 *           customer discount %, smart column auto-mapping, lazy API manufacturer verification,
 *           scroll-to-focus panel transitions, product details loading UX, admin panel
 */

// =====================================================
// CONFIGURATION
// =====================================================
const PROXY_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1/ingram-proxy';
const TDSYNNEX_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1';
const TDSYNNEX_PROXY_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1/tdsynnex-proxy';
const ADI_PROXY_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1/adi-proxy';
const DANDH_PROXY_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1/dandh-proxy';
// D&H branch codes -> city (from D&H, 2026-11-24)
const DANDH_BRANCH_CITIES = { BR01: 'Harrisburg', BR04: 'Fresno', BR05: 'Indianapolis', BR06: 'Atlanta' };
const TELEDYNAMICS_PROXY_BASE = 'https://yasocskmsepalujntkau.supabase.co/functions/v1/teledynamics-proxy';
const SUPABASE_URL = 'https://yasocskmsepalujntkau.supabase.co';
const SUPABASE_ANON_KEY = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Inlhc29jc2ttc2VwYWx1am50a2F1Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3NjkyMTIyNzUsImV4cCI6MjA4NDc4ODI3NX0.81g9I9iw1EbNOVCgOtNDTZtDavFMUbiprUMriSFd34c';
const PAGE_SIZE = 50;

// TD SYNNEX and the two Sony accounts (TD SYNNEX accounts 754510 and 753352)
// use the same flat-file format, so the TD Synnex tab's code serves all three
// from this table. Each has its own database objects (<rpc>_* functions and
// view), live-stock proxy, Name Resolution alias column and Zoho source label,
// so loading or quoting one never reads or writes another's data.
const TD_FAMILY = {
    tdsynnex: {
        label: 'TD Synnex', rpc: 'tdsynnex', view: 'zoho_tdsynnex_products',
        proxy: TDSYNNEX_PROXY_BASE, aliasField: 'td_synnex_aliases', syncSource: 'TD SYNNEX'
    },
    sonypro: {
        label: 'Sony Pro', rpc: 'sonypro', view: 'zoho_sonypro_products',
        proxy: `${SUPABASE_URL}/functions/v1/sonypro-proxy`, aliasField: 'sony_pro_aliases', syncSource: 'TD SYNNEX (Sony Pro)'
    },
    sonyconsumer: {
        label: 'Sony Consumer', rpc: 'sonyconsumer', view: 'zoho_sonyconsumer_products',
        proxy: `${SUPABASE_URL}/functions/v1/sonyconsumer-proxy`, aliasField: 'sony_consumer_aliases', syncSource: 'TD SYNNEX (Sony Consumer)'
    }
};

function isTdFamily(dist) {
    return Object.prototype.hasOwnProperty.call(TD_FAMILY, dist);
}

// Distributors that are built but not switched on yet: their tabs and Name
// Resolution tabs are hidden and Universal Search / Engineering Quotes skip
// them. Sony Pro / Sony Consumer stay hidden until TD SYNNEX supplies their
// SFTP and API credentials and the first imports work - then remove them here.
// D&H was switched on 2026-11-10 once its Zoho pieces were in (migration
// 20261110000001, create_dandh_product, batch branch, Client Script v1.34).
const HIDDEN_DISTRIBUTORS = new Set([]);   // Sony Pro / Sony Consumer switched on 2026-11-30

function isDistributorVisible(dist) {
    return !HIDDEN_DISTRIBUTORS.has(dist);
}

// Hides the search tab and Name Resolution tab. A hidden distributor's
// Manufacturer Filters tab (#mfrAdminTabs) stays visible, so its brands can be
// picked and imported before the distributor is switched on (D&H, 2026-11-10).
function hideUnreleasedDistributors() {
    HIDDEN_DISTRIBUTORS.forEach(dist => {
        document.querySelectorAll(`.tab-btn[data-distributor="${dist}"], .mfr-admin-tab[data-dist="${dist}"]`)
            .forEach(el => { if (!el.closest('#mfrAdminTabs')) el.style.display = 'none'; });
    });
}

// Distributor configurations
const DISTRIBUTORS = {
    ingram: {
        name: 'Ingram Micro',
        apiPrefix: '/api',
        color: '#0ea5e9'
    },
    tdsynnex: {
        name: 'TD Synnex',
        apiPrefix: '/tdsynnex',
        color: '#10b981'
    },
    sonypro: {
        name: 'Sony Pro',
        apiPrefix: null,
        color: '#2563eb'
    },
    sonyconsumer: {
        name: 'Sony Consumer',
        apiPrefix: null,
        color: '#db2777'
    },
    adi: {
        name: 'ADI Global',
        apiPrefix: '/adi',
        color: '#8b5cf6'
    },
    vendordirect: {
        name: 'Vendor Direct',
        apiPrefix: null,
        color: '#f59e0b'
    },
    almo: {
        name: 'Almo',
        apiPrefix: null,
        color: '#f97316'
    },
    teledynamics: {
        name: 'Teledynamics',
        apiPrefix: null,
        color: '#14b8a6'
    },
    // D&H: daily SFTP item file (only brands switched on in Manufacturer
    // Filters); live price & branch stock in details via dandh-proxy.
    dandh: {
        name: 'D&H',
        apiPrefix: null,
        color: '#b91c1c'
    },
    universal: {
        name: 'Universal Search',
        apiPrefix: null,
        color: '#6366f1'
    }
};

// =====================================================
// STATE MANAGEMENT
// =====================================================
const state = {
    currentDistributor: 'universal',   // the widget opens on Universal Search (2026-11-10)
    // Pre-close product upsert (see preflightZohoProducts)
    submitErrors: new Map(),        // queue key -> error message from the last failed submit
    upsertedProductIds: new Map(),  // fn + payload -> {productId, manufacturerId, action}, so a retry skips items that already succeeded
    submitInProgress: false,
    // Admin Name Resolution, Vendor Direct tab: vendor per VD manufacturer name
    vdVendorOverrides: new Map(),
    vdVendorEditing: null,
    vdVendorResults: [],
    // Filters
    manufacturer: '',
    category: '',
    subcategory: '',
    cat3: '',  // TD Synnex category level 3
    skuType: '',
    skuKeyword: '',
    // Filter loading state
    loadingFilters: {
        category: false,
        subcategory: false,
        cat3: false,
        skuType: false
    },
    filterParams: {
        category: '',
        subcategory: '',
        cat3: '',
        skuType: ''
    },
    // Pagination and products
    currentPage: 1,
    totalRecords: 0,
    totalPages: 1,
    selectedProducts: new Map(),
    queuedProducts: [],
    groupByManufacturer: true,
    pricingMode: 'msrp',
    isAuthenticated: false,
    pendingResponseId: null,
    parentContext: null,
    currentProducts: [],
    pricingData: {},
    rawApiVisible: false,
    // SKU-first search mode
    skuSearchMode: false,
    pendingSkuFilter: '',
    skuManufacturerOptions: [],
    // Manufacturer Resolution Panel State (Phase 3)
    prefetchedManufacturers: [],
    mfrResolutions: new Map(),
    unresolvedManufacturers: [],
    mfrResolutionPromise: null,
    manufacturerMappingsData: [],  // Cached mappings from Supabase
    searchMode: 'single',      // 'single' or 'bulk'
    verifiedIngramMfrs: new Set(),  // Session-level tracking for lazy API verification
    // Admin
    adminClickTimes: [],
    adminPanelOpen: false,
    currentAdminPage: 'mfr-filters',
    // Admin - Manufacturer Filters
    adminFilterData: {},
    adminActiveTab: 'tdsynnex',
    adminPending: {},
    adminFilterLoading: false,
    adminExpandedGroups: new Set(),
    adminLetterFilter: 'All',
    adminLetterScope: 'available',
    // Admin - Name Resolution
    adminResolutionTab: 'tdsynnex',       // Current distributor tab in name resolution
    adminResolutionAllData: [],           // All manufacturer entries: [{name, mapped, canonicalName}]
    adminResolutionData: [],              // Filtered view based on current filter
    adminResolutionFilter: 'unmapped',    // Filter: 'unmapped', 'mapped', 'all'
    adminResolutions: new Map(),          // User selections: index → {type: 'existing'|'new', value: string}
    adminCanonicalNames: [],              // Sorted list of canonical names for dropdown
    // Admin - Workflow Import
    workflowState: {
        tdsynnex: { running: false, runId: null, status: null, conclusion: null },
        sonypro: { running: false, runId: null, status: null, conclusion: null },
        sonyconsumer: { running: false, runId: null, status: null, conclusion: null },
        ingram: { running: false, runId: null, status: null, conclusion: null },
        adi: { running: false, runId: null, status: null, conclusion: null },
        almo: { running: false, runId: null, status: null, conclusion: null },
        vendordirect: { running: false, runId: null, status: null, conclusion: null },
        teledynamics: { running: false, runId: null, status: null, conclusion: null },
        dandh: { running: false, runId: null, status: null, conclusion: null },
    },
    workflowPollingTimers: {},
    workflowLastRun: {},
};

let searchTimeout = null;
let currentMfrList = [];
let draggedItem = null;
let draggedGroup = null;
let resizeStartY = 0;
let resizeStartHeight = 0;
let isResizing = false;
let isResizingQueue = false;
let queueResizeStartX = 0;
let queueResizeStartWidth = 0;

// =====================================================
// ADMIN PANEL
// =====================================================

/**
 * Triple-click handler for admin cog — requires 3 clicks within 600ms
 */
function handleAdminCogClick() {
    const now = Date.now();
    state.adminClickTimes.push(now);

    // Keep only clicks within last 600ms
    state.adminClickTimes = state.adminClickTimes.filter(t => now - t < 600);

    if (state.adminClickTimes.length >= 3) {
        state.adminClickTimes = [];
        openAdminPanel();
    }
}

function openAdminPanel() {
    document.getElementById('adminPanel').style.display = 'flex';
    document.querySelector('.content-wrapper').style.display = 'none';
    document.querySelector('.header-buttons').style.display = 'none';
    document.getElementById('adminCogBtn').style.display = 'none';
    state.adminPanelOpen = true;
    // Auto-load data for current admin page
    if (state.currentAdminPage === 'mfr-filters') {
        loadMfrFilterData(state.adminActiveTab);
    } else if (state.currentAdminPage === 'name-resolution') {
        loadAdminResolutionData(state.adminResolutionTab);
    }
}

function closeAdminPanel() {
    document.getElementById('adminPanel').style.display = 'none';
    document.querySelector('.content-wrapper').style.display = '';
    document.querySelector('.header-buttons').style.display = '';
    document.getElementById('adminCogBtn').style.display = '';
    state.adminPanelOpen = false;
}

function selectAdminPage(pageId) {
    // Update nav
    document.querySelectorAll('.admin-nav-item').forEach(item => {
        item.classList.toggle('active', item.dataset.adminPage === pageId);
    });

    // Update content
    document.querySelectorAll('.admin-page').forEach(page => {
        page.classList.toggle('active', page.id === `adminPage-${pageId}`);
    });

    state.currentAdminPage = pageId;

    // Show/hide header actions based on page (name-resolution has its own save)
    const headerActions = document.getElementById('adminHeaderActions');
    if (headerActions) {
        headerActions.style.display = (pageId === 'name-resolution' || pageId === 'changelog') ? 'none' : 'flex';
    }

    // Auto-load data when navigating to pages
    if (pageId === 'mfr-filters') {
        loadMfrFilterData(state.adminActiveTab);
    } else if (pageId === 'name-resolution') {
        loadAdminResolutionData(state.adminResolutionTab);
    } else if (pageId === 'changelog') {
        loadChangelog(false);
    }
}

// =====================================================
// ADMIN — CHANGELOG (commits on the widget repo's main branch)
// =====================================================
// The widget repo is public, so this reads GitHub's API directly - no token.
// Unauthenticated calls are limited to 60/hour per IP, so results are cached
// for the session and only re-fetched via Refresh or Load more.

const CHANGELOG_REPO = 'go-clear-vista/clearvista-widget';
const CHANGELOG_PAGE_SIZE = 50;
const changelogState = { commits: [], page: 0, hasMore: false, loading: false, loaded: false };

async function loadChangelog(forceRefresh, loadMore) {
    if (changelogState.loading) return;
    if (changelogState.loaded && !forceRefresh && !loadMore) {
        renderChangelog();
        return;
    }
    if (forceRefresh) {
        changelogState.commits = [];
        changelogState.page = 0;
    }

    const listEl = document.getElementById('changelogList');
    const moreBtn = document.getElementById('changelogMoreBtn');
    changelogState.loading = true;
    if (!loadMore && listEl) {
        listEl.innerHTML = '<div class="changelog-empty">Loading changelog\u2026</div>';
    }
    if (moreBtn) moreBtn.disabled = true;

    const nextPage = changelogState.page + 1;
    try {
        const res = await fetch(
            `https://api.github.com/repos/${CHANGELOG_REPO}/commits?sha=main&per_page=${CHANGELOG_PAGE_SIZE}&page=${nextPage}`,
            { headers: { 'Accept': 'application/vnd.github+json' } }
        );
        if (!res.ok) {
            const rateLimited = res.status === 403 || res.status === 429;
            throw new Error(rateLimited
                ? 'GitHub rate limit reached. Try again in a few minutes.'
                : `GitHub returned ${res.status}`);
        }
        const commits = await res.json();
        changelogState.commits.push(...commits);
        changelogState.page = nextPage;
        changelogState.hasMore = commits.length === CHANGELOG_PAGE_SIZE;
        changelogState.loaded = true;
        renderChangelog();
    } catch (err) {
        console.error('[Changelog] Failed to load commits:', err);
        if (listEl && !changelogState.commits.length) {
            listEl.innerHTML = `<div class="changelog-empty changelog-error">Couldn't load the changelog: ${escapeHtml(err.message)}</div>`;
        } else {
            showStatus(`Couldn't load more changes: ${err.message}`, 'error');
        }
    } finally {
        changelogState.loading = false;
        if (moreBtn) moreBtn.disabled = false;
    }
}

/**
 * Split a commit message into a title and a body, dropping git trailers
 * (Co-Authored-By, Claude-Session, Signed-off-by, ...).
 */
function parseChangelogMessage(message) {
    const lines = (message || '').split('\n');
    const title = lines.shift() || '';
    const kept = lines
        .filter(line => !/^(Co-Authored-By|Claude-Session|Signed-off-by|Reviewed-by):/i.test(line.trim()))
        .join('\n')
        .trim();
    // Commit bodies are hard-wrapped at ~72 chars: rejoin wrapped lines, but
    // keep paragraph breaks and put each bullet point on its own line
    const body = kept.split(/\n\s*\n/).map(para =>
        para.split('\n').map(l => l.trim()).reduce((acc, line) => {
            if (!acc) return line;
            return /^([-*•]|\d+\.)\s/.test(line) ? `${acc}\n${line}` : `${acc} ${line}`;
        }, '')
    ).join('\n\n');
    return { title, body };
}

function renderChangelog() {
    const listEl = document.getElementById('changelogList');
    const moreBtn = document.getElementById('changelogMoreBtn');
    if (!listEl) return;

    // Merge commits ("Merge pull request #N ...") only repeat the work below them
    const commits = changelogState.commits.filter(c => (c.parents || []).length < 2);
    if (!commits.length) {
        listEl.innerHTML = '<div class="changelog-empty">No changes found.</div>';
    } else {
        let html = '';
        let currentDay = '';
        commits.forEach(c => {
            const date = new Date(c.commit?.committer?.date || c.commit?.author?.date);
            const day = date.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
            if (day !== currentDay) {
                if (currentDay) html += '</div>';
                html += `<div class="changelog-day"><div class="changelog-day-label">${escapeHtml(day)}</div>`;
                currentDay = day;
            }
            const { title, body } = parseChangelogMessage(c.commit?.message);
            const time = date.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit', hour12: true });
            const author = c.commit?.author?.name || c.author?.login || 'Unknown';
            html += `
                <div class="changelog-entry">
                    <div class="changelog-entry-title">${escapeHtml(title)}</div>
                    ${body ? `<div class="changelog-entry-body">${escapeHtml(body)}</div>` : ''}
                    <div class="changelog-entry-meta">
                        ${escapeHtml(time)} &middot; ${escapeHtml(author)} &middot;
                        <a href="${escapeHtml(c.html_url || '')}" target="_blank" rel="noopener noreferrer">${escapeHtml((c.sha || '').slice(0, 7))}</a>
                    </div>
                </div>`;
        });
        if (currentDay) html += '</div>';
        listEl.innerHTML = html;
    }
    if (moreBtn) moreBtn.style.display = changelogState.hasMore ? '' : 'none';
}

// =====================================================
// ADMIN — MANUFACTURER FILTER MANAGEMENT
// =====================================================

const GITHUB_PROXY_BASE = `${SUPABASE_URL}/functions/v1/github-proxy`;

/**
 * Select a distributor tab in the admin filter page
 */
function selectMfrAdminTab(dist) {
    state.adminActiveTab = dist;
    state.adminExpandedGroups.clear();
    state.adminLetterFilter = 'All';
    // Update tab UI
    document.querySelectorAll('.mfr-admin-tab').forEach(t => {
        t.classList.toggle('active', t.dataset.dist === dist);
    });
    // Clear search inputs
    const availSearch = document.getElementById('mfrAvailSearch');
    const inclSearch = document.getElementById('mfrIncludedSearch');
    if (availSearch) availSearch.value = '';
    if (inclSearch) inclSearch.value = '';
    // Load fresh data (no caching)
    loadMfrFilterData(dist);
}

/**
 * Load manufacturer filter data from the github-proxy edge function
 */
async function loadMfrFilterData(dist) {
    state.adminFilterLoading = true;
    showMfrLoading(true);
    showMfrColumns(false);
    showMfrEmpty(false);

    try {
        const res = await fetch(`${GITHUB_PROXY_BASE}?action=get-filters&distributor=${dist}`);
        if (res.status === 404 || !res.ok) {
            // No filter data yet — show empty state
            state.adminFilterData[dist] = null;
            showMfrLoading(false);
            showMfrEmpty(true);
            renderMfrStats(dist, null);
            updateMfrPendingBar();
            return;
        }
        const data = await res.json();
        if (data.error) {
            state.adminFilterData[dist] = null;
            showMfrLoading(false);
            showMfrEmpty(true);
            renderMfrStats(dist, null);
            updateMfrPendingBar();
            return;
        }
        state.adminFilterData[dist] = data;

        // Initialize pending if not already
        if (!state.adminPending[dist]) {
            state.adminPending[dist] = { additions: new Set(), removals: new Set() };
        }

        showMfrLoading(false);
        showMfrColumns(true);
        renderMfrStats(dist, data);
        renderLetterBar();
        renderMfrColumns();
        updateMfrPendingBar();
    } catch (err) {
        console.error('Failed to load mfr filter data:', err);
        state.adminFilterData[dist] = null;
        showMfrLoading(false);
        showMfrEmpty(true);
        renderMfrStats(dist, null);
    } finally {
        state.adminFilterLoading = false;
    }
}

function showMfrLoading(show) {
    document.getElementById('mfrAdminLoading').style.display = show ? 'flex' : 'none';
}
function showMfrColumns(show) {
    document.getElementById('mfrAdminColumns').style.display = show ? 'grid' : 'none';
}
function showMfrEmpty(show) {
    document.getElementById('mfrAdminEmpty').style.display = show ? 'flex' : 'none';
}

/**
 * Render stats row for a distributor
 */
function renderMfrStats(dist, data) {
    const el = document.getElementById('mfrAdminStats');
    if (!data) {
        el.innerHTML = '';
        return;
    }
    const s = data.stats || {};
    const pending = state.adminPending[dist] || { additions: new Set(), removals: new Set() };
    const activeCount = (data.active_manufacturers || []).length + pending.additions.size - pending.removals.size;

    // Compute filtered SKUs dynamically
    const activeSet = getEffectiveActiveSet(dist);
    const details = data.manufacturer_details || {};
    let filteredSkus = 0;
    for (const name of activeSet) {
        filteredSkus += (details[name]?.sku_count || 0);
    }

    // For distributors without total_skus in stats, compute from manufacturer_details
    let totalSkus = s.total_skus || s.total_skus_in_file || 0;
    if (!totalSkus && details) {
        for (const name of Object.keys(details)) {
            totalSkus += (details[name]?.sku_count || 0);
        }
    }

    el.innerHTML = `
        <div class="mfr-admin-stat">
            <span class="mfr-admin-stat-label">Known</span>
            <span class="mfr-admin-stat-val">${fmtNum(s.total_manufacturers || s.total_known || (data.all_known_manufacturers || []).length)}</span>
        </div>
        <div class="mfr-admin-stat-separator"></div>
        <div class="mfr-admin-stat">
            <span class="mfr-admin-stat-label">Active</span>
            <span class="mfr-admin-stat-val mfr-admin-stat-val--accent">${fmtNum(Math.max(0, activeCount))}</span>
        </div>
        <div class="mfr-admin-stat-separator"></div>
        <div class="mfr-admin-stat">
            <span class="mfr-admin-stat-label">Total SKUs</span>
            <span class="mfr-admin-stat-val">${fmtNum(totalSkus)}</span>
        </div>
        <div class="mfr-admin-stat-separator"></div>
        <div class="mfr-admin-stat">
            <span class="mfr-admin-stat-label">Filtered SKUs</span>
            <span class="mfr-admin-stat-val">${fmtNum(filteredSkus)}</span>
        </div>
        <div class="mfr-admin-stat-separator"></div>
        <div class="mfr-admin-stat">
            <span class="mfr-admin-stat-label">Last Run</span>
            <span class="mfr-admin-stat-val">${s.last_run ? fmtRelDate(s.last_run) : '--'}</span>
        </div>
    `;
}

/**
 * Get the effective active set (original + pending additions - pending removals)
 */
function getEffectiveActiveSet(dist) {
    const data = state.adminFilterData[dist];
    if (!data) return new Set();
    const active = new Set(data.active_manufacturers || []);
    const pending = state.adminPending[dist] || { additions: new Set(), removals: new Set() };
    for (const n of pending.additions) active.add(n);
    for (const n of pending.removals) active.delete(n);
    return active;
}

/**
 * Format number with commas
 */
function fmtNum(n) {
    return (n || 0).toLocaleString();
}

/**
 * Format a date string as relative or absolute
 */
function fmtRelDate(dateStr) {
    const d = new Date(dateStr);
    if (isNaN(d.getTime())) return '--';
    return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }) + ' ' +
           d.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit', hour12: true });
}

/**
 * LCP grouping for Ingram/ADI manufacturer names
 * Groups manufacturers that share a 2+ word prefix
 */
function groupManufacturers(names, details) {
    if (names.length === 0) return [];

    const sorted = [...names].sort();
    const groups = [];
    let i = 0;

    while (i < sorted.length) {
        // Look ahead to find names sharing a common prefix
        let bestPrefix = null;
        let groupEnd = i;

        for (let j = i + 1; j < sorted.length; j++) {
            const prefix = sharedWordPrefix(sorted[i], sorted[j]);
            if (prefix && prefix.split(/\s+/).length >= 2) {
                // Check if all names from i to j share this prefix
                let allShare = true;
                for (let k = i; k <= j; k++) {
                    if (!sorted[k].toUpperCase().startsWith(prefix.toUpperCase())) {
                        allShare = false;
                        break;
                    }
                }
                if (allShare) {
                    bestPrefix = prefix;
                    groupEnd = j;
                } else {
                    break;
                }
            } else {
                break;
            }
        }

        if (bestPrefix && groupEnd > i) {
            // Multi-name group
            const members = sorted.slice(i, groupEnd + 1);
            let totalSkus = 0;
            for (const m of members) totalSkus += (details[m]?.sku_count || 0);
            groups.push({
                type: 'group',
                prefix: bestPrefix,
                members: members,
                totalSkus: totalSkus,
            });
            i = groupEnd + 1;
        } else {
            // Single item
            groups.push({
                type: 'single',
                name: sorted[i],
                skuCount: details[sorted[i]]?.sku_count || 0,
            });
            i++;
        }
    }

    return groups;
}

/**
 * Find shared word-level prefix between two strings
 */
function sharedWordPrefix(a, b) {
    const wordsA = a.split(/\s+/);
    const wordsB = b.split(/\s+/);
    const common = [];
    for (let i = 0; i < Math.min(wordsA.length, wordsB.length); i++) {
        if (wordsA[i].toUpperCase() === wordsB[i].toUpperCase()) {
            common.push(wordsA[i]);
        } else {
            break;
        }
    }
    return common.length >= 2 ? common.join(' ') : null;
}

/**
 * Check if a distributor uses grouped display (Ingram/ADI have unclean names)
 */
function isGroupedDistributor(dist) {
    return dist === 'ingram' || dist === 'adi';
}

/**
 * Render both Available and Included columns
 */
function renderMfrColumns() {
    const dist = state.adminActiveTab;
    const data = state.adminFilterData[dist];
    if (!data) return;

    const activeSet = getEffectiveActiveSet(dist);
    const pending = state.adminPending[dist] || { additions: new Set(), removals: new Set() };
    const details = data.manufacturer_details || {};
    const allNames = data.all_known_manufacturers || [];

    const availSearch = (document.getElementById('mfrAvailSearch')?.value || '').toUpperCase();
    const inclSearch = (document.getElementById('mfrIncludedSearch')?.value || '').toUpperCase();

    // Split into available and included
    const availNames = allNames.filter(n => !activeSet.has(n));
    const inclNames = allNames.filter(n => activeSet.has(n));

    // Apply letter filter
    const letterFilter = state.adminLetterFilter;
    const scope = state.adminLetterScope;
    const applyLetter = letterFilter && letterFilter !== 'All';
    const letterAvail = (applyLetter && (scope === 'available' || scope === 'both')) ? availNames.filter(n => n.charAt(0).toUpperCase() === letterFilter) : availNames;
    const letterIncl = (applyLetter && (scope === 'included' || scope === 'both')) ? inclNames.filter(n => n.charAt(0).toUpperCase() === letterFilter) : inclNames;

    // Apply search filter
    const filteredAvail = availSearch ? letterAvail.filter(n => n.toUpperCase().includes(availSearch)) : letterAvail;
    const filteredIncl = inclSearch ? letterIncl.filter(n => n.toUpperCase().includes(inclSearch)) : letterIncl;

    // Render columns
    const availList = document.getElementById('mfrAvailList');
    const inclList = document.getElementById('mfrIncludedList');

    if (isGroupedDistributor(dist)) {
        availList.innerHTML = renderGroupedList(filteredAvail, details, 'avail', pending);
        inclList.innerHTML = renderGroupedList(filteredIncl, details, 'included', pending);
    } else {
        availList.innerHTML = renderFlatList(filteredAvail, details, 'avail', pending);
        inclList.innerHTML = renderFlatList(filteredIncl, details, 'included', pending);
    }

    // Update counts
    document.getElementById('mfrAvailCount').textContent = filteredAvail.length;
    document.getElementById('mfrIncludedCount').textContent = filteredIncl.length;

    // Update stats (filtered SKUs change with pending changes)
    renderMfrStats(dist, data);
    updateMfrPendingBar();
}

/**
 * Render a flat list (for TD Synnex)
 */
function renderFlatList(names, details, side, pending) {
    if (names.length === 0) {
        return '<div class="mfr-admin-list-empty">No manufacturers found</div>';
    }
    const sorted = [...names].sort();
    const arrowSvg = side === 'avail'
        ? '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="9 18 15 12 9 6"></polyline></svg>'
        : '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="15 18 9 12 15 6"></polyline></svg>';

    // Separate pending items from non-pending items
    const pendingItems = [];
    const normalItems = [];
    sorted.forEach(name => {
        const isPendingAdd = pending.additions.has(name);
        const isPendingRemove = pending.removals.has(name);
        if ((side === 'included' && isPendingAdd) || (side === 'avail' && isPendingRemove)) {
            pendingItems.push(name);
        } else {
            normalItems.push(name);
        }
    });

    const renderItem = (name, showBadge) => {
        const sku = details[name]?.sku_count || 0;
        const pendClass = pending.additions.has(name) ? ' mfr-admin-item--pending-add'
                        : pending.removals.has(name) ? ' mfr-admin-item--pending-remove' : '';
        const action = side === 'avail' ? `mfrIncludeName('${escAttr(name)}')` : `mfrExcludeName('${escAttr(name)}')`;
        const badge = showBadge
            ? (side === 'included'
                ? '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--add">+</span>'
                : '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--remove">\u2212</span>')
            : '';
        return `<div class="mfr-admin-item${pendClass}" onclick="${action}">
            ${badge}<span class="mfr-admin-item-name" title="${escAttr(name)}">${escHtml(name)}</span>
            <span class="mfr-admin-item-sku">${fmtNum(sku)}</span>
            <span class="mfr-admin-item-arrow">${arrowSvg}</span>
        </div>`;
    };

    let html = '';
    if (pendingItems.length > 0) {
        html += pendingItems.map(n => renderItem(n, true)).join('');
        if (normalItems.length > 0) {
            html += '<div class="mfr-admin-pending-separator">All Manufacturers</div>';
        }
    }
    html += normalItems.map(n => renderItem(n, false)).join('');
    return html;
}

/**
 * Render a grouped list (for Ingram/ADI)
 */
function renderGroupedList(names, details, side, pending) {
    if (names.length === 0) {
        return '<div class="mfr-admin-list-empty">No manufacturers found</div>';
    }
    const groups = groupManufacturers(names, details);
    const arrowSvg = side === 'avail'
        ? '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="9 18 15 12 9 6"></polyline></svg>'
        : '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="15 18 9 12 15 6"></polyline></svg>';
    const chevronSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="9 18 15 12 9 6"></polyline></svg>';

    const renderSingle = (g, showBadge) => {
        const pendClass = pending.additions.has(g.name) ? ' mfr-admin-item--pending-add'
                        : pending.removals.has(g.name) ? ' mfr-admin-item--pending-remove' : '';
        const action = side === 'avail' ? `mfrIncludeName('${escAttr(g.name)}')` : `mfrExcludeName('${escAttr(g.name)}')`;
        const badge = showBadge
            ? (side === 'included'
                ? '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--add">+</span>'
                : '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--remove">\u2212</span>')
            : '';
        return `<div class="mfr-admin-item${pendClass}" onclick="${action}">
            ${badge}<span class="mfr-admin-item-name" title="${escAttr(g.name)}">${escHtml(g.name)}</span>
            <span class="mfr-admin-item-sku">${fmtNum(g.skuCount)}</span>
            <span class="mfr-admin-item-arrow">${arrowSvg}</span>
        </div>`;
    };

    const renderGroup = (g, showBadge) => {
        const groupId = `grp-${side}-${escAttr(g.prefix).replace(/\s+/g, '-')}`;
        const isExpanded = state.adminExpandedGroups.has(groupId);

        // Determine group pending state
        const allPendingAdd = g.members.every(m => pending.additions.has(m));
        const allPendingRemove = g.members.every(m => pending.removals.has(m));
        const anyPending = g.members.some(m => pending.additions.has(m) || pending.removals.has(m));
        let groupPendClass = '';
        if (allPendingAdd) groupPendClass = ' mfr-admin-group--pending-add';
        else if (allPendingRemove) groupPendClass = ' mfr-admin-group--pending-remove';
        else if (anyPending) groupPendClass = ' mfr-admin-group--partial';

        const badge = showBadge
            ? (side === 'included'
                ? '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--add">+</span>'
                : '<span class="mfr-admin-pending-badge mfr-admin-pending-badge--remove">\u2212</span>')
            : '';

        const groupAction = side === 'avail' ? `mfrIncludeGroup(event, ${JSON.stringify(g.members).replace(/"/g, '&quot;')})` : `mfrExcludeGroup(event, ${JSON.stringify(g.members).replace(/"/g, '&quot;')})`;

        const children = g.members.map(name => {
            const sku = details[name]?.sku_count || 0;
            const pendClass = pending.additions.has(name) ? ' mfr-admin-item--pending-add'
                            : pending.removals.has(name) ? ' mfr-admin-item--pending-remove' : '';
            const action = side === 'avail' ? `mfrIncludeName('${escAttr(name)}')` : `mfrExcludeName('${escAttr(name)}')`;
            const suffix = name.substring(g.prefix.length).trim() || name;
            return `<div class="mfr-admin-item${pendClass}" onclick="event.stopPropagation(); ${action}">
                <span class="mfr-admin-item-name" title="${escAttr(name)}">${escHtml(suffix)}</span>
                <span class="mfr-admin-item-sku">${fmtNum(sku)}</span>
                <span class="mfr-admin-item-arrow">${arrowSvg}</span>
            </div>`;
        }).join('');

        return `<div class="mfr-admin-group${groupPendClass}">
            <div class="mfr-admin-group-header" onclick="${groupAction}">
                ${badge}<span class="mfr-admin-group-chevron${isExpanded ? ' expanded' : ''}" onclick="event.stopPropagation(); toggleMfrGroup('${groupId}')">
                    ${chevronSvg}
                </span>
                <span class="mfr-admin-group-name" title="${escAttr(g.prefix)}">${escHtml(g.prefix)}</span>
                <span class="mfr-admin-group-meta">
                    <span class="mfr-admin-group-badge">${g.members.length} variants</span>
                    <span class="mfr-admin-group-sku">${fmtNum(g.totalSkus)}</span>
                </span>
                <span class="mfr-admin-group-arrow">${arrowSvg}</span>
            </div>
            <div class="mfr-admin-group-children${isExpanded ? ' open' : ''}" id="${groupId}">
                ${children}
            </div>
        </div>`;
    };

    // Separate groups into pending and non-pending
    const pendingGroups = [];
    const normalGroups = [];
    groups.forEach(g => {
        if (g.type === 'single') {
            const isPendingAdd = pending.additions.has(g.name);
            const isPendingRemove = pending.removals.has(g.name);
            if ((side === 'included' && isPendingAdd) || (side === 'avail' && isPendingRemove)) {
                pendingGroups.push(g);
            } else {
                normalGroups.push(g);
            }
        } else {
            // For groups: only float if ALL members are pending in the relevant direction
            const allPendingAdd = g.members.every(m => pending.additions.has(m));
            const allPendingRemove = g.members.every(m => pending.removals.has(m));
            if ((side === 'included' && allPendingAdd) || (side === 'avail' && allPendingRemove)) {
                pendingGroups.push(g);
            } else {
                normalGroups.push(g);
            }
        }
    });

    let html = '';
    if (pendingGroups.length > 0) {
        html += pendingGroups.map(g => g.type === 'single' ? renderSingle(g, true) : renderGroup(g, true)).join('');
        if (normalGroups.length > 0) {
            html += '<div class="mfr-admin-pending-separator">All Manufacturers</div>';
        }
    }
    html += normalGroups.map(g => g.type === 'single' ? renderSingle(g, false) : renderGroup(g, false)).join('');
    return html;
}

/**
 * Toggle group expansion
 */
function toggleMfrGroup(groupId) {
    const el = document.getElementById(groupId);
    if (!el) return;
    const chevron = el.previousElementSibling?.querySelector('.mfr-admin-group-chevron');
    if (el.classList.contains('open')) {
        el.classList.remove('open');
        if (chevron) chevron.classList.remove('expanded');
        state.adminExpandedGroups.delete(groupId);
    } else {
        el.classList.add('open');
        if (chevron) chevron.classList.add('expanded');
        state.adminExpandedGroups.add(groupId);
    }
}

/**
 * Include a single manufacturer name
 */
function mfrIncludeName(name) {
    const dist = state.adminActiveTab;
    ensurePending(dist);
    const p = state.adminPending[dist];
    const data = state.adminFilterData[dist];
    const origActive = new Set(data?.active_manufacturers || []);

    if (origActive.has(name)) {
        // Was originally active — remove from removals
        p.removals.delete(name);
    } else {
        // New addition
        p.additions.add(name);
    }
    renderMfrColumns();
}

/**
 * Exclude a single manufacturer name
 */
function mfrExcludeName(name) {
    const dist = state.adminActiveTab;
    ensurePending(dist);
    const p = state.adminPending[dist];
    const data = state.adminFilterData[dist];
    const origActive = new Set(data?.active_manufacturers || []);

    if (origActive.has(name)) {
        // Was originally active — add to removals
        p.removals.add(name);
    } else {
        // Was a pending addition — remove it
        p.additions.delete(name);
    }
    renderMfrColumns();
}

/**
 * Include all members of a group
 */
function mfrIncludeGroup(event, members) {
    event.stopPropagation();
    const dist = state.adminActiveTab;
    ensurePending(dist);
    const p = state.adminPending[dist];
    const data = state.adminFilterData[dist];
    const origActive = new Set(data?.active_manufacturers || []);

    for (const name of members) {
        if (origActive.has(name)) {
            p.removals.delete(name);
        } else {
            p.additions.add(name);
        }
    }
    renderMfrColumns();
}

/**
 * Exclude all members of a group
 */
function mfrExcludeGroup(event, members) {
    event.stopPropagation();
    const dist = state.adminActiveTab;
    ensurePending(dist);
    const p = state.adminPending[dist];
    const data = state.adminFilterData[dist];
    const origActive = new Set(data?.active_manufacturers || []);

    for (const name of members) {
        if (origActive.has(name)) {
            p.removals.add(name);
        } else {
            p.additions.delete(name);
        }
    }
    renderMfrColumns();
}

/**
 * Add all visible available manufacturers
 */
function mfrAddAllVisible() {
    const dist = state.adminActiveTab;
    const data = state.adminFilterData[dist];
    if (!data) return;

    ensurePending(dist);
    const activeSet = getEffectiveActiveSet(dist);
    const allNames = data.all_known_manufacturers || [];
    const availNames = allNames.filter(n => !activeSet.has(n));
    const search = (document.getElementById('mfrAvailSearch')?.value || '').toUpperCase();
    const filtered = search ? availNames.filter(n => n.toUpperCase().includes(search)) : availNames;

    const p = state.adminPending[dist];
    const origActive = new Set(data.active_manufacturers || []);

    for (const name of filtered) {
        if (origActive.has(name)) {
            p.removals.delete(name);
        } else {
            p.additions.add(name);
        }
    }
    renderMfrColumns();
}

/**
 * Remove all visible included manufacturers
 */
function mfrRemoveAllVisible() {
    const dist = state.adminActiveTab;
    const data = state.adminFilterData[dist];
    if (!data) return;

    ensurePending(dist);
    const activeSet = getEffectiveActiveSet(dist);
    const allNames = data.all_known_manufacturers || [];
    const inclNames = allNames.filter(n => activeSet.has(n));
    const search = (document.getElementById('mfrIncludedSearch')?.value || '').toUpperCase();
    const filtered = search ? inclNames.filter(n => n.toUpperCase().includes(search)) : inclNames;

    const p = state.adminPending[dist];
    const origActive = new Set(data.active_manufacturers || []);

    for (const name of filtered) {
        if (origActive.has(name)) {
            p.removals.add(name);
        } else {
            p.additions.delete(name);
        }
    }
    renderMfrColumns();
}

/**
 * Ensure pending state exists for distributor
 */
function ensurePending(dist) {
    if (!state.adminPending[dist]) {
        state.adminPending[dist] = { additions: new Set(), removals: new Set() };
    }
}

/**
 * Update the pending changes bar visibility and summary
 */
function updateMfrPendingBar() {
    const dist = state.adminActiveTab;
    const p = state.adminPending[dist];
    const bar = document.getElementById('adminHeaderActions');
    const summary = document.getElementById('adminHeaderPendingText');
    const dot = bar ? bar.querySelector('.admin-header-pending-dot') : null;
    const discardBtn = bar ? bar.querySelector('.admin-header-btn-discard') : null;
    const saveBtn = bar ? bar.querySelector('.admin-header-btn-save') : null;

    if (!bar) return;

    bar.style.display = 'flex';

    const hasChanges = p && (p.additions.size > 0 || p.removals.size > 0);

    if (!hasChanges) {
        if (discardBtn) discardBtn.disabled = true;
        if (saveBtn) saveBtn.disabled = true;
        if (dot) dot.style.display = 'none';
        summary.textContent = 'No pending changes';
        return;
    }

    if (discardBtn) discardBtn.disabled = false;
    if (saveBtn) saveBtn.disabled = false;
    if (dot) dot.style.display = '';
    const parts = [];
    if (p.additions.size > 0) parts.push(`${p.additions.size} addition${p.additions.size !== 1 ? 's' : ''}`);
    if (p.removals.size > 0) parts.push(`${p.removals.size} removal${p.removals.size !== 1 ? 's' : ''}`);
    summary.textContent = parts.join(', ');
}

/**
 * Discard all pending changes for the current tab
 */
function mfrDiscardChanges() {
    const dist = state.adminActiveTab;
    state.adminPending[dist] = { additions: new Set(), removals: new Set() };
    renderMfrColumns();
}

/**
 * Save pending changes via the github-proxy edge function
 */
async function mfrSaveChanges() {
    const dist = state.adminActiveTab;
    const p = state.adminPending[dist];
    if (!p || (p.additions.size === 0 && p.removals.size === 0)) return;

    const saveBtn = document.querySelector('.admin-header-btn-save');
    const origText = saveBtn.innerHTML;
    saveBtn.innerHTML = '<div class="mfr-admin-spinner" style="width:14px;height:14px;border-width:2px;"></div> Saving...';
    saveBtn.disabled = true;

    try {
        const res = await fetch(`${GITHUB_PROXY_BASE}?action=save-filters`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                distributor: dist,
                additions: [...p.additions],
                removals: [...p.removals],
            }),
        });
        const result = await res.json();
        if (result.error) {
            console.error('Save failed:', result.error);
            saveBtn.innerHTML = origText;
            saveBtn.disabled = false;
            return;
        }

        // Optimistic update: apply pending changes to local state
        const effectiveActive = [...getEffectiveActiveSet(dist)];
        state.adminFilterData[dist].active_manufacturers = effectiveActive;

        // Clear pending
        state.adminPending[dist] = { additions: new Set(), removals: new Set() };
        updateMfrPendingBar();
        renderMfrColumns();
        renderMfrStats(dist, state.adminFilterData[dist]);

        // Show success modal
        document.getElementById('mfrSaveModal').style.display = 'flex';

        saveBtn.innerHTML = origText;
        saveBtn.disabled = false;
    } catch (err) {
        console.error('Save error:', err);
        saveBtn.innerHTML = origText;
        saveBtn.disabled = false;
    }
}

/**
 * Cancel — dismiss the save success modal without re-rendering
 */
function mfrCancelModal() {
    document.getElementById('mfrSaveModal').style.display = 'none';
}

/**
 * Dismiss the save success modal
 */
function mfrDismissModal() {
    document.getElementById('mfrSaveModal').style.display = 'none';
    renderMfrColumns();
}

async function mfrApplyNow() {
    document.getElementById('mfrSaveModal').style.display = 'none';
    const dist = state.adminActiveTab;
    const wf = state.workflowState[dist];
    if (wf.running) return;

    wf.running = true;
    wf.status = 'dispatching';
    wf.conclusion = null;
    wf.runId = null;

    try {
        const res = await fetch(`${GITHUB_PROXY_BASE}?action=dispatch-workflow`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ distributor: dist }),
        });
        const result = await res.json();

        if (!result.success) {
            wf.running = false;
            wf.status = 'error';
            showWorkflowToast(dist, false, result.error || 'Dispatch failed');
            return;
        }

        if (result.run_id) {
            wf.runId = result.run_id;
            wf.status = result.status || 'queued';
        } else {
            await new Promise(r => setTimeout(r, 3000));
            const foundId = await findLatestRunId(dist);
            if (foundId) {
                wf.runId = foundId;
                wf.status = 'queued';
            } else {
                wf.status = 'queued';
            }
        }

        startWorkflowPolling(dist);
        showWorkflowRunningToast(dist);
    } catch (err) {
        console.error('Workflow dispatch error:', err);
        wf.running = false;
        wf.status = 'error';
        showWorkflowToast(dist, false, 'Network error dispatching workflow');
    }
}

// ── Workflow Dispatch & Monitoring (Phase 9.3) ──────────────────────────

async function findLatestRunId(dist) {
    try {
        const res = await fetch(`${GITHUB_PROXY_BASE}?action=list-runs&distributor=${dist}`);
        const data = await res.json();
        if (data.runs && data.runs.length > 0) {
            const recent = data.runs[0];
            // Only use if it was created very recently (within 30 seconds)
            const createdAt = new Date(recent.created_at);
            const now = new Date();
            if (now - createdAt < 30000 && recent.status !== 'completed') {
                return recent.run_id;
            }
        }
    } catch (err) {
        console.error('list-runs fallback error:', err);
    }
    return null;
}

function startWorkflowPolling(dist) {
    stopWorkflowPolling(dist);
    // Poll every 8 seconds
    state.workflowPollingTimers[dist] = setInterval(() => pollWorkflowStatus(dist), 8000);
}

function stopWorkflowPolling(dist) {
    if (state.workflowPollingTimers[dist]) {
        clearInterval(state.workflowPollingTimers[dist]);
        delete state.workflowPollingTimers[dist];
    }
}

async function pollWorkflowStatus(dist) {
    const wf = state.workflowState[dist];
    if (!wf.running) {
        stopWorkflowPolling(dist);
        return;
    }

    try {
        if (wf.runId) {
            const res = await fetch(`${GITHUB_PROXY_BASE}?action=workflow-status&run_id=${wf.runId}`);
            const data = await res.json();

            wf.status = data.status;
            wf.conclusion = data.conclusion;

            // Update running toast text
            const runningToastEl = document.querySelector(`[data-workflow-dist="${dist}"] .workflow-toast-body span`);
            if (runningToastEl) {
                if (data.status === 'queued') runningToastEl.textContent = 'Import queued, waiting to start...';
                else if (data.status === 'in_progress') runningToastEl.textContent = 'Import workflow running...';
            }

            if (data.status === 'completed') {
                wf.running = false;
                stopWorkflowPolling(dist);
                // Remove running toast
                const runningToast = document.querySelector(`[data-workflow-dist="${dist}"]`);
                if (runningToast) runningToast.remove();
                const success = data.conclusion === 'success';
                showWorkflowToast(dist, success, success ? 'Import completed successfully' : `Import ${data.conclusion || 'failed'}`);
                // Store completion time for Last Run display
                state.workflowLastRun[dist] = new Date().toISOString();
                // Re-render stats to update Last Run
                const filterData = state.adminFilterData[dist];
                if (filterData) {
                    if (!filterData.stats) filterData.stats = {};
                    filterData.stats.last_run = state.workflowLastRun[dist];
                    renderMfrStats(dist, filterData);
                }
            }
        } else {
            // Still no run_id — try list-runs fallback
            const foundId = await findLatestRunId(dist);
            if (foundId) {
                wf.runId = foundId;
            }
        }
    } catch (err) {
        console.error('Poll workflow status error:', err);
    }
}

const DIST_LABELS = { tdsynnex: 'TD Synnex', sonypro: 'Sony Pro', sonyconsumer: 'Sony Consumer', ingram: 'Ingram Micro', adi: 'ADI Global', dandh: 'D&H' };

function showWorkflowToast(dist, success, message) {
    const container = document.getElementById('workflowToastContainer');
    if (!container) return;

    const label = DIST_LABELS[dist] || dist;
    const toast = document.createElement('div');
    toast.className = `workflow-toast ${success ? 'workflow-toast--success' : 'workflow-toast--failure'}`;
    toast.innerHTML = `
        <div class="workflow-toast-icon">${success
            ? '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"></polyline></svg>'
            : '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>'
        }</div>
        <div class="workflow-toast-body">
            <strong>${label}</strong>
            <span>${escHtml(message)}</span>
        </div>
        <button class="workflow-toast-close" onclick="this.parentElement.remove()">&times;</button>
    `;
    container.appendChild(toast);

    // Auto-dismiss after 10 seconds
    setTimeout(() => {
        if (toast.parentElement) {
            toast.classList.add('workflow-toast--fading');
            setTimeout(() => toast.remove(), 300);
        }
    }, 10000);
}

function showWorkflowRunningToast(dist) {
    const container = document.getElementById('workflowToastContainer');
    if (!container) return;

    // Remove any existing running toast for this distributor
    const existing = container.querySelector(`[data-workflow-dist="${dist}"]`);
    if (existing) existing.remove();

    const label = DIST_LABELS[dist] || dist;
    const toast = document.createElement('div');
    toast.className = 'workflow-toast workflow-toast--running';
    toast.setAttribute('data-workflow-dist', dist);
    toast.innerHTML = `
        <div class="workflow-toast-icon workflow-toast-icon--running">
            <div class="mfr-workflow-spinner-sm"></div>
        </div>
        <div class="workflow-toast-body">
            <strong>${label}</strong>
            <span>Import workflow running...</span>
        </div>
    `;
    container.appendChild(toast);
}

/**
 * Escape HTML entities
 */
function escHtml(str) {
    const div = document.createElement('div');
    div.textContent = str;
    return div.innerHTML;
}

/**
 * Escape for use in HTML attributes (single-quote safe)
 */
function escAttr(str) {
    return str.replace(/&/g, '&amp;').replace(/'/g, '&#39;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/**
 * Render the A-Z letter filter bar
 */
function renderLetterBar() {
    const dist = state.adminActiveTab;
    const data = state.adminFilterData[dist];
    const bar = document.getElementById('mfrLetterBar');
    if (!bar) return;

    if (!data) {
        bar.innerHTML = '';
        return;
    }

    const allNames = data.all_known_manufacturers || [];
    // Count which letters have manufacturers
    const letterCounts = {};
    for (const name of allNames) {
        const letter = name.charAt(0).toUpperCase();
        if (/[A-Z]/.test(letter)) {
            letterCounts[letter] = (letterCounts[letter] || 0) + 1;
        }
    }

    const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');
    const currentFilter = state.adminLetterFilter;

    let html = `<button class="mfr-admin-letter-btn mfr-admin-letter-btn--all${currentFilter === 'All' ? ' active' : ''}" onclick="selectMfrLetter('All')">All</button>`;

    for (const letter of letters) {
        const hasItems = letterCounts[letter] > 0;
        const isActive = currentFilter === letter;
        html += `<button class="mfr-admin-letter-btn${isActive ? ' active' : ''}" ${!hasItems ? 'disabled' : ''} onclick="selectMfrLetter('${letter}')">${letter}</button>`;
    }

    html += `<span class="mfr-letter-scope-divider"></span>`;
    html += `<span class="mfr-letter-scope-group">`;
    html += `<span class="mfr-letter-scope-label">Applies to:</span>`;
    const scope = state.adminLetterScope;
    html += `<button class="mfr-letter-scope-btn${scope === 'available' ? ' active' : ''}" onclick="setMfrLetterScope('available')">Available</button>`;
    html += `<button class="mfr-letter-scope-btn${scope === 'included' ? ' active' : ''}" onclick="setMfrLetterScope('included')">Included</button>`;
    html += `<button class="mfr-letter-scope-btn${scope === 'both' ? ' active' : ''}" onclick="setMfrLetterScope('both')">Both</button>`;
    html += `</span>`;

    bar.innerHTML = html;
}

/**
 * Set letter filter scope (available, included, both)
 */
function setMfrLetterScope(scope) {
    state.adminLetterScope = scope;
    renderLetterBar();
    renderMfrColumns();
}

/**
 * Select a letter filter
 */
function selectMfrLetter(letter) {
    state.adminLetterFilter = letter;
    renderLetterBar();
    renderMfrColumns();
}

// =====================================================
// ADMIN: NAME RESOLUTION
// =====================================================
function selectAdminResolutionTab(dist) {
    state.adminResolutionTab = dist;
    state.adminResolutions = new Map();
    document.querySelectorAll('#adminResolutionTabs .mfr-admin-tab').forEach(t => {
        t.classList.toggle('active', t.dataset.dist === dist);
    });
    loadAdminResolutionData(dist);
}

async function loadAdminResolutionData(dist) {
    const loading = document.getElementById('adminResolutionLoading');
    const empty = document.getElementById('adminResolutionEmpty');
    const content = document.getElementById('adminResolutionContent');
    const stats = document.getElementById('adminResolutionStats');

    if (loading) loading.style.display = '';
    if (empty) empty.style.display = 'none';
    if (content) content.style.display = 'none';

    try {
        // Fetch all manufacturer names for this distributor
        let rpcName, fieldName;
        if (isTdFamily(dist)) {
            rpcName = `get_${TD_FAMILY[dist].rpc}_manufacturers`;
            fieldName = 'manufacturer_name';
        } else if (dist === 'ingram') {
            rpcName = 'get_ingram_manufacturers';
            fieldName = 'manufacturer';
        } else if (dist === 'almo') {
            rpcName = 'get_almo_manufacturers';
            fieldName = 'manufacturer';
        } else if (dist === 'vendordirect') {
            rpcName = 'get_vendor_direct_manufacturers';
            fieldName = 'manufacturer';
        } else if (dist === 'teledynamics') {
            rpcName = 'get_teledynamics_manufacturers';
            fieldName = 'manufacturer';
        } else if (dist === 'dandh') {
            rpcName = 'get_dandh_manufacturers';
            fieldName = 'manufacturer';
        } else {
            rpcName = 'get_adi_manufacturers';
            fieldName = 'manufacturer';
        }

        const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${rpcName}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify(dist === 'ingram' ? { p_search: null } : {})
        });

        if (!response.ok) throw new Error(`RPC failed: ${response.status}`);
        const data = await response.json();
        const allNames = data.map(r => r[fieldName]).filter(Boolean).sort(compareNamesCaseInsensitive);

        // Reload mappings to ensure fresh data
        await loadManufacturerMappings();

        // The user switched tabs while this was loading - a newer call owns
        // the table, so don't overwrite it with this distributor's names.
        if (dist !== state.adminResolutionTab) return;

        state.vdVendorEditing = null;
        if (dist === 'vendordirect') {
            try {
                state.vdVendorOverrides = await loadVdVendorOverrides();
            } catch (err) {
                console.warn('[VDVendor]', err);
                state.vdVendorOverrides = new Map();
                showStatus('Vendor overrides could not be loaded - the Vendor column may be out of date.', 'error');
            }
            if (dist !== state.adminResolutionTab) return;
        }

        // Determine which alias field to check
        let aliasField;
        if (isTdFamily(dist)) aliasField = TD_FAMILY[dist].aliasField;
        else if (dist === 'ingram') aliasField = 'ingram_micro_aliases';
        else if (dist === 'almo') aliasField = 'almo_aliases';
        else if (dist === 'vendordirect') aliasField = 'vendor_direct_aliases';
        else if (dist === 'teledynamics') aliasField = 'teledynamics_aliases';
        else if (dist === 'dandh') aliasField = 'dandh_aliases';
        else aliasField = 'adi_global_aliases';

        // Build map of distributor name (uppercase) → canonical name
        const mappedLookup = new Map();
        (state.manufacturerMappingsData || []).forEach(mapping => {
            const aliases = mapping[aliasField] || [];
            aliases.forEach(alias => mappedLookup.set(alias.toUpperCase(), mapping.canonical_name));
        });

        // Build full data array with mapped status
        state.adminResolutionAllData = allNames.map(name => {
            const canonical = mappedLookup.get(name.toUpperCase());
            return { name, mapped: !!canonical, canonicalName: canonical || '' };
        });

        // Use Zoho Manufacturers module names for dropdown (prefetched via client script)
        // Fall back to Supabase canonical names only if Zoho list not available
        if (state.prefetchedManufacturers && state.prefetchedManufacturers.length > 0) {
            state.adminCanonicalNames = [...state.prefetchedManufacturers];
        } else {
            const canonicalSet = new Set();
            (state.manufacturerMappingsData || []).forEach(mapping => {
                if (mapping.canonical_name) canonicalSet.add(mapping.canonical_name);
            });
            state.adminCanonicalNames = [...canonicalSet].sort(compareNamesCaseInsensitive);
        }

        state.adminResolutions = new Map();

        // Count stats
        const mappedCount = state.adminResolutionAllData.filter(d => d.mapped).length;
        const unmappedCount = state.adminResolutionAllData.filter(d => !d.mapped).length;

        // Render stats
        if (stats) {
            stats.innerHTML = `
                <div class="mfr-admin-stat">
                    <span class="mfr-admin-stat-label">Total</span>
                    <span class="mfr-admin-stat-val">${allNames.length}</span>
                </div>
                <div class="mfr-admin-stat-separator"></div>
                <div class="mfr-admin-stat">
                    <span class="mfr-admin-stat-label">Mapped</span>
                    <span class="mfr-admin-stat-val mfr-admin-stat-val--accent">${mappedCount}</span>
                </div>
                <div class="mfr-admin-stat-separator"></div>
                <div class="mfr-admin-stat">
                    <span class="mfr-admin-stat-label">Unmapped</span>
                    <span class="mfr-admin-stat-val" style="${unmappedCount > 0 ? 'color: var(--color-warning);' : ''}">${unmappedCount}</span>
                </div>
            `;
        }

        if (loading) loading.style.display = 'none';

        // Apply filter and render
        applyAdminResolutionFilter();
    } catch (error) {
        console.error('[AdminResolution] Error loading data:', error);
        if (loading) loading.style.display = 'none';
        if (stats) stats.innerHTML = '<span style="color: var(--color-error); font-size: var(--font-size-xs);">Error loading manufacturer data</span>';
    }
}

function setAdminResolutionFilter(filter) {
    state.adminResolutionFilter = filter;
    state.adminResolutions = new Map();
    // Update filter button active states
    document.querySelectorAll('.admin-resolution-filter-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.filter === filter);
    });
    applyAdminResolutionFilter();
}

function applyAdminResolutionFilter() {
    const empty = document.getElementById('adminResolutionEmpty');
    const content = document.getElementById('adminResolutionContent');
    const filter = state.adminResolutionFilter;

    let filtered;
    if (filter === 'mapped') {
        filtered = state.adminResolutionAllData.filter(d => d.mapped);
    } else if (filter === 'unmapped') {
        filtered = state.adminResolutionAllData.filter(d => !d.mapped);
    } else {
        filtered = [...state.adminResolutionAllData];
    }

    state.adminResolutionData = filtered;

    if (filtered.length === 0) {
        if (empty) {
            empty.style.display = '';
            // Update empty message based on filter
            const p = empty.querySelector('p');
            const span = empty.querySelector('span');
            if (filter === 'unmapped') {
                if (p) p.textContent = 'All manufacturers are mapped!';
                if (span) span.textContent = 'No unmapped manufacturer names found for this distributor.';
            } else if (filter === 'mapped') {
                if (p) p.textContent = 'No mapped manufacturers yet';
                if (span) span.textContent = 'No manufacturer names have been mapped for this distributor.';
            } else {
                if (p) p.textContent = 'No manufacturers found';
                if (span) span.textContent = 'No manufacturer data available for this distributor.';
            }
        }
        if (content) content.style.display = 'none';
    } else {
        if (empty) empty.style.display = 'none';
        if (content) content.style.display = '';
        renderAdminResolutionTable();
    }
}

function toggleAdminNav() {
    const nav = document.getElementById('adminNav');
    if (nav) {
        nav.classList.toggle('collapsed');
    }
}

function renderAdminResolutionTable() {
    const tbody = document.getElementById('adminResolutionTableBody');
    if (!tbody) return;

    let html = '';
    state.adminResolutionData.forEach((entry, index) => {
        const escaped = entry.name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

        if (entry.mapped) {
            const canonEscaped = entry.canonicalName.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
            const resolution = state.adminResolutions.get(index);

            if (resolution) {
                // Mapped row being edited — show editable controls
                const inputDisabled = resolution.type === 'existing' ? ' disabled' : '';
                const inputValue = resolution.type === 'new' ? resolution.value : '';
                const ddDisabled = resolution.type === 'new' ? ' dd-disabled' : '';
                const ddText = resolution.type === 'existing' ? escapeHtml(resolution.value) : '-- Select From Zoho --';
                const ddPlaceholder = resolution.type === 'existing' ? '' : ' placeholder';
                const ddClearBtn = resolution.type === 'existing' ? `<span class="res-dropdown-clear" onclick="event.stopPropagation(); clearResSelection('admin', ${index})" title="Clear selection"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="12" height="12"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></span>` : '';

                html += `<tr class="mfr-row row-valid row-editing" id="admin-res-row-${index}">
                    <td class="col-source">
                        <span class="mfr-name-cell">${escaped}</span>
                    </td>
                    <td>
                        <div class="res-dropdown${ddDisabled}" id="admin-res-dd-${index}">
                            <button type="button" class="res-dropdown-trigger" id="admin-res-dd-trigger-${index}" onclick="toggleResDropdown('admin', ${index})">
                                <span class="res-dropdown-text${ddPlaceholder}" id="admin-res-dd-text-${index}">${ddText}</span>
                                ${ddClearBtn}
                                <svg class="mfr-dropdown-arrow" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9l6 6 6-6"/></svg>
                            </button>
                        </div>
                    </td>
                    <td class="td-or"></td>
                    <td>
                        <div class="mfr-input-wrapper">
                            <input type="text" class="mfr-input" id="admin-res-input-${index}" data-index="${index}" placeholder="Enter new name..." oninput="handleAdminResInput(${index})" value="${inputValue}"${inputDisabled}>
                            <span id="admin-res-status-${index}" class="mfr-row-status show valid">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14">
                                    <path d="M5 12l5 5L20 7"/>
                                </svg>
                            </span>
                            <button class="admin-res-cancel-btn" onclick="cancelAdminResEdit(${index})" title="Cancel edit">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14">
                                    <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
                                </svg>
                            </button>
                        </div>
                    </td>
                    ${vdVendorCellHtml(entry, index)}
                </tr>`;
            } else {
                // Mapped row — read-only with edit button
                html += `<tr class="mfr-row row-valid" id="admin-res-row-${index}">
                    <td class="col-source">
                        <span class="mfr-name-cell">${escaped}</span>
                    </td>
                    <td>
                        <span class="admin-res-mapped-value">${canonEscaped}</span>
                    </td>
                    <td class="td-or"></td>
                    <td>
                        <div class="admin-res-mapped-actions">
                            <span class="mfr-row-status show valid">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14">
                                    <path d="M5 12l5 5L20 7"/>
                                </svg>
                            </span>
                            <button class="admin-res-edit-btn" onclick="editAdminResMapping(${index})" title="Edit mapping">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14">
                                    <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                                    <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                                </svg>
                            </button>
                        </div>
                    </td>
                    ${vdVendorCellHtml(entry, index)}
                </tr>`;
            }
        } else {
            // Unmapped row — editable dropdown + create new
            const resolution = state.adminResolutions.get(index);
            const isResolved = !!resolution;
            const rowClass = isResolved ? ' row-valid' : '';
            const inputDisabled = resolution && resolution.type === 'existing' ? ' disabled' : '';
            const inputValue = resolution && resolution.type === 'new' ? resolution.value : '';
            const ddDisabled = resolution && resolution.type === 'new' ? ' dd-disabled' : '';
            const ddText = resolution && resolution.type === 'existing' ? escapeHtml(resolution.value) : '-- Select From Zoho --';
            const ddPlaceholder = resolution && resolution.type === 'existing' ? '' : ' placeholder';
            const ddClearBtn = resolution && resolution.type === 'existing' ? `<span class="res-dropdown-clear" onclick="event.stopPropagation(); clearResSelection('admin', ${index})" title="Clear selection"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="12" height="12"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></span>` : '';

            html += `<tr class="mfr-row${rowClass}" id="admin-res-row-${index}">
                <td class="col-source">
                    <span class="mfr-name-cell">${escaped}</span>
                </td>
                <td>
                    <div class="res-dropdown${ddDisabled}" id="admin-res-dd-${index}">
                        <button type="button" class="res-dropdown-trigger" id="admin-res-dd-trigger-${index}" onclick="toggleResDropdown('admin', ${index})">
                            <span class="res-dropdown-text${ddPlaceholder}" id="admin-res-dd-text-${index}">${ddText}</span>
                            ${ddClearBtn}
                            <svg class="mfr-dropdown-arrow" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9l6 6 6-6"/></svg>
                        </button>
                    </div>
                </td>
                <td class="td-or"></td>
                <td>
                    <div class="mfr-input-wrapper">
                        <input type="text" class="mfr-input" id="admin-res-input-${index}" data-index="${index}" placeholder="Enter new name..." oninput="handleAdminResInput(${index})" value="${inputValue}"${inputDisabled}>
                        <span id="admin-res-status-${index}" class="mfr-row-status${isResolved ? ' show valid' : ''}">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14">
                                <path d="M5 12l5 5L20 7"/>
                            </svg>
                        </span>
                    </div>
                </td>
                ${vdVendorCellHtml(entry, index)}
            </tr>`;
        }
    });

    tbody.innerHTML = html;
    const table = tbody.closest('table');
    if (table) table.classList.toggle('show-vendor-col', state.adminResolutionTab === 'vendordirect');
    updateAdminResolutionStatus();
}

// =====================================================
// ADMIN: VENDOR DIRECT VENDOR OVERRIDES
// =====================================================
// Vendor Direct only. Lets one Vendor Direct manufacturer name (e.g. "Sony
// Pro") put a specific Zoho Vendor on its quote lines, even when several
// names map to the same Zoho Manufacturer. Stored in Supabase
// vendor_direct_vendor_overrides; the widget sends the chosen vendor with each
// product and Client Script v1.27+ uses it. Names without an override keep
// using the Zoho Manufacturer's Vendor_Direct_Account. Saved immediately,
// separately from Save Mappings.

const VD_VENDOR_TABLE = 'vendor_direct_vendor_overrides';
let vdVendorSearchTimer = null;

function supabaseHeaders(extra) {
    return Object.assign({
        'Content-Type': 'application/json',
        'apikey': SUPABASE_ANON_KEY,
        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
    }, extra || {});
}

// Map of lower-cased Vendor Direct manufacturer name -> {id, name}
async function loadVdVendorOverrides() {
    const res = await fetch(`${SUPABASE_URL}/rest/v1/${VD_VENDOR_TABLE}?select=vd_manufacturer,zoho_vendor_id,zoho_vendor_name`, {
        headers: supabaseHeaders()
    });
    if (!res.ok) throw new Error(`Vendor overrides failed to load: ${res.status}`);
    const rows = await res.json();
    const map = new Map();
    rows.forEach(r => map.set(String(r.vd_manufacturer).toLowerCase(), { id: String(r.zoho_vendor_id), name: r.zoho_vendor_name }));
    return map;
}

function vdVendorCellHtml(entry, index) {
    if (state.adminResolutionTab !== 'vendordirect') return '<td class="td-vendor"></td>';
    const override = (state.vdVendorOverrides || new Map()).get(entry.name.toLowerCase());

    if (state.vdVendorEditing === index) {
        return `<td class="td-vendor">
            <div class="vd-vendor-editor">
                <div class="vd-vendor-search-row">
                    <input type="text" class="mfr-input" id="vd-vendor-input-${index}" placeholder="Search Zoho vendors..." oninput="handleVdVendorSearchInput(${index})" autocomplete="off">
                    <button class="admin-res-cancel-btn" onclick="cancelVdVendorEdit()" title="Cancel">
                        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                    </button>
                </div>
                <div class="vd-vendor-results" id="vd-vendor-results-${index}"><span class="vd-vendor-hint">Type at least 2 letters</span></div>
            </div>
        </td>`;
    }

    if (override) {
        return `<td class="td-vendor">
            <div class="vd-vendor-cell">
                <span class="vd-vendor-name" title="${escapeHtml(override.name)}">${escapeHtml(override.name)}</span>
                <button class="admin-res-edit-btn" onclick="startVdVendorEdit(${index})" title="Change vendor">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                </button>
                <button class="admin-res-edit-btn" onclick="clearVdVendorOverride(${index})" title="Clear (use manufacturer default)">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                </button>
            </div>
        </td>`;
    }

    return `<td class="td-vendor">
        <div class="vd-vendor-cell">
            <span class="vd-vendor-default" title="Uses the Zoho Manufacturer's Vendor Direct Account">Manufacturer default</span>
            <button class="vd-vendor-set-btn" onclick="startVdVendorEdit(${index})">Set vendor</button>
        </div>
    </td>`;
}

function startVdVendorEdit(index) {
    state.vdVendorEditing = index;
    state.vdVendorResults = [];
    renderAdminResolutionTable();
    const input = document.getElementById(`vd-vendor-input-${index}`);
    if (input) input.focus();
}

function cancelVdVendorEdit() {
    state.vdVendorEditing = null;
    state.vdVendorResults = [];
    renderAdminResolutionTable();
}

function handleVdVendorSearchInput(index) {
    clearTimeout(vdVendorSearchTimer);
    const input = document.getElementById(`vd-vendor-input-${index}`);
    const query = input ? input.value.trim() : '';
    const resultsEl = document.getElementById(`vd-vendor-results-${index}`);
    if (query.length < 2) {
        if (resultsEl) resultsEl.innerHTML = '<span class="vd-vendor-hint">Type at least 2 letters</span>';
        return;
    }
    vdVendorSearchTimer = setTimeout(() => searchVdVendors(index, query), 300);
}

// Zoho Vendors search through the embedded-app SDK (same SDK the resolution
// panel uses for ZOHO.CRM.API.getAllRecords on Manufacturers).
async function searchVdVendors(index, query) {
    const resultsEl = document.getElementById(`vd-vendor-results-${index}`);
    if (!resultsEl) return;
    if (typeof ZOHO === 'undefined' || !ZOHO.CRM || !ZOHO.CRM.API || !ZOHO.CRM.API.searchRecord) {
        resultsEl.innerHTML = '<span class="vd-vendor-hint vd-vendor-error">Vendor search only works inside Zoho.</span>';
        return;
    }
    resultsEl.innerHTML = '<span class="vd-vendor-hint">Searching...</span>';
    try {
        const resp = await ZOHO.CRM.API.searchRecord({ Entity: 'Vendors', Type: 'word', Query: query });
        const records = (resp && Array.isArray(resp.data)) ? resp.data : [];
        // Ignore a slow response for an older query
        const input = document.getElementById(`vd-vendor-input-${index}`);
        if (!input || input.value.trim() !== query) return;
        state.vdVendorResults = records
            .filter(r => r && r.id && r.Vendor_Name)
            .map(r => ({ id: String(r.id), name: r.Vendor_Name }))
            .slice(0, 25);
        if (state.vdVendorResults.length === 0) {
            resultsEl.innerHTML = '<span class="vd-vendor-hint">No vendors found</span>';
            return;
        }
        resultsEl.innerHTML = state.vdVendorResults.map((v, i) =>
            `<button class="vd-vendor-option" onclick="saveVdVendorOverride(${index}, ${i})">${escapeHtml(v.name)}</button>`
        ).join('');
    } catch (err) {
        console.error('[VDVendor] Search failed:', err);
        resultsEl.innerHTML = '<span class="vd-vendor-hint vd-vendor-error">Search failed - see console</span>';
    }
}

async function saveVdVendorOverride(index, resultIndex) {
    const entry = state.adminResolutionData[index];
    const vendor = (state.vdVendorResults || [])[resultIndex];
    if (!entry || !vendor) return;
    try {
        const res = await fetch(`${SUPABASE_URL}/rest/v1/${VD_VENDOR_TABLE}?on_conflict=vd_manufacturer`, {
            method: 'POST',
            headers: supabaseHeaders({ 'Prefer': 'resolution=merge-duplicates,return=minimal' }),
            body: JSON.stringify([{
                vd_manufacturer: entry.name,
                zoho_vendor_id: vendor.id,
                zoho_vendor_name: vendor.name,
                updated_at: new Date().toISOString()
            }])
        });
        if (!res.ok) throw new Error(`${res.status} ${await res.text()}`);
        state.vdVendorOverrides.set(entry.name.toLowerCase(), { id: vendor.id, name: vendor.name });
        state.vdVendorEditing = null;
        renderAdminResolutionTable();
        showStatus(`${escapeHtml(entry.name)} items will use vendor ${escapeHtml(vendor.name)}`, 'success');
    } catch (err) {
        console.error('[VDVendor] Save failed:', err);
        showStatus('Could not save vendor: ' + escapeHtml(err.message), 'error');
    }
}

async function clearVdVendorOverride(index) {
    const entry = state.adminResolutionData[index];
    if (!entry) return;
    try {
        const res = await fetch(`${SUPABASE_URL}/rest/v1/${VD_VENDOR_TABLE}?vd_manufacturer=eq.${encodeURIComponent(entry.name)}`, {
            method: 'DELETE',
            headers: supabaseHeaders({ 'Prefer': 'return=minimal' })
        });
        if (!res.ok) throw new Error(`${res.status} ${await res.text()}`);
        state.vdVendorOverrides.delete(entry.name.toLowerCase());
        renderAdminResolutionTable();
        showStatus(`${escapeHtml(entry.name)} items will use the manufacturer's default vendor`, 'success');
    } catch (err) {
        console.error('[VDVendor] Clear failed:', err);
        showStatus('Could not clear vendor: ' + escapeHtml(err.message), 'error');
    }
}

// =====================================================
// SHARED RESOLUTION DROPDOWN (used by admin + submit-flow)
// =====================================================

let resDropdownState = { open: false, prefix: null, index: null };

function ensureResDropdownPanel() {
    if (document.getElementById('resDropdownPanel')) return;
    const panel = document.createElement('div');
    panel.id = 'resDropdownPanel';
    panel.className = 'mfr-dropdown-panel res-dropdown-floating';
    panel.style.display = 'none';
    panel.innerHTML = `
        <div class="mfr-dropdown-search-wrap">
            <input type="text" class="mfr-dropdown-search" id="resDropdownSearch" placeholder="Filter names..." autocomplete="off">
        </div>
        <div class="mfr-dropdown-list" id="resDropdownList"></div>
    `;
    document.body.appendChild(panel);

    // Search input filtering
    panel.querySelector('#resDropdownSearch').addEventListener('input', function() {
        renderResDropdownOptions(this.value);
    });

    // Escape to close
    panel.querySelector('#resDropdownSearch').addEventListener('keydown', function(e) {
        if (e.key === 'Escape') closeResDropdown();
    });

    // Click on option
    panel.querySelector('#resDropdownList').addEventListener('click', function(e) {
        const option = e.target.closest('.mfr-dropdown-option');
        if (option) {
            selectResDropdownOption(option.dataset.value);
        }
    });

    // Click outside to close
    document.addEventListener('click', function(e) {
        if (!resDropdownState.open) return;
        const panel = document.getElementById('resDropdownPanel');
        // Check if click is on the panel or on any trigger button
        if (panel && panel.contains(e.target)) return;
        if (e.target.closest('.res-dropdown-trigger')) return;
        closeResDropdown();
    });
}

function toggleResDropdown(prefix, index) {
    const ddContainer = document.getElementById(`${prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-${index}`);
    if (ddContainer && ddContainer.classList.contains('dd-disabled')) return;

    // If same dropdown is open, close it
    if (resDropdownState.open && resDropdownState.prefix === prefix && resDropdownState.index === index) {
        closeResDropdown();
        return;
    }

    ensureResDropdownPanel();
    closeResDropdown(); // close any other open dropdown

    const triggerId = `${prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-trigger-${index}`;
    const trigger = document.getElementById(triggerId);
    const panel = document.getElementById('resDropdownPanel');
    if (!trigger || !panel) return;

    // Position panel relative to trigger, flipping above if insufficient space below
    const rect = trigger.getBoundingClientRect();
    const panelMaxH = 330; // ~280px list + ~36px search + padding
    const spaceBelow = window.innerHeight - rect.bottom;
    const spaceAbove = rect.top;
    const flipAbove = spaceBelow < panelMaxH && spaceAbove > spaceBelow;

    panel.style.position = 'fixed';
    panel.style.left = rect.left + 'px';
    panel.style.width = Math.max(rect.width, 280) + 'px';

    if (flipAbove) {
        panel.style.top = 'auto';
        panel.style.bottom = (window.innerHeight - rect.top + 2) + 'px';
        panel.style.maxHeight = Math.min(spaceAbove - 10, panelMaxH) + 'px';
    } else {
        panel.style.bottom = 'auto';
        panel.style.top = (rect.bottom + 2) + 'px';
        panel.style.maxHeight = Math.min(spaceBelow - 10, panelMaxH) + 'px';
    }

    resDropdownState = { open: true, prefix, index };

    // Get current selected value
    let selectedValue = '';
    if (prefix === 'admin') {
        const res = state.adminResolutions.get(index);
        if (res && res.type === 'existing') selectedValue = res.value;
    } else {
        const res = state.mfrResolutions.get(index);
        if (res && res.type === 'zoho') selectedValue = res.value;
    }

    renderResDropdownOptions('', selectedValue);
    panel.style.display = '';

    const search = document.getElementById('resDropdownSearch');
    if (search) { search.value = ''; setTimeout(() => search.focus(), 0); }

    // Mark trigger as open
    trigger.closest('.res-dropdown').classList.add('open');
}

function closeResDropdown() {
    const panel = document.getElementById('resDropdownPanel');
    if (panel) {
        panel.style.display = 'none';
        panel.style.bottom = '';
        panel.style.maxHeight = '';
    }

    if (resDropdownState.open) {
        const ddId = `${resDropdownState.prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-${resDropdownState.index}`;
        const dd = document.getElementById(ddId);
        if (dd) dd.classList.remove('open');
    }

    resDropdownState = { open: false, prefix: null, index: null };
}

function renderResDropdownOptions(filter, selectedOverride) {
    const list = document.getElementById('resDropdownList');
    if (!list) return;

    // Both panels use Zoho Manufacturers list; admin falls back to Supabase canonical names
    const options = state.prefetchedManufacturers.length > 0
        ? state.prefetchedManufacturers
        : (state.adminCanonicalNames || []);
    const filterLower = (filter || '').toLowerCase();
    const filtered = filterLower
        ? options.filter(m => m.toLowerCase().includes(filterLower))
        : options;

    // Determine selected value
    let selectedValue = selectedOverride;
    if (selectedValue === undefined && resDropdownState.open) {
        if (resDropdownState.prefix === 'admin') {
            const res = state.adminResolutions.get(resDropdownState.index);
            if (res && res.type === 'existing') selectedValue = res.value;
        } else {
            const res = state.mfrResolutions.get(resDropdownState.index);
            if (res && res.type === 'zoho') selectedValue = res.value;
        }
    }

    if (filtered.length === 0) {
        list.innerHTML = '<div class="mfr-dropdown-empty">' +
            (options.length === 0 ? 'No manufacturers loaded' : 'Not in Zoho yet - type the name in the new-name box instead') +
            '</div>';
        return;
    }

    list.innerHTML = filtered.map(m => {
        const isSelected = m === selectedValue;
        const esc = m.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
        return `<div class="mfr-dropdown-option${isSelected ? ' selected' : ''}" data-value="${esc}" title="${esc}">${esc}</div>`;
    }).join('');
}

function selectResDropdownOption(value) {
    const { prefix, index } = resDropdownState;

    // Toggle: clicking the already-selected value deselects it
    const currentRes = prefix === 'admin'
        ? state.adminResolutions.get(index)
        : state.mfrResolutions.get(index);
    const currentValue = currentRes && (currentRes.type === 'existing' || currentRes.type === 'zoho') ? currentRes.value : null;

    closeResDropdown();

    if (value === currentValue) {
        // Deselect — clear dropdown, re-enable input
        clearResDropdownSelection(prefix, index);
        const dd = document.getElementById(`${prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-${index}`);
        if (dd) dd.classList.remove('dd-disabled');

        if (prefix === 'admin') {
            const input = document.getElementById(`admin-res-input-${index}`);
            const row = document.getElementById(`admin-res-row-${index}`);
            const status = document.getElementById(`admin-res-status-${index}`);
            if (input) input.disabled = false;
            const existing = state.adminResolutions.get(index);
            const oldCanonical = existing ? existing.oldCanonicalName : undefined;
            // If editing a mapped row, keep resolution with oldCanonical but clear value
            if (oldCanonical) {
                state.adminResolutions.delete(index);
                renderAdminResolutionTable();
                return;
            }
            state.adminResolutions.delete(index);
            if (row) row.classList.remove('row-valid');
            if (status) status.classList.remove('show', 'valid');
            updateAdminResolutionStatus();
        } else {
            const input = document.getElementById(`mfr-input-${index}`);
            const row = document.getElementById(`mfr-row-${index}`);
            const status = document.getElementById(`mfr-status-${index}`);
            if (input) input.disabled = false;
            state.mfrResolutions.delete(index);
            if (row) row.classList.remove('row-valid');
            if (status) status.classList.remove('show', 'valid');
            updateMfrResolutionStatus();
        }
        return;
    }

    if (prefix === 'admin') {
        // Update trigger text
        const text = document.getElementById(`admin-res-dd-text-${index}`);
        if (text) { text.textContent = value; text.classList.remove('placeholder'); }

        // Call existing handler logic
        const input = document.getElementById(`admin-res-input-${index}`);
        const row = document.getElementById(`admin-res-row-${index}`);
        const status = document.getElementById(`admin-res-status-${index}`);
        const existing = state.adminResolutions.get(index);
        const oldCanonical = existing ? existing.oldCanonicalName : undefined;

        if (input) { input.value = ''; input.disabled = true; }
        const resolution = { type: 'existing', value: value };
        if (oldCanonical) resolution.oldCanonicalName = oldCanonical;
        state.adminResolutions.set(index, resolution);
        if (row) row.classList.add('row-valid');
        if (status) status.classList.add('show', 'valid');
        updateAdminResolutionStatus();
    } else {
        // Submit-flow resolution
        const text = document.getElementById(`mfr-res-dd-text-${index}`);
        if (text) { text.textContent = value; text.classList.remove('placeholder'); }

        const input = document.getElementById(`mfr-input-${index}`);
        const row = document.getElementById(`mfr-row-${index}`);
        const status = document.getElementById(`mfr-status-${index}`);

        if (input) { input.value = ''; input.disabled = true; }
        state.mfrResolutions.set(index, { type: 'zoho', value: value });
        if (row) row.classList.add('row-valid');
        if (status) status.classList.add('show', 'valid');
        updateMfrResolutionStatus();
    }
}

function clearResDropdownSelection(prefix, index) {
    const textEl = document.getElementById(`${prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-text-${index}`);
    if (textEl) {
        textEl.textContent = '-- Select From Zoho --';
        textEl.classList.add('placeholder');
    }
    const ddEl = document.getElementById(`${prefix === 'admin' ? 'admin-res' : 'mfr-res'}-dd-${index}`);
    if (ddEl) ddEl.classList.remove('dd-disabled');
}

function clearResSelection(prefix, index) {
    closeResDropdown();
    clearResDropdownSelection(prefix, index);

    if (prefix === 'admin') {
        const input = document.getElementById(`admin-res-input-${index}`);
        const row = document.getElementById(`admin-res-row-${index}`);
        const status = document.getElementById(`admin-res-status-${index}`);
        const existing = state.adminResolutions.get(index);
        const oldCanonical = existing ? existing.oldCanonicalName : undefined;
        if (input) input.disabled = false;
        if (oldCanonical) {
            // Editing a mapped row — mark for removal (unmap)
            state.adminResolutions.set(index, { type: 'remove', oldCanonicalName: oldCanonical });
            if (row) row.classList.remove('row-valid');
            if (row) row.classList.add('row-remove');
            if (status) status.classList.remove('show', 'valid');
        } else {
            state.adminResolutions.delete(index);
            if (row) row.classList.remove('row-valid');
            if (status) status.classList.remove('show', 'valid');
        }
        updateAdminResolutionStatus();
    } else {
        const input = document.getElementById(`mfr-input-${index}`);
        const row = document.getElementById(`mfr-row-${index}`);
        const status = document.getElementById(`mfr-status-${index}`);
        if (input) input.disabled = false;
        state.mfrResolutions.delete(index);
        if (row) row.classList.remove('row-valid');
        if (status) status.classList.remove('show', 'valid');
        updateMfrResolutionStatus();
    }
}

function handleAdminResInput(index) {
    const input = document.getElementById(`admin-res-input-${index}`);
    const row = document.getElementById(`admin-res-row-${index}`);
    const status = document.getElementById(`admin-res-status-${index}`);
    const existing = state.adminResolutions.get(index);
    const oldCanonical = existing ? existing.oldCanonicalName : undefined;

    if (input.value.trim()) {
        // Disable dropdown, clear its selection
        const dd = document.getElementById(`admin-res-dd-${index}`);
        if (dd) dd.classList.add('dd-disabled');
        clearResDropdownSelection('admin', index);
        const resolution = { type: 'new', value: input.value.trim() };
        if (oldCanonical) resolution.oldCanonicalName = oldCanonical;
        state.adminResolutions.set(index, resolution);
        if (row) row.classList.add('row-valid');
        if (status) status.classList.add('show', 'valid');
    } else {
        // Re-enable dropdown
        const dd = document.getElementById(`admin-res-dd-${index}`);
        if (dd) dd.classList.remove('dd-disabled');
        // If this was a mapped row being edited, deleting means cancel edit — re-render
        if (oldCanonical) {
            state.adminResolutions.delete(index);
            renderAdminResolutionTable();
            return;
        }
        state.adminResolutions.delete(index);
        if (row) row.classList.remove('row-valid');
        if (status) status.classList.remove('show', 'valid');
    }
    updateAdminResolutionStatus();
}

function editAdminResMapping(index) {
    const entry = state.adminResolutionData[index];
    if (!entry || !entry.mapped) return;

    // Pre-set the resolution to the current canonical name so the dropdown shows it selected
    state.adminResolutions.set(index, {
        type: 'existing',
        value: entry.canonicalName,
        oldCanonicalName: entry.canonicalName
    });

    // Re-render the table to show editable controls for this row
    renderAdminResolutionTable();
}

function cancelAdminResEdit(index) {
    state.adminResolutions.delete(index);
    renderAdminResolutionTable();
}

function updateAdminResolutionStatus() {
    const unmappedCount = state.adminResolutionData.filter(d => !d.mapped).length;
    const allResolutions = Array.from(state.adminResolutions.values());
    const resolved = state.adminResolutions.size;
    const removals = allResolutions.filter(r => r.type === 'remove').length;
    const edits = allResolutions.filter(r => r.oldCanonicalName && r.type !== 'remove' && r.type !== 'pending').length;
    const pending = allResolutions.filter(r => r.type === 'pending').length;
    const newResolutions = resolved - edits - removals - pending;
    const saveable = resolved - pending; // Everything except pending can be saved
    const dot = document.getElementById('adminResolutionDot');
    const text = document.getElementById('adminResolutionStatusText');
    const btn = document.getElementById('adminResolutionSaveBtn');

    if (unmappedCount === 0 && resolved === 0) {
        if (dot) { dot.classList.add('complete'); dot.classList.remove('incomplete'); }
        if (text) text.textContent = 'All mapped';
        if (btn) btn.disabled = true;
    } else {
        if (dot) {
            dot.classList.toggle('complete', saveable > 0);
            dot.classList.toggle('incomplete', saveable === 0);
        }
        const parts = [];
        if (unmappedCount > 0 && newResolutions > 0) parts.push(`${newResolutions} of ${unmappedCount} resolved`);
        if (edits > 0) parts.push(`${edits} edit${edits > 1 ? 's' : ''}`);
        if (removals > 0) parts.push(`${removals} removal${removals > 1 ? 's' : ''}`);
        if (text) text.textContent = parts.length > 0 ? parts.join(', ') : (unmappedCount > 0 ? `0 of ${unmappedCount} resolved` : 'All mapped');
        if (btn) btn.disabled = saveable === 0;
    }
}

async function saveAdminResolutions() {
    const btn = document.getElementById('adminResolutionSaveBtn');
    if (!btn || btn.disabled) return;

    const origHTML = btn.innerHTML;
    btn.innerHTML = '<div class="mfr-admin-spinner" style="width:14px;height:14px;border-width:2px;display:inline-block;"></div> Saving...';
    btn.disabled = true;

    try {
        const dist = state.adminResolutionTab;
        const mappings = [];

        for (const [index, resolution] of state.adminResolutions) {
            if (resolution.type === 'pending') continue; // Incomplete edit, skip
            const entry = state.adminResolutionData[index];
            if (resolution.type === 'remove') {
                // Unmap: remove alias from old canonical, no new canonical
                mappings.push({
                    distributor_name: entry.name,
                    canonical_name: '',
                    distributor: dist,
                    old_canonical_name: resolution.oldCanonicalName
                });
                continue;
            }
            const mapping = {
                distributor_name: entry.name,
                canonical_name: resolution.value,
                distributor: dist
            };
            if (resolution.oldCanonicalName && resolution.oldCanonicalName !== resolution.value) {
                mapping.old_canonical_name = resolution.oldCanonicalName;
            }
            mappings.push(mapping);
        }

        const result = await saveManufacturerMappingsBatch(mappings);

        if (result.success || result.saved_count >= 0) {
            console.log(`[AdminResolution] Saved ${result.saved_count} mappings`);
            // Reload to refresh the unmapped list
            await loadAdminResolutionData(dist);
            // Restore button after successful reload
            btn.innerHTML = origHTML;
            btn.disabled = true;
        } else {
            throw new Error('Save failed');
        }
    } catch (error) {
        console.error('[AdminResolution] Save error:', error);
        btn.innerHTML = origHTML;
        btn.disabled = false;
    }
}

// =====================================================
// ZOHO SDK INITIALIZATION
// =====================================================
document.addEventListener('DOMContentLoaded', function() {
    console.log('Widget DOM loaded, initializing...');
    hideUnreleasedDistributors();
    initZohoSDK();
    initLastSubmissionBanner();
    initEventListeners();
    initDragAndDrop();
    initResize();
    initQueueResize();
    checkProxyStatus();
    updateQueueUI();
    // Open on Universal Search (user request 2026-11-10; was Ingram Micro).
    // selectDistributor does the full UI sync: hides the manufacturer and
    // category filters and shows the "search every distributor" hint.
    selectDistributor('universal');
    loadManufacturerMappings();
    initMfrMappingsResize();
    initBulkPreviewResize();
    initBulkResultsResize();
    initBulkScrollWheelZoom();
    initMfrMappingsTooltip();

    // Set "Group by Manufacturer" checkbox to match default state
    const groupByMfrCheckbox = document.getElementById('groupByMfr');
    if (groupByMfrCheckbox) {
        groupByMfrCheckbox.checked = state.groupByManufacturer;
    }

    // Default: hide discount fields in single mode on initial load
    var initQueuePanel = document.querySelector('.queue-panel');
    var initDiscountToggle = document.getElementById('discountVisibilityToggle');
    var initEyeOpen = document.getElementById('discountEyeOpen');
    var initEyeClosed = document.getElementById('discountEyeClosed');
    if (initQueuePanel) {
        initQueuePanel.classList.add('discount-fields-hidden');
        if (initDiscountToggle) initDiscountToggle.classList.add('fields-hidden');
        if (initEyeOpen) initEyeOpen.style.display = 'none';
        if (initEyeClosed) initEyeClosed.style.display = '';
    }
});

// Zoho has started rendering the popup frame at the browser's default
// 150 px iframe height, which hides everything below the header. When the
// frame is that short, ask Zoho to size it back to the popup's real area.
// The popup is clamped to the screen (often ~1200 x 700, not the 1200 x 1000
// the Client Script requests), so resize to the last full-size viewport we
// saw, remembered across opens, rather than a fixed size that overflows the
// popup and adds scroll bars.
const FRAME_SIZE_KEY = 'cv_widget_frame_size';
// Zoho's popup container is 4 px narrower than the 1200 px popup the Client
// Script requests (measured: 1196 px), but Zoho sizes the frame to 1198 px.
// The 2 px overflow adds both scroll bars, so a full-height frame that is
// too wide also gets resized.
const FRAME_MAX_WIDTH = 1196;
const FRAME_HEIGHT_TRIM = 4;

function frameNeedsFit() {
    return window.innerHeight < 400 || window.innerWidth > FRAME_MAX_WIDTH;
}

// ===== FRAME FIT (2026-12-01, measured inside Zoho) =====
// Zoho's RESIZE handler gives the popup box and the widget frame the SAME
// pixel size, but the box has a 1 px border and a scrolling inner area, so
// the frame always overflowed it by 2 px: a horizontal scroll bar, whose
// 15 px then forced a vertical one. No pixel size can fix that. Zoho's own
// handler instead sizes the frame at 100% of the inner area when the message
// carries wdkVersion >= 1, which SDK 1.2's ZOHO.CRM.UI.Resize never sends.
// So the widget sends the RESIZE message itself, in the SDK's format, with
// wdkVersion: 1 added (see sendFillResize). Verified live in Zoho with the same
// sizing call: inner area and frame equal, no scroll bars.
// Height 93vh keeps the popup inside Zoho's max-height (browser window minus
// ~43 px); the width is the Client Script's popup width, and Zoho caps the
// box at the window width.
const ZOHO_FILL_WIDTH = '1200px';
const ZOHO_FILL_HEIGHT = '93vh';
let frameFilledThisOpen = false;

// self._zdksdk only exists once Zoho answers the SDK's get_zdk_url request,
// which it does not do for this popup (seen live 2026-12-01). So the widget
// sends the SDK's own message format itself, the same one ZOHO.CRM.UI.Resize
// sends (captured in Zoho), plus wdkVersion: 1. That needs the popup's
// uniqueID, which Zoho hands the SDK in its SET_CONTEXT message; listen for
// it here too (the listener is added before the SDK registers).
const zohoServiceOrigin = new URLSearchParams(window.location.search).get('serviceOrigin') || '';
let zohoUniqueId = null;

function findUniqueId(obj, depth) {
    if (!obj || typeof obj !== 'object' || depth > 4) return null;
    if (typeof obj.uniqueID === 'string' && obj.uniqueID) return obj.uniqueID;
    for (const key of Object.keys(obj)) {
        const found = findUniqueId(obj[key], depth + 1);
        if (found) return found;
    }
    return null;
}

window.addEventListener('message', (e) => {
    if (zohoUniqueId || !zohoServiceOrigin || e.origin !== zohoServiceOrigin) return;
    let msg = e.data;
    try { if (typeof msg === 'string') msg = JSON.parse(msg); } catch (err) { return; }
    if (msg && msg.eventName === 'SET_CONTEXT') {
        zohoUniqueId = findUniqueId(msg, 0);
    }
});

function sendFillResize() {
    const payload = {
        action: 'RESIZE',
        data: { width: ZOHO_FILL_WIDTH, height: ZOHO_FILL_HEIGHT },
        category: 'UI',
        sdkVersion: '1',
        wdkVersion: 1
    };
    if (zohoUniqueId && zohoServiceOrigin && window.parent !== window) {
        window.parent.postMessage({
            type: 'SDK.EVENT',
            eventName: 'CRM_EVENT',
            uniqueID: zohoUniqueId,
            time: Date.now(),
            // Zoho only handles a request that has a reply id; the SDK ignores
            // replies to ids it did not issue (checked in SDK 1.2)
            promiseid: 'cvFill' + Date.now(),
            data: payload,
            appOrigin: encodeURIComponent(window.location.protocol + '//' + window.location.host + window.location.pathname)
        }, zohoServiceOrigin);
        return 'sent';
    }
    const sdk = self._zdksdk;   // in case a later Zoho/SDK version does answer get_zdk_url
    if (sdk && typeof sdk.getContext === 'function') {
        return sdk.getContext().Event.Trigger('CRM_EVENT', payload, true);
    }
    return null;
}

function fitZohoFrame() {
    console.log('[Frame] viewport ' + window.innerWidth + 'x' + window.innerHeight);
    // The SDK sets self._zdksdk shortly after init; wait up to 3 s for it,
    // then fall back to the older pixel resize.
    let tries = 0;
    const attempt = () => {
        let pending = null;
        try {
            pending = sendFillResize();
        } catch (e) {
            console.warn('[Frame] fill resize threw:', e);
        }
        if (pending) {
            frameFilledThisOpen = true;
            console.log('[Frame] fill resize sent: ' + ZOHO_FILL_WIDTH + ' x ' + ZOHO_FILL_HEIGHT);
            Promise.resolve(pending)
                .then(r => console.log('[Frame] fill resize result:', r, 'viewport now ' + window.innerWidth + 'x' + window.innerHeight))
                .catch(e => console.warn('[Frame] fill resize failed:', e));
            return;
        }
        if (++tries < 30) {
            setTimeout(attempt, 100);
            return;
        }
        console.warn('[Frame] SDK messenger not available - using pixel resize');
        fitZohoFrameLegacy();
    };
    attempt();
}

// Pre-2026-12-01 pixel resize, kept only as the fallback above.
// The height trim must run once on every open, even when the frame is
// already 1196 px wide and tall enough: in that case frameNeedsFit() is false,
// so the 2026-11-30 trim never ran and both scroll bars stayed.
let frameTrimmedThisOpen = false;

function fitZohoFrameLegacy() {
    let height = null;
    if (window.innerHeight >= 400) {
        height = window.innerHeight;
        // Remember Zoho's own (untrimmed) size, not the size after our trim
        if (!frameTrimmedThisOpen) {
            try {
                localStorage.setItem(FRAME_SIZE_KEY, JSON.stringify({ h: height }));
            } catch (e) { /* storage unavailable */ }
        }
    }
    if (!frameNeedsFit() && frameTrimmedThisOpen) return;
    frameTrimmedThisOpen = true;
    if (!height) {
        try {
            const saved = JSON.parse(localStorage.getItem(FRAME_SIZE_KEY) || 'null');
            if (saved && saved.h >= 400) height = saved.h;
        } catch (e) { /* storage unavailable */ }
        // Never taller than the browser window minus browser chrome and
        // Zoho's popup margins; this is also the estimate when no full-size
        // frame has been seen yet.
        const maxHeight = Math.max(400, Math.min(1000, window.outerHeight - 320));
        height = height ? Math.min(height, maxHeight) : maxHeight;
    }
    const width = Math.min(window.innerWidth, FRAME_MAX_WIDTH);
    // Zoho's popup container is a few px smaller than the frame in BOTH
    // directions; trimming only the width left a vertical scroll bar
    // (2026-11-30). Trim the height by the same margin.
    height = Math.max(400, height - FRAME_HEIGHT_TRIM);
    try {
        if (!ZOHO.CRM || !ZOHO.CRM.UI || typeof ZOHO.CRM.UI.Resize !== 'function') {
            console.warn('[Frame] ZOHO.CRM.UI.Resize not available');
            return;
        }
        console.log('[Frame] resizing to ' + width + 'x' + height);
        ZOHO.CRM.UI.Resize({ height: String(height), width: String(width) })
            .then(r => console.log('[Frame] Resize result:', r, 'viewport now ' + window.innerHeight))
            .catch(e => console.warn('[Frame] Resize failed:', e));
    } catch (e) {
        console.warn('[Frame] Resize threw:', e);
    }
}

// The frame can also shrink after the widget has loaded, so re-check when
// the viewport changes. Capped so a Resize that Zoho ignores can't loop.
let frameRefitAttempts = 0;
let frameRefitTimer = null;
window.addEventListener('resize', () => {
    clearTimeout(frameRefitTimer);
    frameRefitTimer = setTimeout(() => {
        // Not needed once the frame fills Zoho's popup (it then follows the box)
        if (frameFilledThisOpen || !frameNeedsFit() || frameRefitAttempts >= 3) return;
        frameRefitAttempts++;
        fitZohoFrameLegacy();
    }, 250);
});

function initZohoSDK() {
    if (typeof ZOHO === 'undefined') {
        console.warn('ZOHO SDK not loaded. Running in standalone mode.');
        showStatus('Running in standalone mode (Zoho SDK not available)', 'info');
        return;
    }

    // Register event handlers BEFORE init() — PageLoad fires during init and would be missed otherwise
    ZOHO.embeddedApp.on("PageLoad", function(data) {
        console.log('PageLoad event received:', data);
        state.parentContext = data;
        fitZohoFrame();

        // Store pre-fetched manufacturers from Client Script (Phase 3)
        // PageLoad receives the full openPopup second arg: {data: {...}, wait: true}
        // Manufacturers are at data.data.manufacturers, same pattern as NotifyAndWait
        const pageData = data.data || data;
        // Quote "Price Check" button (cs-quote-price-check.js): own full-screen mode, js/price-check.js
        if (pageData && pageData.action === 'price_check' && typeof startPriceCheck === 'function') {
            startPriceCheck(pageData);
            return;
        }
        if (pageData && pageData.manufacturers && Array.isArray(pageData.manufacturers)) {
            state.prefetchedManufacturers = pageData.manufacturers.map(m => {
                // Handle both {id, name} objects and plain strings
                return typeof m === 'string' ? m : (m.name || m.Name || '');
            }).filter(name => name.length > 0).sort(compareNamesCaseInsensitive);
            console.log(`[MfrResolution] Received ${state.prefetchedManufacturers.length} manufacturers from Zoho`);
        }

        showStatus('Widget loaded. Select a manufacturer or enter a SKU to begin.', 'info');
    });

    ZOHO.embeddedApp.on("NotifyAndWait", function(data) {
        console.log('NotifyAndWait event received:', data);
        state.pendingResponseId = data.id;
        state.parentContext = data.data || {};

        // Also check NotifyAndWait for manufacturers (might come later)
        const eventData = data.data || {};
        if (eventData.manufacturers && Array.isArray(eventData.manufacturers) && state.prefetchedManufacturers.length === 0) {
            state.prefetchedManufacturers = eventData.manufacturers.map(m => {
                return typeof m === 'string' ? m : (m.name || m.Name || '');
            }).filter(name => name.length > 0).sort(compareNamesCaseInsensitive);
            console.log(`[MfrResolution] Received ${state.prefetchedManufacturers.length} manufacturers from NotifyAndWait`);
        }

        showStatus('Ready to search. Select products and click "Add to Queue".', 'info');
    });

    // Now call init() — PageLoad will fire and be caught by the handler above
    ZOHO.embeddedApp.init();
    console.log('ZOHO.embeddedApp.init() called');
}

// =====================================================
// EVENT LISTENERS
// =====================================================
function initEventListeners() {
    // Close manufacturer dropdown on outside click
    document.addEventListener('click', function(e) {
        const dropdown = document.getElementById('mfrDropdown');
        if (dropdown && !dropdown.contains(e.target)) {
            closeMfrDropdown(true);
        }
    });

    // Manufacturer dropdown: search filtering and keyboard
    const mfrDropdownSearch = document.getElementById('mfrDropdownSearch');
    if (mfrDropdownSearch) {
        mfrDropdownSearch.addEventListener('input', function() {
            renderMfrDropdownOptions(this.value);
        });
        mfrDropdownSearch.addEventListener('keydown', function(e) {
            if (e.key === 'Escape') {
                closeMfrDropdown(true);
                document.getElementById('mfrDropdownTrigger').focus();
            }
        });
    }

    // Manufacturer dropdown: option click via event delegation
    const mfrDropdownList = document.getElementById('mfrDropdownList');
    if (mfrDropdownList) {
        mfrDropdownList.addEventListener('click', function(e) {
            const option = e.target.closest('.mfr-dropdown-option');
            if (option) {
                selectMfrOption(option.dataset.value);
            }
        });
    }

    // SKU search field (single field for both SKU-first and filter modes)
    const skuSearch = document.getElementById('skuSearch');
    if (skuSearch) {
        skuSearch.addEventListener('input', () => {
            state.skuKeyword = skuSearch.value.trim();
        });
        skuSearch.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                handleLoadProducts();
            }
        });
    }

    const selectAll = document.getElementById('selectAll');
    if (selectAll) {
        selectAll.addEventListener('change', toggleSelectAll);
    }
}

// =====================================================
// RESIZE FUNCTIONALITY
// =====================================================
function initResize() {
    const resizeHandle = document.getElementById('resizeHandle');
    const tableContainer = document.querySelector('.table-container');

    if (!resizeHandle || !tableContainer) return;

    resizeHandle.addEventListener('mousedown', (e) => {
        isResizing = true;
        resizeStartY = e.clientY;
        resizeStartHeight = tableContainer.offsetHeight;
        document.body.style.cursor = 'ns-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isResizing) return;

        const deltaY = e.clientY - resizeStartY;
        const newHeight = Math.max(100, Math.min(1250, resizeStartHeight + deltaY));
        tableContainer.style.maxHeight = newHeight + 'px';
    });

    document.addEventListener('mouseup', () => {
        if (isResizing) {
            isResizing = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });
}

// =====================================================
// QUEUE PANEL HORIZONTAL RESIZE
// =====================================================
function initQueueResize() {
    const resizeHandle = document.getElementById('queueResizeHandle');
    const rightPanel = document.getElementById('rightPanel');

    if (!resizeHandle || !rightPanel) return;

    resizeHandle.addEventListener('mousedown', (e) => {
        isResizingQueue = true;
        queueResizeStartX = e.clientX;
        queueResizeStartWidth = rightPanel.offsetWidth;
        document.body.style.cursor = 'ew-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isResizingQueue) return;

        // Dragging left increases width, dragging right decreases
        const deltaX = queueResizeStartX - e.clientX;
        const newWidth = Math.max(240, Math.min(600, queueResizeStartWidth + deltaX));
        rightPanel.style.width = newWidth + 'px';

        // Toggle narrow class for responsive stacking
        if (newWidth < 300) {
            rightPanel.classList.add('narrow');
        } else {
            rightPanel.classList.remove('narrow');
        }
    });

    document.addEventListener('mouseup', () => {
        if (isResizingQueue) {
            isResizingQueue = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });
}

// =====================================================
// TOOLTIP POSITIONING (Fixed Position + JS)
// =====================================================
/**
 * Initialize tooltip positioning for info buttons
 * Uses position: fixed and calculates position on hover
 * Call this after dynamically rendering tooltip elements
 */
function initMfrResolutionTooltips() {
    document.querySelectorAll('.mfr-resolution-table .tooltip-wrapper').forEach(wrapper => {
        const btn = wrapper.querySelector('.info-btn');
        const tooltip = wrapper.querySelector('.tooltip');

        if (!btn || !tooltip) return;

        // Remove any existing listeners (avoid duplicates)
        const newBtn = btn.cloneNode(true);
        btn.parentNode.replaceChild(newBtn, btn);

        newBtn.addEventListener('mouseenter', (e) => {
            const rect = newBtn.getBoundingClientRect();
            // Center the 220px tooltip above the button
            tooltip.style.left = (rect.left + rect.width/2 - 110) + 'px';
            tooltip.style.top = (rect.top - tooltip.offsetHeight - 8) + 'px';
            tooltip.classList.add('visible');
        });

        newBtn.addEventListener('mouseleave', () => {
            tooltip.classList.remove('visible');
        });
    });
}

/**
 * Initialize tooltip for the manufacturer mappings button
 * Uses same pattern as mfr resolution tooltips
 */
function initMfrMappingsTooltip() {
    const wrapper = document.querySelector('.mfr-mappings-tooltip-wrapper');
    if (!wrapper) return;

    const btn = wrapper.querySelector('.mfr-mappings-btn');
    const tooltip = wrapper.querySelector('.tooltip');

    if (!btn || !tooltip) return;

    btn.addEventListener('mouseenter', (e) => {
        const rect = btn.getBoundingClientRect();
        // Position tooltip below the button (since it's in the header area)
        tooltip.style.left = (rect.left + rect.width/2 - 110) + 'px';
        tooltip.style.top = (rect.bottom + 8) + 'px';
        tooltip.classList.add('visible');
    });

    btn.addEventListener('mouseleave', () => {
        tooltip.classList.remove('visible');
    });

    // Also init bulk mode tooltip
    const bulkWrapper = document.querySelector('.bulk-mfr-mappings-tooltip-wrapper');
    if (bulkWrapper) {
        const bulkBtnEl = bulkWrapper.querySelector('.mfr-mappings-btn');
        const bulkTooltip = bulkWrapper.querySelector('.tooltip');

        if (bulkBtnEl && bulkTooltip) {
            bulkBtnEl.addEventListener('mouseenter', (e) => {
                const rect = bulkBtnEl.getBoundingClientRect();
                bulkTooltip.style.left = (rect.left + rect.width/2 - 110) + 'px';
                bulkTooltip.style.top = (rect.bottom + 8) + 'px';
                bulkTooltip.classList.add('visible');
            });

            bulkBtnEl.addEventListener('mouseleave', () => {
                bulkTooltip.classList.remove('visible');
            });
        }
    }
}

// =====================================================
// DRAG AND DROP FOR QUEUE
// =====================================================
function initDragAndDrop() {
    const queueItems = document.getElementById('queueItems');
    if (!queueItems) return;

    queueItems.addEventListener('dragstart', handleDragStart);
    queueItems.addEventListener('dragend', handleDragEnd);
    queueItems.addEventListener('dragover', handleDragOver);
    queueItems.addEventListener('drop', handleDrop);
}

function handleDragStart(e) {
    // Handle manufacturer group dragging
    if (e.target.classList.contains('queue-mfr-group')) {
        draggedGroup = e.target;
        e.target.classList.add('dragging');
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', 'group:' + e.target.dataset.manufacturer);
        return;
    }

    if (!e.target.classList.contains('queue-item')) return;

    draggedItem = e.target;
    e.target.classList.add('dragging');
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', e.target.dataset.partNumber);
}

function handleDragEnd(e) {
    if (draggedItem) {
        draggedItem.classList.remove('dragging');
        draggedItem = null;
    }
    if (draggedGroup) {
        draggedGroup.classList.remove('dragging');
        draggedGroup = null;
    }
    document.querySelectorAll('.queue-item, .queue-mfr-group').forEach(item => {
        item.classList.remove('drag-over');
    });
}

function handleDragOver(e) {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';

    const queueItems = document.getElementById('queueItems');

    if (draggedGroup && state.groupByManufacturer) {
        // Handle group reordering
        const afterGroup = getDragAfterGroup(e.clientY);
        const groupWithItems = getGroupElements(draggedGroup.dataset.manufacturer);

        if (afterGroup == null) {
            // Move to end
            groupWithItems.forEach(el => queueItems.appendChild(el));
        } else {
            // Move before the target group
            const beforeEl = afterGroup;
            groupWithItems.forEach(el => queueItems.insertBefore(el, beforeEl));
        }
    } else if (draggedItem) {
        const afterElement = getDragAfterElement(e.clientY);

        if (afterElement == null) {
            queueItems.appendChild(draggedItem);
        } else {
            queueItems.insertBefore(draggedItem, afterElement);
        }
    }
}

function handleDrop(e) {
    e.preventDefault();

    if (state.groupByManufacturer && draggedGroup) {
        // Reorder by manufacturer groups
        reorderByGroups();
    } else {
        // Reorder queue based on new DOM order
        const newOrder = [];
        document.querySelectorAll('.queue-item').forEach(item => {
            const partNumber = item.dataset.partNumber;
            const product = getActiveQueue().find(p => getProductKey(p) === partNumber);
            if (product) {
                newOrder.push(product);
            }
        });

        setActiveQueue(newOrder);
        console.log('[Queue] Reordered:', getActiveQueue().map(p => p.vendorPartNumber));
    }
}

function getDragAfterElement(y) {
    const draggableElements = [...document.querySelectorAll('.queue-item:not(.dragging)')];

    return draggableElements.reduce((closest, child) => {
        const box = child.getBoundingClientRect();
        const offset = y - box.top - box.height / 2;

        if (offset < 0 && offset > closest.offset) {
            return { offset: offset, element: child };
        } else {
            return closest;
        }
    }, { offset: Number.NEGATIVE_INFINITY }).element;
}

function getDragAfterGroup(y) {
    const groupElements = [...document.querySelectorAll('.queue-mfr-group:not(.dragging)')];

    return groupElements.reduce((closest, child) => {
        const box = child.getBoundingClientRect();
        const offset = y - box.top - box.height / 2;

        if (offset < 0 && offset > closest.offset) {
            return { offset: offset, element: child };
        } else {
            return closest;
        }
    }, { offset: Number.NEGATIVE_INFINITY }).element;
}

function getGroupElements(manufacturer) {
    const elements = [];
    const groupHeader = document.querySelector(`.queue-mfr-group[data-manufacturer="${manufacturer}"]`);
    if (groupHeader) {
        elements.push(groupHeader);
        // Get all items after this header until the next header
        let sibling = groupHeader.nextElementSibling;
        while (sibling && !sibling.classList.contains('queue-mfr-group')) {
            elements.push(sibling);
            sibling = sibling.nextElementSibling;
        }
    }
    return elements;
}

function reorderByGroups() {
    // Get the new order of manufacturers from the DOM
    const mfrOrder = [];
    document.querySelectorAll('.queue-mfr-group').forEach(group => {
        mfrOrder.push(group.dataset.manufacturer);
    });

    // Reorder queuedProducts based on manufacturer order
    const newOrder = [];
    mfrOrder.forEach(mfr => {
        getActiveQueue()
            .filter(p => (p.vendorName || p.manufacturer || 'Unknown') === mfr)
            .forEach(p => newOrder.push(p));
    });

    setActiveQueue(newOrder);
    console.log('[Queue] Reordered by groups:', mfrOrder);
}

// =====================================================
// SCROLL-TO-FOCUS HELPER
// =====================================================
function scrollToPanel(el) {
    if (!el) return;
    if (typeof el === 'string') el = document.getElementById(el);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// =====================================================
// RAW API TOGGLE
// =====================================================
function toggleRawApi() {
    state.rawApiVisible = !state.rawApiVisible;
    const container = document.getElementById('rawApiContainer');
    const toggle = document.getElementById('rawApiToggle');

    if (container && toggle) {
        container.style.display = state.rawApiVisible ? 'block' : 'none';
        toggle.classList.toggle('active', state.rawApiVisible);
        if (state.rawApiVisible) scrollToPanel(container);
    }
}

// =====================================================
// GROUP BY MANUFACTURER TOGGLE
// =====================================================
function toggleGroupByManufacturer() {
    const checkbox = document.getElementById('groupByMfr');
    state.groupByManufacturer = checkbox ? checkbox.checked : false;
    renderQueueItems();
}

function setPricingMode(mode) {
    if (state.searchMode === 'bulk') {
        bulkState.pricingMode = mode;
    } else {
        state.pricingMode = mode;
    }
    document.querySelectorAll('#pricingToggle .pricing-toggle-btn').forEach(btn => btn.classList.toggle('active', btn.dataset.price === mode));
    updateQueueUI();
    updateQueueTotals();
}

// =====================================================
// DISTRIBUTOR SELECTION
// =====================================================
function selectDistributor(distributor) {
    if (DISTRIBUTORS[distributor]?.disabled) {
        showStatus(`${DISTRIBUTORS[distributor].name} integration coming soon`, 'info');
        return;
    }

    state.currentDistributor = distributor;

    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.distributor === distributor);
    });

    // Clear product details when switching distributors (queue is preserved)
    hideProductDetails();

    // Show/hide distributor-specific filters
    const cat3Field = document.getElementById('cat3FilterField');
    const skuTypeField = document.getElementById('skuTypeFilterField');

    // Restore the manufacturer selector by default - only Universal Search
    // hides it (it has no manufacturer concept, it's SKU-only across all
    // distributors at once).
    const mfrRow = document.getElementById('mfrRow');
    if (mfrRow) mfrRow.style.display = '';
    const orDividerField = document.getElementById('orDivider');
    if (orDividerField) orDividerField.style.display = '';
    const skuSearchLabel = document.getElementById('skuSearchLabel');
    if (skuSearchLabel) skuSearchLabel.innerHTML = '<span class="field-number">1</span>SKU / Part Number';

    if (distributor === 'universal') {
        // Universal Search: SKU-only, searches every distributor at once -
        // no manufacturer selector, no category/subcategory/media filters.
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        const subCatFieldUniv = document.getElementById('subcategorySelect');
        if (subCatFieldUniv) subCatFieldUniv.closest('.filter-field').style.display = 'none';
        if (mfrRow) mfrRow.style.display = 'none';
        if (orDividerField) orDividerField.style.display = 'none';
        if (skuSearchLabel) skuSearchLabel.innerHTML = '<span class="field-number">1</span>Part Number (searches all distributors)';
        const productsSectionUniv = document.getElementById('productsSection');
        if (productsSectionUniv) productsSectionUniv.style.display = 'none';
    } else if (isTdFamily(distributor)) {
        // TD Synnex / Sony Pro / Sony Consumer: Show cat3, hide SKU type
        // Restore subcategory filter (may have been hidden by ADI)
        const subCatFieldRestore = document.getElementById('subcategorySelect');
        if (subCatFieldRestore) subCatFieldRestore.closest('.filter-field').style.display = '';
        if (cat3Field) cat3Field.style.display = '';
        if (skuTypeField) skuTypeField.style.display = 'none';
        loadTDSynnexManufacturers(distributor);
    } else if (distributor === 'adi') {
        // ADI Global: Hide cat3, hide SKU type, hide subcategory
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        // Hide subcategory filter for ADI
        const subCatField = document.getElementById('subcategorySelect');
        if (subCatField) subCatField.closest('.filter-field').style.display = 'none';
        // Pre-populate manufacturer and category_1 dropdowns
        loadADIManufacturers();
    } else if (distributor === 'vendordirect') {
        // Vendor Direct: Hide cat3, hide SKU type, hide subcategory (flat single category field)
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        const subCatFieldVD = document.getElementById('subcategorySelect');
        if (subCatFieldVD) subCatFieldVD.closest('.filter-field').style.display = 'none';
        loadVendorDirectManufacturers();
    } else if (distributor === 'almo') {
        // Almo: Hide cat3, hide SKU type, hide subcategory (uses category_1 / category_2)
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        const subCatFieldAlmo = document.getElementById('subcategorySelect');
        if (subCatFieldAlmo) subCatFieldAlmo.closest('.filter-field').style.display = 'none';
        loadAlmoManufacturers();
    } else if (distributor === 'teledynamics') {
        // Teledynamics: Hide cat3, hide SKU type, hide subcategory (uses category_1 / category_2)
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        const subCatFieldTd = document.getElementById('subcategorySelect');
        if (subCatFieldTd) subCatFieldTd.closest('.filter-field').style.display = 'none';
        loadTeledynamicsManufacturers();
    } else if (distributor === 'dandh') {
        // D&H: Hide cat3, hide SKU type, hide subcategory (uses category_1 / category_2)
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = 'none';
        const subCatFieldDh = document.getElementById('subcategorySelect');
        if (subCatFieldDh) subCatFieldDh.closest('.filter-field').style.display = 'none';
        loadDandhManufacturers();
    } else {
        // Ingram: Hide cat3, show Media Type filter (DB-driven)
        // Restore subcategory filter (may have been hidden by ADI)
        const subCatFieldRestore = document.getElementById('subcategorySelect');
        if (subCatFieldRestore) subCatFieldRestore.closest('.filter-field').style.display = '';
        if (cat3Field) cat3Field.style.display = 'none';
        if (skuTypeField) skuTypeField.style.display = '';
        // Ingram uses DB media_type codes — update label and reset to dynamic dropdown
        const skuTypeLabel = document.getElementById('skuTypeLabel');
        if (skuTypeLabel) {
            // Update label text without destroying the count badge span
            const countSpan = skuTypeLabel.querySelector('.count-badge');
            if (countSpan) {
                // Preserve the span, just update the text before it
                skuTypeLabel.firstChild.textContent = 'Media Type ';
            } else {
                skuTypeLabel.innerHTML = 'Media Type <span class="count-badge" id="skuTypeCount"></span>';
            }
        }
        const skuTypeSelect = document.getElementById('skuTypeSelect');
        if (skuTypeSelect) skuTypeSelect.innerHTML = '<option value="">-- Any --</option>';
    }

    resetFilters();
    if (state.searchMode === 'bulk') {
        showStatus(`Switched to ${DISTRIBUTORS[distributor].name}. Upload a distributor quote or paste SKUs to be parsed and loaded.`, 'info');
    } else if (distributor === 'universal') {
        showStatus('Enter a part number to search every distributor at once.', 'info');
    } else {
        showStatus(`Switched to ${DISTRIBUTORS[distributor].name}. Search by manufacturer or SKU.`, 'info');
    }

    // Update bulk distributor badges if in bulk mode
    if (state.searchMode === 'bulk') {
        updateBulkDistributorBadges();
        // Re-parse paste content for new distributor's format
        var bulkSkuInput = document.getElementById('bulkPasteArea');
        if (bulkSkuInput && bulkSkuInput.value.trim()) {
            bulkParsePastedSKUs();
        }
        bulkUpdateLoadButtonState();
    }
}

function updateBulkDistributorBadges() {
    const dist = DISTRIBUTORS[state.currentDistributor];
    const name = dist ? dist.name : '';
    const badge = document.getElementById('bulkDistributorBadge');
    if (badge) badge.textContent = name;
}

// =====================================================
// PROXY STATUS CHECK
// =====================================================
async function checkProxyStatus() {
    const indicator = document.getElementById('statusIndicator');
    const statusText = document.getElementById('statusText');

    try {
        const response = await fetch(`${PROXY_BASE}?action=status`);
        const data = await response.json();

        if (data.authenticated) {
            indicator.classList.add('connected');
            statusText.textContent = 'Connected';
            state.isAuthenticated = true;
        } else if (data.configured) {
            statusText.textContent = 'Not authenticated';
            await authenticate();
        } else {
            statusText.textContent = 'Not configured';
            showStatus('Proxy server not configured. Check credentials.', 'error');
        }
    } catch (error) {
        indicator.classList.remove('connected');
        statusText.textContent = 'Offline';
        showStatus('Cannot connect to proxy server.', 'error');
    }
}

async function authenticate() {
    try {
        const response = await fetch(`${PROXY_BASE}?action=auth`);
        const data = await response.json();

        if (data.success) {
            document.getElementById('statusIndicator').classList.add('connected');
            document.getElementById('statusText').textContent = 'Connected';
            state.isAuthenticated = true;
            showStatus('Authentication successful. Search for a manufacturer.', 'success');
        }
    } catch (error) {
        showStatus('Authentication failed: ' + error.message, 'error');
    }
}

// =====================================================
// TD SYNNEX API FUNCTIONS
// =====================================================

// TD Synnex warehouse location mapping for display
const TDSYNNEX_WAREHOUSES = {
    qty_miami_fl: { id: 'MIA', location: 'Miami, FL' },
    qty_tracy_ca: { id: 'TRC', location: 'Tracy, CA' },
    qty_romeoville_il: { id: 'ROM', location: 'Romeoville, IL' },
    qty_southaven_ms: { id: 'SHV', location: 'Southaven, MS' },
    qty_columbus_oh: { id: 'COL', location: 'Columbus, OH' },
    qty_suwanee_ga: { id: 'SUW', location: 'Suwanee, GA' },
    qty_chino_ca: { id: 'CHI', location: 'Chino, CA' },
    qty_swedesboro_nj: { id: 'SWD', location: 'Swedesboro, NJ' },
    qty_south_bend_in: { id: 'SBI', location: 'South Bend, IN' },
    qty_fort_worth_tx: { id: 'FTW', location: 'Fort Worth, TX' },
    qty_fontana_ca: { id: 'FON', location: 'Fontana, CA' }
};

// TD SYNNEX Kit/Standalone formatter
function formatKitStandalone(flag) {
    if (!flag) return '-';
    return flag.toUpperCase() === 'K' ? 'Kit' : 'Standalone';
}

// TD SYNNEX ABC Code formatter
function formatABCCode(code) {
    const defs = {
        'A': 'Active',
        'B': 'Special Order',
        'C': 'EOL',
        'T': 'To Be Discontinued'
    };
    if (!code) return '-';
    return defs[code.toUpperCase()] || code;
}

// Check if TD SYNNEX product is "New" (created within 90 days)
function isTDSynnexNew(createdDate) {
    if (!createdDate) return false;
    const created = new Date(createdDate);
    const ninetyDaysAgo = new Date();
    ninetyDaysAgo.setDate(ninetyDaysAgo.getDate() - 90);
    return created >= ninetyDaysAgo;
}

// Check if TD SYNNEX product is Licensed
function isTDSynnexLicensed(assignedUse, longDescription) {
    const searchTerm = 'licens';
    const assignedMatch = assignedUse && assignedUse.toLowerCase().includes(searchTerm);
    const descMatch = longDescription && longDescription.toLowerCase().includes(searchTerm);
    return assignedMatch || descMatch;
}

// Check if TD SYNNEX product is a Service SKU
function isTDSynnexServiceSku(cat1, cat2) {
    const cat1Lower = (cat1 || '').toLowerCase();
    const cat2Lower = (cat2 || '').toLowerCase();
    return cat1Lower === 'service / support' ||
           cat2Lower.includes('service') ||
           cat2Lower.includes('support');
}

// Format YYMMDD date to MM/DD/YYYY
function formatPromoDate(yymmdd) {
    if (!yymmdd || yymmdd.length !== 6) return yymmdd || 'N/A';
    const yy = yymmdd.substring(0, 2);
    const mm = yymmdd.substring(2, 4);
    const dd = yymmdd.substring(4, 6);
    return `${mm}/${dd}/20${yy}`;
}

// Derive SKU Type from physical dimensions
function deriveSKUType(weight, length, width, height) {
    // If all dimensions are 0 or null, it's Digital
    const allZero = (weight || 0) === 0 &&
                    (length || 0) === 0 &&
                    (width || 0) === 0 &&
                    (height || 0) === 0;
    return allZero ? 'Digital' : 'Physical';
}

// Fetch warehouse availability from TD SYNNEX XML API
async function fetchTDSynnexWarehouseAvailability(synnexSKU, dist = 'tdsynnex') {
    if (!synnexSKU) return { warehouses: [], totalQty: 0, totalOnOrder: 0, status: null };
    try {
        const response = await fetch(
            `${TD_FAMILY[dist].proxy}?action=availability&synnexSKU=${encodeURIComponent(synnexSKU)}`
        );
        const data = await response.json();
        return {
            warehouses: data.warehouses || [],
            totalQty: data.totalQty || 0,
            totalOnOrder: data.totalOnOrder || 0,
            status: data.status || null,
            // Live price/MSRP: Sony Pro / Sony Consumer proxies (XML API version 2.8) return
            // both; tdsynnex-proxy v13+ returns price (MSRP only if TD SYNNEX sends it).
            // null -> the details panel keeps the price-file value.
            price: (typeof data.price === 'number') ? data.price : null,
            msrp: (typeof data.msrp === 'number') ? data.msrp : null,
            error: (!response.ok || data.error) ? (data.error || `HTTP ${response.status}`) : null
        };
    } catch (error) {
        console.error(`[${TD_FAMILY[dist].label}] Warehouse fetch error:`, error);
        return { warehouses: [], totalQty: 0, totalOnOrder: 0, status: null, error: String(error) };
    }
}

async function searchTDSynnexManufacturers(searchTerm, dist = 'tdsynnex') {
    const response = await fetch(
        `${SUPABASE_URL}/rest/v1/rpc/get_${TD_FAMILY[dist].rpc}_manufacturers`,
        {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify({ search_term: searchTerm, result_limit: 100 })
        }
    );
    const data = await response.json();
    return (data || []).map(m => m.manufacturer_name);
}

async function loadIngramManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_ingram_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({ p_search: null })
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        currentMfrList = data.map(r => r.manufacturer).filter(Boolean).sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        // Reset trigger to placeholder
        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[Ingram] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

async function loadADIManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_adi_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        currentMfrList = data.map(r => r.manufacturer).filter(Boolean).sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        // Reset trigger to placeholder
        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[ADI] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

async function loadTDSynnexManufacturers(dist = 'tdsynnex') {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_${TD_FAMILY[dist].rpc}_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        // The user switched tabs while this was loading - don't overwrite the
        // newer tab's manufacturer list with this one.
        if (state.currentDistributor !== dist) return;
        currentMfrList = data.map(r => r.manufacturer_name).filter(Boolean).sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        // Reset trigger to placeholder
        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error(`[${TD_FAMILY[dist].label}] Failed to load manufacturers:`, error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

// =====================================================
// CUSTOM MANUFACTURER DROPDOWN
// =====================================================
function toggleMfrDropdown() {
    const dropdown = document.getElementById('mfrDropdown');
    if (dropdown && dropdown.classList.contains('open')) {
        closeMfrDropdown(true);
    } else {
        openMfrDropdown();
    }
}

function openMfrDropdown() {
    const dropdown = document.getElementById('mfrDropdown');
    const panel = document.getElementById('mfrDropdownPanel');
    const search = document.getElementById('mfrDropdownSearch');
    if (!dropdown || !panel) return;

    dropdown.classList.add('open');
    panel.style.display = '';
    renderMfrDropdownOptions('');

    if (search) {
        search.value = '';
        setTimeout(() => search.focus(), 0);
    }
}

function closeMfrDropdown(clearSearch) {
    const dropdown = document.getElementById('mfrDropdown');
    const panel = document.getElementById('mfrDropdownPanel');
    const search = document.getElementById('mfrDropdownSearch');
    if (!dropdown || !panel) return;

    dropdown.classList.remove('open');
    panel.style.display = 'none';

    if (clearSearch && search) {
        search.value = '';
    }
}

function renderMfrDropdownOptions(filter) {
    const list = document.getElementById('mfrDropdownList');
    if (!list) return;

    const filterLower = (filter || '').toLowerCase();
    const filtered = filterLower
        ? currentMfrList.filter(m => m.toLowerCase().includes(filterLower))
        : currentMfrList;

    if (filtered.length === 0) {
        list.innerHTML = '<div class="mfr-dropdown-empty">' +
            (currentMfrList.length === 0 ? 'No manufacturers loaded' : 'No matches found') +
            '</div>';
        return;
    }

    list.innerHTML = filtered.map(m => {
        const isSelected = m === state.manufacturer;
        const escaped = m.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
        return '<div class="mfr-dropdown-option' + (isSelected ? ' selected' : '') + '" data-value="' + escaped + '" title="' + escaped + '">' + escaped + '</div>';
    }).join('');
}

function selectMfrOption(value) {
    state.manufacturer = value;

    // Update trigger text
    const triggerText = document.getElementById('mfrDropdownText');
    if (triggerText) {
        triggerText.textContent = value || '-- Select Manufacturer --';
        triggerText.classList.toggle('placeholder', !value);
    }

    closeMfrDropdown(true);
    onManufacturerSelect();
}

// Lazy API verification for Ingram manufacturers
// Silently verifies unverified manufacturer names against Ingram catalog API
// Fire-and-forget — never blocks UI or shows errors to user
async function verifyIngramManufacturers(products) {
    try {
        // Only process Ingram products
        const ingramProducts = products.filter(p => p._source === 'ingram');
        if (ingramProducts.length === 0) return;

        // Extract unique manufacturer names, skip already-verified this session
        const manufacturers = [...new Set(ingramProducts.map(p => p.vendorName).filter(Boolean))];
        const unchecked = manufacturers.filter(m => !state.verifiedIngramMfrs.has(m));
        if (unchecked.length === 0) return;

        // Ask Supabase which of these are actually unverified in DB
        const unverifiedResp = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_unverified_ingram_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({ p_manufacturers: unchecked })
            }
        );
        if (!unverifiedResp.ok) return;
        const unverifiedList = await unverifiedResp.json();
        const unverifiedNames = new Set((unverifiedList || []).map(r => r.manufacturer));

        // Mark all checked manufacturers as verified this session (even if already verified in DB)
        unchecked.forEach(m => state.verifiedIngramMfrs.add(m));

        if (unverifiedNames.size === 0) return;

        // For each unverified manufacturer, pick first product with a VPN and verify via API
        for (const mfrName of unverifiedNames) {
            try {
                const sample = ingramProducts.find(p => p.vendorName === mfrName && p.vendorPartNumber);
                if (!sample) continue;

                // Call Ingram catalog API with VPN as keyword (productsWithPricing allows keyword-only, no vendor required)
                const skuResp = await fetch(
                    `${PROXY_BASE}?action=productsWithPricing&keyword=${encodeURIComponent(sample.vendorPartNumber)}`,
                    { headers: { 'Accept': 'application/json' } }
                );
                if (!skuResp.ok) continue;
                const skuData = await skuResp.json();

                // Find matching product in API response by VPN
                const apiProducts = skuData.products || [];
                const match = apiProducts.find(p =>
                    (p.vendorPartNumber || '').toUpperCase() === sample.vendorPartNumber.toUpperCase()
                );
                if (!match || !match.vendorName) continue;

                const apiMfrName = match.vendorName.trim();
                if (!apiMfrName) continue;

                // Update DB: set api_verified=true, update manufacturer name if different
                await fetch(
                    `${SUPABASE_URL}/rest/v1/rpc/verify_ingram_manufacturer`,
                    {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json',
                            'apikey': SUPABASE_ANON_KEY,
                            'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                        },
                        body: JSON.stringify({
                            p_manufacturer: mfrName,
                            p_api_manufacturer_name: apiMfrName
                        })
                    }
                );
                console.log(`[Ingram Verify] ${mfrName} → ${apiMfrName} (${mfrName === apiMfrName ? 'confirmed' : 'updated'})`);
            } catch (e) {
                // Silent failure per manufacturer — don't stop verifying others
                console.warn(`[Ingram Verify] Failed for ${mfrName}:`, e.message);
            }
        }
    } catch (e) {
        // Silent failure — verification is best-effort
        console.warn('[Ingram Verify] Verification failed:', e.message);
    }
}

async function loadTDSynnexCategories(manufacturer, cat1 = null, cat2 = null, dist = 'tdsynnex') {
    // Determine which level RPC to call based on params
    const prefix = TD_FAMILY[dist].rpc;
    let rpcName, body, descField;
    if (!cat1) {
        rpcName = `get_${prefix}_categories_level1`;
        body = { p_manufacturer: manufacturer };
        descField = 'cat_description_1';
    } else if (!cat2) {
        rpcName = `get_${prefix}_categories_level2`;
        body = { p_manufacturer: manufacturer, p_cat1: cat1 };
        descField = 'cat_description_2';
    } else {
        rpcName = `get_${prefix}_categories_level3`;
        body = { p_manufacturer: manufacturer, p_cat1: cat1, p_cat2: cat2 };
        descField = 'cat_description_3';
    }

    const response = await fetch(
        `${SUPABASE_URL}/rest/v1/rpc/${rpcName}`,
        {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify(body)
        }
    );
    const data = await response.json();
    return (data || []).map(c => ({ name: c[descField], count: c.product_count }));
}

async function searchTDSynnexProducts(manufacturer, options = {}, dist = 'tdsynnex') {
    const { search = '', cat1 = '', cat2 = '', cat3 = '', limit = PAGE_SIZE, offset = 0 } = options;
    const prefix = TD_FAMILY[dist].rpc;

    // Build RPC params — use the overload matching the category depth
    const countBody = {
        p_manufacturer: manufacturer,
        p_search: search || null
    };
    if (cat1) countBody.p_cat1 = cat1;
    if (cat2) countBody.p_cat2 = cat2;
    if (cat3) countBody.p_cat3 = cat3;

    // Products body adds pagination params
    const rpcBody = { ...countBody, p_limit: limit, p_offset: offset };

    // Fetch products and count in parallel
    const [productsResponse, countResponse] = await Promise.all([
        fetch(`${SUPABASE_URL}/rest/v1/rpc/search_${prefix}_products`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify(rpcBody)
        }),
        fetch(`${SUPABASE_URL}/rest/v1/rpc/search_${prefix}_products_count`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify(countBody)
        })
    ]);

    const products = await productsResponse.json();
    const totalCount = await countResponse.json();

    if (Array.isArray(products)) {
        return {
            products: products.map(p => mapTDSynnexProduct(p, dist)),
            totalCount: totalCount || 0,
            pagination: {
                page: Math.floor(offset / limit) + 1,
                pageSize: limit,
                totalPages: Math.ceil((totalCount || 0) / limit),
                totalRecords: totalCount || 0
            }
        };
    }
    return { products: [], totalCount: 0, pagination: null };
}

// Map TD Synnex product to widget's expected format (matching Ingram structure)
function mapTDSynnexProduct(product, dist = 'tdsynnex') {
    // Derive SKU Type from physical dimensions
    const skuType = deriveSKUType(
        product.ship_weight,
        product.length,
        product.width,
        product.height
    );

    return {
        // Core identifiers
        vendorPartNumber: product.manufacturer_part_number,
        ingramPartNumber: product.manufacturer_part_number, // Use MPN for display consistency
        distributorPartNumber: product.td_synnex_sku,
        tdSynnexSkuNumber: product.td_synnex_sku_number, // Numeric SKU for API calls (Field 5)

        // Product info
        description: product.part_description,
        vendorName: product.manufacturer_name,
        category: product.cat_description_1,
        subCategory: product.cat_description_2,
        cat3: product.cat_description_3,

        // Description sent to Zoho. TD Synnex's feed leaves its long-description
        // fields (50-52) blank on every row, so part_description is the only text.
        extraDescription: product.part_description || product.long_description || product.long_description_1 || '',

        // Pricing (TD Synnex has msrp directly)
        retailPrice: product.msrp,
        unitCost: product.unit_cost,
        contractPrice: product.contract_price,
        pricingData: {
            pricing: {
                retailPrice: product.msrp,
                customerPrice: product.contract_price || product.unit_cost
            },
            availability: buildTDSynnexAvailability(product)
        },

        // Flags and derived fields
        productType: product.kit_standalone_flag || '',
        kitStandaloneFlag: product.kit_standalone_flag,
        type: skuType === 'Digital' ? 'TS::digital' : 'TS::physical',
        skuType: skuType,
        abcCode: product.abc_code,
        skuAttributes: product.sku_attributes,
        replacementSku: product.replacement_sku,

        // Derived boolean flags
        isLicensed: isTDSynnexLicensed(product.td_assigned_use, product.long_description),
        isServiceSku: isTDSynnexServiceSku(product.cat_description_1, product.cat_description_2),
        isNew: isTDSynnexNew(product.sku_created_date),
        isDigital: skuType === 'Digital',
        isDiscontinued: product.abc_code === 'C' || product.abc_code === 'T',

        // Physical dimensions (for reference)
        shipWeight: product.ship_weight,
        length: product.length,
        width: product.width,
        height: product.height,

        // Additional data
        upcCode: product.upc_code,
        commodityName: product.commodity_name,
        lastUpdated: product.last_updated,
        skuCreatedDate: product.sku_created_date,
        tdAssignedUse: product.td_assigned_use,

        // Promo info
        promoFlag: product.promo_flag,
        promoComment: product.promo_comment,
        promoExpiration: product.promo_expiration,
        etaDate: product.eta_date,

        // Source marker ('tdsynnex', 'sonypro' or 'sonyconsumer')
        _source: dist,
        _rawProduct: product
    };
}

// Vendor Direct stores one text column per product, so most sheets only give
// us a description, and those products are named by their part number. This
// lists the manufacturers whose stored row already holds the sheet's real
// product name, and where: Extron's model is kept in secondary_code; AtlasIED,
// Listen and Snap One keep their name/title column in part_description;
// Dbtechnologies stores "PRODUCT - DESCRIPTION" there, so its name is the part
// before the first " - ". A newly onboarded manufacturer whose sheet has a real
// name column needs an entry here; without one it is named by its part number.
const VD_PRODUCT_NAME_SOURCE = {
    'extron':              { field: 'secondary_code' },
    'biamp systems':       { field: 'secondary_code' },
    // Chauvet sheets' "Item Name" (e.g. "Maverick Force 2 BeamWash") and
    // Draper's Description ("Premier, 100", NTSC, Matt White XT1000VB").
    'chauvet dj':          { field: 'part_description' },
    'chauvet professional': { field: 'part_description' },
    'iluminarc':           { field: 'part_description' },
    'chamsys':             { field: 'part_description' },
    'lyntec':              { field: 'part_description' },
    'kino flo':            { field: 'part_description' },
    'litegear':            { field: 'part_description' },
    'draper':              { field: 'part_description' },
    // Sonance's first column is the product name ("PS-C85RT BLACK"), unique on
    // every row; its part number is a bare 5-digit code.
    'sonance':             { field: 'part_description' },
    'atlasied':            { field: 'part_description' },
    'listen technologies': { field: 'part_description' },
    'dbtechnologies':      { field: 'part_description', beforeDash: true }
};
// Snap One's 24 brands: "SKU Name" is stored in part_description.
const VD_SNAP_ONE_SHEET = /^SnapOnePriceList/i;

function vendorDirectProductName(row) {
    const mpn = String(row.manufacturer_part_number || '').trim();
    let src = VD_PRODUCT_NAME_SOURCE[String(row.manufacturer || '').toLowerCase()];
    if (!src && VD_SNAP_ONE_SHEET.test(String(row.source_sheet || ''))) src = { field: 'part_description' };
    let name = src ? String(row[src.field] || '').trim() : '';
    if (name && src.beforeDash) name = name.split(' - ')[0].trim();
    // Zoho's Product Name holds 255 characters; the text still goes in Description.
    if (name.length > 255) name = '';
    return name || mpn;
}

// Product Name sent to Zoho (and shown in the details panel). ADI and Vendor
// Direct have no separate name field. ADI's name is its own item number (the
// ADI SKU: filled and unique on every row, unlike the part number). Vendor
// Direct's comes from vendorDirectProductName (arrives as product.productName).
// The description always goes in Description. Other distributors keep their
// description as the name.
function quoteProductName(product) {
    if (product._source === 'vendordirect') {
        return product.productName || product.vendorPartNumber || product.description || '';
    }
    if (product._source === 'adi') {
        return product.adiSku || product.distributorPartNumber || product.vendorPartNumber || product.description || '';
    }
    return product.description || '';
}

function mapADIGlobalProduct(row) {
    return {
        // Core identifiers — MPN is product_code_mpn, VPN/SKU is item
        vendorPartNumber: row.product_code_mpn || '',
        ingramPartNumber: row.product_code_mpn || '', // Use MPN for display consistency
        distributorPartNumber: row.item || '',
        adiSku: row.item || '',

        // Product info
        description: row.item_desc || '',
        vendorName: row.manufacturer || '',
        category: row.category_1 || '',
        category2: row.category_2 || '',

        // Extended description — use vendor_part_desc if available
        extraDescription: row.vendor_part_desc || row.item_desc || '',

        // Pricing — ADI has current_price (reseller) and msrp
        retailPrice: row.msrp ? parseFloat(row.msrp) : null,
        pricingData: {
            _dbSource: true,
            pricing: {
                retailPrice: row.msrp ? parseFloat(row.msrp) : null,
                customerPrice: row.current_price ? parseFloat(row.current_price) : null
            }
        },
        resellerPrice: row.current_price ? parseFloat(row.current_price) : null,

        // UPC
        upcCode: row.upc_number || '',

        // Source marker
        _source: 'adi',
        _rawProduct: row
    };
}

async function loadTeledynamicsManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_teledynamics_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        currentMfrList = data.map(r => r.manufacturer).filter(Boolean).sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[Teledynamics] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

async function loadDandhManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_dandh_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        currentMfrList = data.map(r => r.manufacturer).filter(Boolean).sort(compareNamesCaseInsensitive);

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[D&H] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

// D&H item file row -> widget product. The manufacturer part number (mpn) is
// the Vendor Part, the D&H item number is the distributor SKU (used for the
// live price & stock lookup and as Zoho's D&H SKU).
function mapDandhProduct(row) {
    const num = v => (v === null || v === undefined || v === '') ? null : parseFloat(v);
    const cost = num(row.unit_cost);
    const msrp = num(row.unit_price);
    const qty = row.quantity_in_stock;
    return {
        vendorPartNumber: row.mpn || row.dandh_item_number || '',
        ingramPartNumber: row.mpn || row.dandh_item_number || '',
        distributorPartNumber: row.dandh_item_number || '',
        dandhItemNumber: row.dandh_item_number || '',

        description: row.product_name || row.description || '',
        vendorName: row.manufacturer || '',
        category: row.category_1 || '',
        category2: row.category_2 || '',

        extraDescription: row.description || '',

        retailPrice: msrp,
        pricingData: {
            _dbSource: true,
            pricing: { retailPrice: msrp, customerPrice: cost },
            availability: {
                available: Number(qty) > 0,
                totalAvailability: qty ?? null,
                availabilityByWarehouse: []
            }
        },
        resellerPrice: cost,
        mapPrice: num(row.map_price),
        rebateAmount: num(row.rebate_amount),
        rebateEndDate: row.rebate_end_date || null,

        upcCode: row.upc || '',

        _source: 'dandh',
        _rawProduct: row
    };
}

async function loadAlmoManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_almo_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        currentMfrList = data.map(r => r.manufacturer).filter(Boolean).sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[Almo] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

async function loadVendorDirectManufacturers() {
    const countEl = document.getElementById('mfrCount');
    try {
        const response = await fetch(
            `${SUPABASE_URL}/rest/v1/rpc/get_vendor_direct_manufacturers`,
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({})
            }
        );
        if (!response.ok) throw new Error(`Failed: ${response.status}`);
        const data = await response.json();
        let vdList = data.map(r => r.manufacturer).filter(Boolean);

        // Apply the admin manufacturer filter: only show 'included' manufacturers.
        // Non-destructive — all VD products stay in the DB; this only limits the
        // dropdown. If the filter can't be read, fall back to showing everything.
        try {
            const fRes = await fetch(`${GITHUB_PROXY_BASE}?action=get-filters&distributor=vendordirect`);
            if (fRes.ok) {
                const fData = await fRes.json();
                if (fData && Array.isArray(fData.active_manufacturers)) {
                    const activeSet = new Set(fData.active_manufacturers.map(m => String(m).toLowerCase()));
                    vdList = vdList.filter(m => activeSet.has(m.toLowerCase()));
                }
            }
        } catch (e) {
            console.warn('[VendorDirect] filter fetch failed, showing all manufacturers:', e);
        }

        currentMfrList = vdList.sort();

        renderMfrDropdownOptions('');
        if (countEl) countEl.textContent = `(${currentMfrList.length})`;

        // Reset trigger to placeholder
        const triggerText = document.getElementById('mfrDropdownText');
        if (triggerText) {
            triggerText.textContent = '-- Select Manufacturer --';
            triggerText.classList.add('placeholder');
        }
    } catch (error) {
        console.error('[VendorDirect] Failed to load manufacturers:', error);
        currentMfrList = [];
        renderMfrDropdownOptions('');
    }
}

function mapTeledynamicsProduct(row) {
    return {
        vendorPartNumber: row.teledynamics_pn || '',
        ingramPartNumber: row.teledynamics_pn || '',
        distributorPartNumber: row.teledynamics_pn || '',
        teledynamicsPn: row.teledynamics_pn || '',

        description: row.product_name || row.description || '',
        vendorName: row.manufacturer || '',
        category: row.category_1 || '',
        category2: row.category_2 || '',

        extraDescription: row.description || '',

        retailPrice: row.unit_price ? parseFloat(row.unit_price) : null,
        pricingData: {
            _dbSource: true,
            pricing: {
                retailPrice: row.unit_price ? parseFloat(row.unit_price) : null,
                customerPrice: row.unit_cost ? parseFloat(row.unit_cost) : null
            }
        },
        resellerPrice: row.unit_cost ? parseFloat(row.unit_cost) : null,

        upcCode: row.upc || '',

        _source: 'teledynamics',
        _rawProduct: row
    };
}

// =====================================================
// TELEDYNAMICS LIVE PRICING (quotes + Bulk Mode)
// =====================================================
// Teledynamics' API returns live cost/MSRP for many part numbers in one call
// (teledynamics-proxy ?action=prices, max 200). These overwrite the nightly
// import's prices on queue items and Bulk Mode rows so quotes go to Zoho with
// today's price. Prices the user brought in from an uploaded distributor
// quote (_fileResellerPrice / _fileMsrp) are left alone. If the proxy or
// Teledynamics doesn't answer, the nightly prices simply stay.
const TELEDYNAMICS_LIVE_BATCH = 100;

function teledynamicsPartNumber(p) {
    return String(p.teledynamicsPn || (p._source === 'teledynamics' ? (p.vpn || p.distributorPartNumber) : '') || '').trim();
}

async function fetchTeledynamicsLivePrices(partNumbers) {
    const unique = [...new Set(partNumbers.filter(Boolean))].filter(pn => !pn.includes(','));
    const live = new Map();
    for (let i = 0; i < unique.length; i += TELEDYNAMICS_LIVE_BATCH) {
        const chunk = unique.slice(i, i + TELEDYNAMICS_LIVE_BATCH);
        const res = await fetch(`${TELEDYNAMICS_PROXY_BASE}?action=prices&partNumbers=${encodeURIComponent(chunk.join(','))}`);
        const data = await res.json().catch(() => ({}));
        if (!res.ok || data.error) throw new Error(data.error || `HTTP ${res.status}`);
        (data.results || []).forEach(r => {
            if (r && r.partNumber && r.price !== null && r.price !== undefined) {
                live.set(String(r.partNumber).toUpperCase(), r);
            }
        });
    }
    return live;
}

// Updates the Teledynamics products in the list in place. Skips ones priced
// live within maxAgeMs. Returns { updated, missing, failed }.
async function applyTeledynamicsLivePrices(products, maxAgeMs = 0) {
    const now = Date.now();
    const todo = (products || []).filter(p => p && p._source === 'teledynamics' && teledynamicsPartNumber(p)
        && !(p._tdLiveAt && now - p._tdLiveAt < maxAgeMs));
    if (todo.length === 0) return { updated: 0, missing: 0, failed: false };

    let live;
    try {
        live = await fetchTeledynamicsLivePrices(todo.map(teledynamicsPartNumber));
    } catch (err) {
        console.warn('[Teledynamics] Live prices unavailable, keeping nightly prices:', err);
        return { updated: 0, missing: 0, failed: true };
    }

    let updated = 0, missing = 0;
    todo.forEach(p => {
        const l = live.get(teledynamicsPartNumber(p).toUpperCase());
        if (!l) { missing++; return; }
        const pricing = { ...(p.pricingData?.pricing || {}) };
        if (!p._fileResellerPrice) {
            p.resellerPrice = l.price;
            pricing.customerPrice = l.price;
        }
        if (l.msrp !== null && l.msrp !== undefined && l.msrp > 0) {
            if (p._fileMsrp === null || p._fileMsrp === undefined) {
                pricing.retailPrice = l.msrp;
                p.retailPrice = l.msrp;
                if ('msrp' in p) p.msrp = l.msrp;
            } else {
                p._dbMsrp = l.msrp;   // Bulk Mode MSRP comparison: "current" = live
            }
        }
        p.pricingData = { ...(p.pricingData || {}), pricing };
        p._tdLive = l;
        p._tdLiveAt = now;
        updated++;
    });
    if (missing) console.warn(`[Teledynamics] ${missing} part number(s) not returned live, keeping nightly prices`);
    return { updated, missing, failed: false };
}

function mapAlmoProduct(row) {
    return {
        vendorPartNumber: row.almo_sku || '',
        ingramPartNumber: row.almo_sku || '',
        distributorPartNumber: row.almo_sku || '',
        almoSku: row.almo_sku || '',

        description: row.product_name || row.description || '',
        vendorName: row.manufacturer || '',
        category: row.category_1 || '',
        category2: row.category_2 || '',

        extraDescription: row.description || '',

        retailPrice: row.unit_price ? parseFloat(row.unit_price) : null,
        pricingData: {
            _dbSource: true,
            pricing: {
                retailPrice: row.unit_price ? parseFloat(row.unit_price) : null,
                customerPrice: row.unit_cost ? parseFloat(row.unit_cost) : null
            }
        },
        resellerPrice: row.unit_cost ? parseFloat(row.unit_cost) : null,

        upcCode: row.upc || '',

        _source: 'almo',
        _rawProduct: row
    };
}

function mapVendorDirectProduct(row) {
    return {
        // Core identifiers — MPN is the sole identifier for Vendor Direct
        vendorPartNumber: row.manufacturer_part_number || '',
        ingramPartNumber: row.manufacturer_part_number || '',
        distributorPartNumber: row.manufacturer_part_number || '',

        // Product info
        description: row.part_description || '',
        productName: vendorDirectProductName(row),
        vendorName: row.manufacturer || '',
        category: row.category || '',
        category2: '',

        extraDescription: row.part_description || '',

        // Pricing — dealer_price is the reseller/customer price
        retailPrice: row.msrp ? parseFloat(row.msrp) : null,
        pricingData: {
            _dbSource: true,
            pricing: {
                retailPrice: row.msrp ? parseFloat(row.msrp) : null,
                customerPrice: row.dealer_price ? parseFloat(row.dealer_price) : null
            }
        },
        resellerPrice: row.dealer_price ? parseFloat(row.dealer_price) : null,

        // UPC
        upcCode: row.upc_code || '',

        // Source marker
        _source: 'vendordirect',
        _rawProduct: row
    };
}

// Build availability data in Ingram-compatible format
function buildTDSynnexAvailability(product) {
    const qtyTotal = product.qty_total ?? 0;
    const isVirtual = qtyTotal === 9999;

    // Build warehouse breakdown
    const availabilityByWarehouse = [];
    for (const [field, info] of Object.entries(TDSYNNEX_WAREHOUSES)) {
        const qty = product[field];
        if (qty !== null && qty !== undefined && qty > 0) {
            availabilityByWarehouse.push({
                warehouseId: info.id,
                location: info.location,
                quantityAvailable: qty,
                quantityBackordered: 0
            });
        }
    }

    return {
        available: qtyTotal > 0,
        totalAvailability: isVirtual ? 'Unlimited' : qtyTotal,
        availabilityByWarehouse: availabilityByWarehouse,
        isVirtual: isVirtual
    };
}

// =====================================================
// =====================================================
// MANUFACTURER SEARCH
// =====================================================
function debounceManufacturerSearch() {
    clearTimeout(searchTimeout);
    searchTimeout = setTimeout(searchManufacturers, 300);
}

async function searchManufacturers() {
    if (state.currentDistributor === 'ingram') return;
    const searchTerm = document.getElementById('manufacturerSearch').value.trim();
    const select = document.getElementById('manufacturerSelect');

    if (searchTerm.length < 2) {
        select.innerHTML = '<option value="">Type 2+ characters to search...</option>';
        document.getElementById('mfrCount').textContent = '';
        return;
    }

    showStatus(`Searching manufacturers matching "${searchTerm}"...`, 'loading');

    try {
        let manufacturers = [];

        if (isTdFamily(state.currentDistributor)) {
            // TD Synnex / Sony: that distributor's manufacturer RPC
            manufacturers = await searchTDSynnexManufacturers(searchTerm, state.currentDistributor);
        } else {
            // Ingram: Query Supabase DB (normalized manufacturer names)
            const response = await fetch(
                `${SUPABASE_URL}/rest/v1/rpc/get_ingram_manufacturers`,
                {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({ p_search: searchTerm })
                }
            );
            const data = await response.json();
            manufacturers = (data || []).map(row => row.manufacturer);
        }

        select.innerHTML = '<option value="">-- Select a manufacturer --</option>';

        if (manufacturers.length > 0) {
            manufacturers.forEach(mfr => {
                const option = document.createElement('option');
                option.value = mfr;
                option.textContent = mfr;
                select.appendChild(option);
            });
            document.getElementById('mfrCount').textContent = `(${manufacturers.length})`;
            showStatus(`Found ${manufacturers.length} manufacturers`, 'success');
        } else {
            select.innerHTML = '<option value="">No manufacturers found</option>';
            document.getElementById('mfrCount').textContent = '(0)';
            showStatus('No manufacturers found. Try a different search term.', 'info');
        }
    } catch (error) {
        showStatus('Error searching: ' + error.message, 'error');
    }
}

// =====================================================
// SKU-FIRST SEARCH FUNCTIONS
// =====================================================

/**
 * Handle the Load Products button click
 * Determines whether to use manufacturer-first or SKU-first flow
 */
function handleLoadProducts() {
    const skuValue = document.getElementById('skuSearch')?.value.trim() || '';

    if (state.currentDistributor === 'universal') {
        if (skuValue.length >= 2) {
            handleUniversalSearch(skuValue);
        } else {
            showStatus('Enter at least 2 characters to search all distributors', 'error');
        }
    } else if (state.manufacturer) {
        // Manufacturer is selected - use normal flow
        loadProducts(1);
    } else if (skuValue.length >= 2) {
        // No manufacturer but have SKU - use SKU-first flow
        lookupManufacturersFromSKU(skuValue);
    } else {
        // Neither manufacturer nor valid SKU
        showStatus('Please select a manufacturer or enter at least 2 characters for SKU search', 'error');
    }
}

/**
 * Look up manufacturers that have products matching the SKU pattern
 * @param {string} skuPattern - The SKU/part number pattern to search for
 */
// Per-distributor table + columns to match a SKU pattern against, for the
// "search by SKU before picking a manufacturer" flow below. Keep this in
// sync with the search columns each search_<dist>_products RPC itself uses -
// this used to be hardcoded to Ingram's table for every non-TD-Synnex
// distributor, which silently broke SKU-first search for ADI/Almo/Vendor
// Direct/Teledynamics (it was querying the wrong table entirely).
// Note: also reused by Universal Search (searchAllDistributorsForSKU below)
// to fan a single part-number query out across every distributor's table.
// The tdsynnex entry here is inert for lookupManufacturersFromSKU (which
// special-cases tdsynnex via RPC above) but is used by Universal Search.
const SKU_LOOKUP_TABLES = {
    ingram: { table: 'zoho_ingram_products', columns: ['vendor_part_number', 'ingram_part_number'] },
    tdsynnex: { table: 'zoho_tdsynnex_products', columns: ['manufacturer_part_number', 'td_synnex_sku'] },
    sonypro: { table: 'zoho_sonypro_products', columns: ['manufacturer_part_number', 'td_synnex_sku'] },
    sonyconsumer: { table: 'zoho_sonyconsumer_products', columns: ['manufacturer_part_number', 'td_synnex_sku'] },
    adi: { table: 'adi_products', columns: ['item', 'product_code_mpn'] },
    almo: { table: 'almo_products', columns: ['almo_sku', 'mpn'] },
    vendordirect: { table: 'vendor_direct_products', columns: ['manufacturer_part_number', 'secondary_code'] },
    teledynamics: { table: 'teledynamics_products', columns: ['teledynamics_pn'] },
    dandh: { table: 'zoho_dandh_products', columns: ['dandh_item_number', 'mpn'] }
};

// =====================================================
// PRICE SHEET SYNC DATE (shown under the "Price Sheet" badge in details)
// =====================================================
// Columns holding when a row was last imported from the price sheet, in
// order of preference, plus the column that matches distributorPartNumber.
const PRICE_SHEET_DATE_COLUMNS = {
    ingram: { key: 'ingram_part_number', dates: ['updated_at'] },
    tdsynnex: { key: 'td_synnex_sku', dates: ['last_updated'] },
    sonypro: { key: 'td_synnex_sku', dates: ['last_updated'] },
    sonyconsumer: { key: 'td_synnex_sku', dates: ['last_updated'] },
    adi: { key: 'item', dates: ['updated_at'] },
    almo: { key: 'almo_sku', dates: ['almo_last_sync_date', 'updated_at'] },
    vendordirect: { key: 'manufacturer_part_number', dates: ['updated_at'] },
    teledynamics: { key: 'teledynamics_pn', dates: ['teledynamics_last_sync_date', 'updated_at'] },
    dandh: { key: 'dandh_item_number', dates: ['dandh_last_sync_date', 'updated_at'] }
};

/**
 * Resolve the price sheet sync date for a product. Uses the search row when it
 * already carries a date column, otherwise looks the row up in its table.
 */
async function fetchPriceSheetDate(product) {
    const source = product._source || 'ingram';
    const cfg = PRICE_SHEET_DATE_COLUMNS[source];
    const table = SKU_LOOKUP_TABLES[source]?.table;
    if (!cfg || !table) return null;

    const raw = product._rawProduct || {};
    for (const col of cfg.dates) {
        if (raw[col]) return raw[col];
    }

    const keyValue = source === 'ingram' ? product.ingramPartNumber : product.distributorPartNumber;
    if (!keyValue) return null;
    const url = `${SUPABASE_URL}/rest/v1/${table}?select=${cfg.dates.join(',')}` +
        `&${cfg.key}=eq.${encodeURIComponent(keyValue)}&order=${cfg.dates[cfg.dates.length - 1]}.desc.nullslast&limit=1`;
    try {
        const res = await fetch(url, {
            headers: {
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            }
        });
        if (!res.ok) return null;
        const rows = await res.json();
        const row = rows?.[0] || {};
        for (const col of cfg.dates) {
            if (row[col]) return row[col];
        }
    } catch (err) {
        console.error('[Details] Error fetching price sheet date:', err);
    }
    return null;
}

/**
 * Format a price sheet date as "Sep 23, 2026". Date-only values (YYYY-MM-DD)
 * are read as local dates so they don't shift a day across time zones.
 */
function formatPriceSheetDate(value) {
    const dateOnly = /^\d{4}-\d{2}-\d{2}$/.test(value);
    const d = dateOnly ? new Date(`${value}T00:00:00`) : new Date(value);
    if (isNaN(d.getTime())) return null;
    return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
}

// =====================================================
// UNIVERSAL SEARCH (search every distributor by part number at once)
// =====================================================

const UNIVERSAL_SEARCH_ROWS_PER_DISTRIBUTOR = 25;

// Ingram has no dedicated map<Distributor>Product function (its mapping is
// inline inside loadProducts) - build the same shape here so Universal
// Search results are consistent with every other distributor's.
function mapIngramRowForUniversalSearch(row) {
    return {
        vendorPartNumber: row.vendor_part_number || '',
        ingramPartNumber: row.ingram_part_number || '',
        distributorPartNumber: row.ingram_part_number || '',
        description: row.description_line_1 || '',
        extraDescription: [row.description_line_1, row.description_line_2].filter(Boolean).join(' '),
        vendorName: row.manufacturer || row.vendor_name || '',
        category: row.level_1_name || '',
        subCategory: row.level_2_name || '',
        retailPrice: row.retail_price ? parseFloat(row.retail_price) : null,
        pricingData: {
            _dbSource: true,
            pricing: {
                retailPrice: row.retail_price ? parseFloat(row.retail_price) : null,
                customerPrice: row.customer_price ? parseFloat(row.customer_price) : null
            }
        },
        resellerPrice: row.customer_price ? parseFloat(row.customer_price) : null,
        upcCode: row.upc_code || '',
        productType: row.im_product_type || '',
        _source: 'ingram',
        _rawProduct: row
    };
}

function mapUniversalRow(distributor, row) {
    switch (distributor) {
        case 'tdsynnex':
        case 'sonypro':
        case 'sonyconsumer':
            return mapTDSynnexProduct(row, distributor);
        case 'adi': return mapADIGlobalProduct(row);
        case 'almo': return mapAlmoProduct(row);
        case 'vendordirect': return mapVendorDirectProduct(row);
        case 'teledynamics': return mapTeledynamicsProduct(row);
        case 'dandh': return mapDandhProduct(row);
        default: return mapIngramRowForUniversalSearch(row);
    }
}

// Part number searches that ignore punctuation, spaces and case ("smtl" finds
// "SM-T-L"), via database functions backed by trigram indexes on the
// normalized part numbers (migration 20261002000000). Returns the rows (same
// shape as select=* on the distributor's table), or null if the function is
// unavailable so the caller can fall back to its direct table query.
async function callPartSearchRpc(fnName, body) {
    try {
        const res = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${fnName}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify(body)
        });
        if (!res.ok) {
            console.warn(`[PartSearch] ${fnName} unavailable (${res.status}), using direct query`);
            return null;
        }
        const data = await res.json();
        if (!Array.isArray(data)) return null;
        // SETOF jsonb: unwrap if PostgREST keyed each value by the function name
        return data.map(r => (r && Object.keys(r).length === 1 && r[fnName] !== undefined) ? r[fnName] : r);
    } catch (err) {
        console.warn(`[PartSearch] ${fnName} failed, using direct query:`, err);
        return null;
    }
}

async function fetchUniversalDistributorRows(distributor, skuPattern) {
    const cfg = SKU_LOOKUP_TABLES[distributor];
    if (!cfg) return [];
    const rpcRows = await callPartSearchRpc('universal_part_search', {
        p_distributor: distributor, p_term: skuPattern, p_limit: UNIVERSAL_SEARCH_ROWS_PER_DISTRIBUTOR
    });
    if (rpcRows) return rpcRows;
    const encodedPattern = encodeURIComponent(`%${skuPattern}%`);
    const orClause = cfg.columns.map(c => `${c}.ilike.${encodedPattern}`).join(',');
    const url = `${SUPABASE_URL}/rest/v1/${cfg.table}?select=*&or=(${orClause})&limit=${UNIVERSAL_SEARCH_ROWS_PER_DISTRIBUTOR}`;
    try {
        const response = await fetch(url, {
            headers: {
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            }
        });
        if (!response.ok) {
            console.error(`[Universal Search] ${distributor} query failed: ${response.status}`);
            return [];
        }
        const rows = await response.json();
        return Array.isArray(rows) ? rows : [];
    } catch (err) {
        console.error(`[Universal Search] ${distributor} query error:`, err);
        return [];
    }
}

/**
 * Search every distributor's table at once for a part-number pattern and
 * render the combined results through the existing products table/queue -
 * displayProductsWithPricing, toggleProduct, addSelectedToQueue etc. are all
 * already distributor-agnostic (keyed by getProductKey, not currentDistributor),
 * so no separate results UI or queue path is needed for this mode.
 */
async function handleUniversalSearch(skuPattern) {
    showStatus(`Searching all distributors for "${skuPattern}"...`, 'loading');

    const distributors = Object.keys(SKU_LOOKUP_TABLES).filter(isDistributorVisible);
    const perDistributor = await Promise.all(
        distributors.map(async (dist) => {
            const rows = await fetchUniversalDistributorRows(dist, skuPattern);
            return rows.map(row => mapUniversalRow(dist, row));
        })
    );

    const combined = perDistributor.flat();

    state.totalRecords = combined.length;
    state.totalPages = 1;
    state.currentPage = 1;

    const productsSection = document.getElementById('productsSection');
    if (productsSection) productsSection.style.display = combined.length ? 'block' : 'none';

    displayProductsWithPricing(combined, { page: 1, totalPages: 1 });

    if (combined.length === 0) {
        showStatus(`No matches found for "${skuPattern}" in any distributor.`, 'info');
    } else {
        showStatus(`Found ${combined.length} match(es) for "${skuPattern}" across ${distributors.length} distributors.`, 'success');
    }
}

async function lookupManufacturersFromSKU(skuPattern) {
    showStatus(`Searching for manufacturers with SKU matching "${skuPattern}"...`, 'loading');
    state.skuSearchMode = true;
    state.pendingSkuFilter = skuPattern;

    try {
        let manufacturers = [];

        if (state.currentDistributor === 'tdsynnex') {
            // TD SYNNEX: Call Supabase RPC get_manufacturers_by_sku
            const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/get_manufacturers_by_sku`, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'apikey': SUPABASE_ANON_KEY,
                    'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                },
                body: JSON.stringify({
                    sku_pattern: skuPattern
                })
            });

            if (!response.ok) {
                throw new Error(`RPC call failed: ${response.status}`);
            }

            const data = await response.json();
            manufacturers = data || [];

        } else if (SKU_LOOKUP_TABLES[state.currentDistributor]) {
            // Ingram / ADI / Almo / Vendor Direct / Teledynamics: search the
            // correct distributor's table by SKU pattern across all manufacturers
            const { table, columns } = SKU_LOOKUP_TABLES[state.currentDistributor];
            let rows = await callPartSearchRpc('universal_part_search', {
                p_distributor: state.currentDistributor, p_term: skuPattern, p_limit: 200
            });
            if (rows) {
                // Sony Pro / Sony Consumer rows (TD SYNNEX format) carry manufacturer_name, not manufacturer
                rows = rows
                    .map(r => (r && !r.manufacturer && r.manufacturer_name) ? { ...r, manufacturer: r.manufacturer_name } : r)
                    .filter(r => r && r.manufacturer);
            } else {
                const encodedPattern = encodeURIComponent(`%${skuPattern}%`);
                const orClause = columns.map(c => `${c}.ilike.${encodedPattern}`).join(',');
                const url = `${SUPABASE_URL}/rest/v1/${table}?select=manufacturer&or=(${orClause})&manufacturer=not.is.null&limit=200`;
                const response = await fetch(url, {
                    headers: {
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    }
                });
                rows = await response.json();
            }

            if (Array.isArray(rows)) {
                const vendorCounts = {};
                rows.forEach(row => {
                    const mfr = row.manufacturer || 'Unknown';
                    vendorCounts[mfr] = (vendorCounts[mfr] || 0) + 1;
                });

                manufacturers = Object.entries(vendorCounts).map(([name, count]) => ({
                    manufacturer_name: name,
                    product_count: count
                }));
            }
        } else {
            console.warn(`[SKU Search] No SKU lookup configured for distributor "${state.currentDistributor}"`);
        }

        if (manufacturers.length === 0) {
            showStatus(`No manufacturers found with products matching "${skuPattern}"`, 'info');
            state.skuSearchMode = false;
            state.pendingSkuFilter = '';
            return;
        }

        if (manufacturers.length === 1) {
            // Single manufacturer - auto-select it
            const mfr = manufacturers[0];
            const mfrName = mfr.manufacturer_name || mfr;
            await handleSingleManufacturerAutoSelect(mfrName, skuPattern);
        } else {
            // Multiple manufacturers - populate dropdown for user selection
            populateManufacturerDropdownFromSKU(manufacturers);
        }

    } catch (error) {
        console.error('[SKU Search] Error:', error);
        showStatus('Error searching by SKU: ' + error.message, 'error');
        state.skuSearchMode = false;
        state.pendingSkuFilter = '';
    }
}

/**
 * Handle auto-selection when SKU search returns a single manufacturer
 * @param {string} manufacturer - The manufacturer name
 * @param {string} skuValue - The SKU value to use as filter
 */
async function handleSingleManufacturerAutoSelect(manufacturer, skuValue) {
    // Set state
    state.manufacturer = manufacturer;
    state.skuKeyword = skuValue;

    // Update custom dropdown trigger to show selected value
    const triggerText = document.getElementById('mfrDropdownText');
    if (triggerText) {
        triggerText.textContent = manufacturer;
        triggerText.classList.remove('placeholder');
    }

    // Update manufacturer badge
    const mfrBadge = document.getElementById('selectedMfrBadge');
    if (mfrBadge) {
        mfrBadge.textContent = manufacturer;
    }

    // Hide OR divider
    const orDivider = document.getElementById('orDivider');
    if (orDivider) {
        orDivider.classList.add('hidden');
    }

    // Show optional filters
    document.getElementById('optionalFiltersRow').style.display = 'flex';

    // Keep the SKU value in the top search field and update placeholder
    const skuSearchField = document.getElementById('skuSearch');
    const skuSearchRow = document.getElementById('skuSearchRow');
    if (skuSearchField) {
        skuSearchField.value = skuValue;
        skuSearchField.placeholder = `Filter ${manufacturer} products by SKU...`;
    }
    if (skuSearchRow) {
        skuSearchRow.classList.add('filter-mode');
    }

    showStatus(`Auto-selected ${manufacturer}. Loading filters...`, 'loading');

    // Load filter options from the manufacturer
    await loadFilterOptions('category');
    if (state.currentDistributor === 'ingram') {
        await loadFilterOptions('skuType');
    }

    // Load products with the SKU filter
    await loadProducts(1);

    // Clear SKU search mode flags
    state.skuSearchMode = false;
    state.pendingSkuFilter = '';
}

/**
 * Populate the manufacturer dropdown with results from SKU search
 * @param {Array} manufacturers - Array of {manufacturer_name, product_count} objects
 */
function populateManufacturerDropdownFromSKU(manufacturers) {
    // Store as current list and render in custom dropdown. The dropdown holds
    // names; the SKU lookups return {manufacturer_name, product_count} rows.
    currentMfrList = manufacturers
        .map(m => (typeof m === 'string' ? m : m.manufacturer_name))
        .filter(Boolean)
        .sort(compareNamesCaseInsensitive);
    renderMfrDropdownOptions('');

    // Reset trigger text
    const triggerText = document.getElementById('mfrDropdownText');
    if (triggerText) {
        triggerText.textContent = '-- Select Manufacturer --';
        triggerText.classList.add('placeholder');
    }

    // Store options for reference
    state.skuManufacturerOptions = manufacturers;

    // Update count badge
    document.getElementById('mfrCount').textContent = `(${manufacturers.length})`;

    // Hide OR divider
    const orDivider = document.getElementById('orDivider');
    if (orDivider) {
        orDivider.classList.add('hidden');
    }

    showStatus(`Found ${manufacturers.length} manufacturers with matching SKUs. Please select one.`, 'info');
}

// =====================================================
// MANUFACTURER SELECTION
// =====================================================
async function onManufacturerSelect() {
    // state.manufacturer is already set by selectMfrOption() or handleSingleManufacturerAutoSelect()

    // Hide OR divider when manufacturer is selected
    const orDivider = document.getElementById('orDivider');

    if (!state.manufacturer) {
        // Manufacturer cleared - reset state
        resetOptionalFilters();
        resetProducts();
        document.getElementById('optionalFiltersRow').style.display = 'none';
        document.getElementById('selectedMfrBadge').textContent = '';

        // Show OR divider when manufacturer is cleared
        if (orDivider) {
            orDivider.classList.remove('hidden');
        }

        // Reset SKU search mode and restore default placeholder
        state.skuSearchMode = false;
        state.pendingSkuFilter = '';
        state.skuManufacturerOptions = [];

        const skuSearchField = document.getElementById('skuSearch');
        const skuSearchRow = document.getElementById('skuSearchRow');
        if (skuSearchField) {
            skuSearchField.placeholder = 'Enter partial or full SKU (e.g. AB123, XYZ-456)...';
        }
        if (skuSearchRow) {
            skuSearchRow.classList.remove('filter-mode');
        }

        return;
    }

    // Hide OR divider when manufacturer is selected
    if (orDivider) {
        orDivider.classList.add('hidden');
    }

    // Check if we're in SKU search mode with a pending filter
    const hasPendingSkuFilter = state.skuSearchMode && state.pendingSkuFilter;

    if (!hasPendingSkuFilter) {
        // Normal manufacturer-first flow
        resetOptionalFilters();
        resetProducts();
    }

    document.getElementById('optionalFiltersRow').style.display = 'flex';

    // Update manufacturer badge
    const mfrBadge = document.getElementById('selectedMfrBadge');
    if (mfrBadge) {
        mfrBadge.textContent = state.manufacturer;
    }

    // Update SKU field placeholder to indicate filter mode
    const skuSearchField = document.getElementById('skuSearch');
    const skuSearchRow = document.getElementById('skuSearchRow');
    if (skuSearchField) {
        skuSearchField.placeholder = `Filter ${state.manufacturer} products by SKU...`;
    }
    if (skuSearchRow) {
        skuSearchRow.classList.add('filter-mode');
    }

    showStatus(`Manufacturer: ${state.manufacturer}. Loading filters...`, 'loading');

    await loadFilterOptions('category');
    if (state.currentDistributor === 'ingram') {
        await loadFilterOptions('skuType');
    }

    // If we have a pending SKU filter from SKU-first search, apply it
    if (hasPendingSkuFilter) {
        state.skuKeyword = state.pendingSkuFilter;

        // Keep the SKU value in the top search field
        if (skuSearchField) {
            skuSearchField.value = state.pendingSkuFilter;
        }

        // Load products with the SKU filter
        await loadProducts(1);

        // Clear SKU search mode flags
        state.skuSearchMode = false;
        state.pendingSkuFilter = '';
    } else {
        showStatus(`Manufacturer: ${state.manufacturer}. Use filters or click Load Products.`, 'success');
    }
}

// =====================================================
// FILTER LOADING
// =====================================================
async function loadFilterOptions(filterType) {
    const currentParams = `${state.manufacturer}|${state.brand}|${state.category}|${state.subcategory}|${state.cat3}|${state.skuType}`;

    if (state.loadingFilters[filterType]) return;
    if (state.filterParams[filterType] === currentParams) return;

    state.loadingFilters[filterType] = true;

    let selectEl, countEl;

    // Map filter type to DOM elements
    switch (filterType) {
        case 'brand':
            selectEl = document.getElementById('brandSelect');
            countEl = document.getElementById('brandCount');
            break;
        case 'category':
            selectEl = document.getElementById('categorySelect');
            countEl = document.getElementById('catCount');
            break;
        case 'subcategory':
            selectEl = document.getElementById('subcategorySelect');
            countEl = document.getElementById('subCatCount');
            break;
        case 'cat3':
            selectEl = document.getElementById('cat3Select');
            countEl = document.getElementById('cat3Count');
            break;
        case 'skuType':
            selectEl = document.getElementById('skuTypeSelect');
            countEl = document.getElementById('skuTypeCount');
            break;
        default:
            state.loadingFilters[filterType] = false;
            return;
    }

    const currentValue = selectEl.value;
    selectEl.innerHTML = '<option value="">Loading...</option>';

    try {
        let items = [];

        if (isTdFamily(state.currentDistributor)) {
            // TD Synnex / Sony: that distributor's category RPCs
            const tdDist = state.currentDistributor;
            let categories = [];
            if (filterType === 'category') {
                categories = await loadTDSynnexCategories(state.manufacturer, null, null, tdDist);
            } else if (filterType === 'subcategory' && state.category) {
                categories = await loadTDSynnexCategories(state.manufacturer, state.category, null, tdDist);
            } else if (filterType === 'cat3' && state.category && state.subcategory) {
                categories = await loadTDSynnexCategories(state.manufacturer, state.category, state.subcategory, tdDist);
            }
            items = categories.map(c => c.name);
        } else if (state.currentDistributor === 'adi') {
            // ADI Global: Only category filter supported (no subcategory, no cat3, no skuType)
            if (filterType === 'category') {
                const rpcBody = {
                    p_manufacturer: state.manufacturer || null
                };
                const response = await fetch(
                    `${SUPABASE_URL}/rest/v1/rpc/get_adi_categories`,
                    {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json',
                            'apikey': SUPABASE_ANON_KEY,
                            'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                        },
                        body: JSON.stringify(rpcBody)
                    }
                );
                if (response.ok) {
                    const data = await response.json();
                    items = (data || []).map(r => r.category_1).filter(Boolean).sort();
                }
            } else {
                // ADI doesn't have subcategory, cat3, or skuType
                state.loadingFilters[filterType] = false;
                return;
            }
        } else {
            // Ingram: Query Supabase DB for categories/subcategories/media_type
            let rpcFilterType;
            switch (filterType) {
                case 'category':
                    rpcFilterType = 'category';
                    break;
                case 'subcategory':
                    rpcFilterType = 'subcategory';
                    break;
                case 'skuType':
                    rpcFilterType = 'media_type';
                    break;
                default:
                    // Ingram doesn't have cat3
                    state.loadingFilters[filterType] = false;
                    return;
            }

            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_filter_type: rpcFilterType,
                p_level1: state.category || null,
                p_level2: state.subcategory || null
            };

            const response = await fetch(
                `${SUPABASE_URL}/rest/v1/rpc/get_ingram_filter_values`,
                {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }
            );
            if (response.ok) {
                const data = await response.json();
                items = (data || []).map(r => r.value).filter(Boolean).sort();
            }
        }

        selectEl.innerHTML = '<option value="">-- Any --</option>';

        if (items.length > 0) {
            items.forEach(item => {
                const option = document.createElement('option');
                option.value = item;
                option.textContent = item;
                selectEl.appendChild(option);
            });
            countEl.textContent = `(${items.length})`;

            if (currentValue && items.includes(currentValue)) {
                selectEl.value = currentValue;
            }
        } else {
            countEl.textContent = '(0)';
        }

        state.filterParams[filterType] = currentParams;

    } catch (error) {
        console.error(`Error loading ${filterType}:`, error);
        selectEl.innerHTML = '<option value="">-- Error --</option>';
    }

    state.loadingFilters[filterType] = false;
}

function formatSKUType(type) {
    switch (type) {
        case 'IM::physical':
        case 'IM::Physical':
        case 'Physical':
            return 'Physical';
        case 'IM::digital':
        case 'IM::Digital':
        case 'Digital':
            return 'Digital';
        case 'IM::subscription':
        case 'IM::Subscription':
        case 'Subscription':
            return 'Subscription';
        default:
            return type || '-';
    }
}

function formatProductClass(code) {
    const definitions = {
        'A': 'Stocked in all warehouses',
        'B': 'Stocked in limited warehouses',
        'C': 'Stocked in fewer warehouses',
        'D': 'Discontinued by Ingram',
        'E': 'Vendor phase-out',
        'F': 'Contract-specific product',
        'N': 'New SKU (pre-receipt)',
        'O': 'Discontinued - liquidation',
        'S': 'Special order / backorder',
        'X': 'Direct ship from vendor',
        'V': 'Discontinued by vendor'
    };

    if (!code) return '-';
    const upperCode = code.toUpperCase();
    const definition = definitions[upperCode];
    return definition ? `${upperCode} - ${definition}` : code;
}

async function onFilterChange(filterType) {
    const selectEl = document.getElementById(
        filterType === 'category' ? 'categorySelect' :
        filterType === 'subcategory' ? 'subcategorySelect' :
        filterType === 'cat3' ? 'cat3Select' :
        'skuTypeSelect'
    );

    state[filterType] = selectEl.value;

    // Reset dependent filters
    if (filterType !== 'category') state.filterParams.category = '';
    if (filterType !== 'subcategory') state.filterParams.subcategory = '';
    if (filterType !== 'cat3') state.filterParams.cat3 = '';
    if (filterType !== 'skuType') state.filterParams.skuType = '';

    // Clear downstream filters when parent changes
    if (filterType === 'category') {
        state.subcategory = '';
        state.cat3 = '';
        state.filterParams.subcategory = '';
        document.getElementById('subcategorySelect').innerHTML = '<option value="">-- Any --</option>';
        document.getElementById('subCatCount').textContent = '';
        if (isTdFamily(state.currentDistributor)) {
            document.getElementById('cat3Select').innerHTML = '<option value="">-- Any --</option>';
            document.getElementById('cat3Count').textContent = '';
        }
    } else if (filterType === 'subcategory') {
        if (isTdFamily(state.currentDistributor)) {
            state.cat3 = '';
            document.getElementById('cat3Select').innerHTML = '<option value="">-- Any --</option>';
            document.getElementById('cat3Count').textContent = '';
        }
    }

    resetProducts();

    // Load child/cross-filtered categories
    if (filterType === 'category') {
        // Reload subcategory (filtered by category for all distributors)
        await loadFilterOptions('subcategory');
        // Ingram: reload media types filtered by category
        if (state.currentDistributor === 'ingram') {
            state.skuType = '';
            const skuTypeSelect = document.getElementById('skuTypeSelect');
            if (skuTypeSelect) skuTypeSelect.value = '';
            await loadFilterOptions('skuType');
        }
    } else if (filterType === 'subcategory') {
        if (isTdFamily(state.currentDistributor)) {
            await loadFilterOptions('cat3');
        } else if (state.currentDistributor === 'ingram') {
            // Ingram: reload media types filtered by category+subcategory
            state.skuType = '';
            const skuTypeSelect = document.getElementById('skuTypeSelect');
            if (skuTypeSelect) skuTypeSelect.value = '';
            await loadFilterOptions('skuType');
        }
    }
}

// =====================================================
// PRODUCTS LOADING
// =====================================================
async function loadProducts(page = 1) {
    if (!state.manufacturer) {
        showStatus('Please select a manufacturer first', 'error');
        return;
    }

    state.currentPage = page;
    const productsSection = document.getElementById('productsSection');
    productsSection.style.display = 'block';
    showStatus('Loading products with pricing...', 'loading');

    try {
        let products = [];
        let pagination = null;

        if (isTdFamily(state.currentDistributor)) {
            // TD Synnex / Sony: that distributor's search RPCs
            const offset = (page - 1) * PAGE_SIZE;
            const result = await searchTDSynnexProducts(state.manufacturer, {
                search: state.skuKeyword || '',
                cat1: state.category || '',
                cat2: state.subcategory || '',
                cat3: state.cat3 || '',
                limit: PAGE_SIZE,
                offset: offset
            }, state.currentDistributor);
            products = result.products;
            pagination = result.pagination;
        } else if (state.currentDistributor === 'adi') {
            // ADI Global: Query Supabase DB
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_category_1: state.category || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };

            // Fetch products and count in parallel
            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_adi_products`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_adi_products_count`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_category_1: rpcBody.p_category_1
                    })
                })
            ]);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            products = (rows || []).map(row => mapADIGlobalProduct(row));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        } else if (state.currentDistributor === 'teledynamics') {
            // Teledynamics: Query Supabase DB
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_category: state.category || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };

            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_teledynamics_products`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_teledynamics_products_count`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_category: rpcBody.p_category
                    })
                })
            ]);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            products = (rows || []).map(row => mapTeledynamicsProduct(row));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        } else if (state.currentDistributor === 'dandh') {
            // D&H: Query Supabase DB (daily SFTP item file)
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_category: state.category || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };
            const rpcHeaders = {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            };

            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_dandh_products`, {
                    method: 'POST', headers: rpcHeaders, body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_dandh_products_count`, {
                    method: 'POST', headers: rpcHeaders,
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_category: rpcBody.p_category
                    })
                })
            ]);
            if (!productsResponse.ok) throw new Error(`D&H search failed: ${productsResponse.status}`);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            products = (rows || []).map(row => mapDandhProduct(row));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        } else if (state.currentDistributor === 'almo') {
            // Almo: Query Supabase DB
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_category: state.category || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };

            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_almo_products`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_almo_products_count`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_category: rpcBody.p_category
                    })
                })
            ]);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            products = (rows || []).map(row => mapAlmoProduct(row));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        } else if (state.currentDistributor === 'vendordirect') {
            // Vendor Direct: Query Supabase DB
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_category: state.category || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };

            // Fetch products and count in parallel
            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_vendor_direct_products`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_vendor_direct_products_count`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_category: rpcBody.p_category
                    })
                })
            ]);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            products = (rows || []).map(row => mapVendorDirectProduct(row));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        } else {
            // Ingram: Query Supabase DB
            const offset = (page - 1) * PAGE_SIZE;
            const rpcBody = {
                p_manufacturer: state.manufacturer,
                p_search: (state.skuKeyword && state.skuKeyword.length >= 2) ? state.skuKeyword : null,
                p_level1: state.category || null,
                p_level2: state.subcategory || null,
                p_media_type: state.skuType || null,
                p_limit: PAGE_SIZE,
                p_offset: offset
            };

            // Fetch products and count in parallel
            const [productsResponse, countResponse] = await Promise.all([
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_ingram_products`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify(rpcBody)
                }),
                fetch(`${SUPABASE_URL}/rest/v1/rpc/search_ingram_products_count`, {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        'apikey': SUPABASE_ANON_KEY,
                        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
                    },
                    body: JSON.stringify({
                        p_manufacturer: rpcBody.p_manufacturer,
                        p_search: rpcBody.p_search,
                        p_level1: rpcBody.p_level1,
                        p_level2: rpcBody.p_level2,
                        p_media_type: rpcBody.p_media_type
                    })
                })
            ]);

            const rows = await productsResponse.json();
            const totalRecords = await countResponse.json();

            // Map DB columns to widget product format
            products = (rows || []).map(row => ({
                ingramPartNumber: row.ingram_part_number || '',
                vendorPartNumber: row.vendor_part_number || '',
                vendorName: row.manufacturer || '',
                description: row.description_line_1 || '',
                extraDescription: [row.description_line_1, row.description_line_2].filter(Boolean).join(' '),
                category: row.level_1_name || '',
                subCategory: row.level_2_name || '',
                productType: row.media_type || '',
                type: row.media_type || '',
                replacementSku: row.substitute_part_number || '',
                upcCode: row.upc_code || '',
                availabilityFlag: row.availability_flag || '',
                status: row.status || '',
                cpuCode: row.cpu_code || '',
                // Construct pricingData from DB prices (weekly refresh — not live)
                // _dbSource flag prevents caching in state.pricingData so showProductDetails
                // always fetches live pricing/availability from the Ingram API
                pricingData: {
                    _dbSource: true,
                    pricing: {
                        retailPrice: row.retail_price ? parseFloat(row.retail_price) : null,
                        customerPrice: row.customer_price ? parseFloat(row.customer_price) : null
                    }
                },
                resellerPrice: row.customer_price ? parseFloat(row.customer_price) : null,
                _source: 'ingram'
            }));

            const totalPages = Math.ceil((totalRecords || 0) / PAGE_SIZE);
            pagination = {
                page: page,
                pageSize: PAGE_SIZE,
                totalPages: totalPages,
                totalRecords: totalRecords || 0
            };
        }

        if (products.length > 0) {
            // Store total records for pagination display
            state.totalRecords = pagination?.totalRecords || products.length;
            state.totalPages = pagination?.totalPages || 1;

            displayProductsWithPricing(products, pagination);
            showStatus('', '');
            document.getElementById('productsSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
        } else {
            document.getElementById('productsBody').innerHTML =
                '<tr><td colspan="5" class="no-results">No products found</td></tr>';
            document.getElementById('pagination').innerHTML = '';
            document.getElementById('productCount').textContent = '0 products';
            showStatus('No products found with current filters', 'info');
        }
    } catch (error) {
        showStatus('Error loading products: ' + error.message, 'error');
    }
}

// Unique identity for a product across the whole app: distributor + part
// number. Plain part number used to be the sole key everywhere (selection,
// queue add/remove/qty/discount, drag-reorder) - harmless when only one
// distributor's results are ever visible at once, but Universal Search can
// legitimately show the same manufacturer part number from two different
// distributors, which would otherwise collide (checking one row's box would
// visually select both, and only one could ever be queued/edited/removed).
function getProductKey(product) {
    const pn = product.ingramPartNumber || product.vendorPartNumber || '';
    return product._source ? `${product._source}::${pn}` : pn;
}

function displayProductsWithPricing(products, pagination) {
    const tbody = document.getElementById('productsBody');
    tbody.innerHTML = '';

    const sortedProducts = [...products].sort((a, b) => {
        const partA = (a.vendorPartNumber || '').toLowerCase();
        const partB = (b.vendorPartNumber || '').toLowerCase();
        return partA.localeCompare(partB, undefined, { numeric: true, sensitivity: 'base' });
    });

    state.currentProducts = sortedProducts;
    state.pricingData = {};

    // Lazy verification — fire-and-forget, non-blocking
    if (state.currentDistributor === 'ingram') {
        verifyIngramManufacturers(sortedProducts);
    }

    // Universal Search spans multiple distributors in one table, so it's the
    // only mode that needs a Distributor column - the other six tabs already
    // tell you which distributor you're looking at via the active tab.
    const isUniversal = state.currentDistributor === 'universal';
    const vendorColHeader = document.getElementById('vendorColHeader');
    if (vendorColHeader) vendorColHeader.style.display = isUniversal ? '' : 'none';
    // .data-table is CSS Grid (tbody/tr are display:contents) - the number of
    // grid columns must match every row's cell count exactly, so the extra
    // Distributor column needs its own grid-template-columns (has-vendor-col).
    const dataTable = tbody.closest('table');
    if (dataTable) dataTable.classList.toggle('has-vendor-col', isUniversal);

    sortedProducts.forEach((product, index) => {
        const partNumber = getProductKey(product);
        const isSelected = state.selectedProducts.has(partNumber);
        const isQueued = state.queuedProducts.some(p => getProductKey(p) === partNumber);

        const pricingData = product.pricingData;
        const msrp = pricingData?.pricing?.retailPrice;
        const msrpDisplay = msrp
            ? `<span class="price-available">$${msrp.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>`
            : '<span class="price-unavailable">-</span>';

        if (pricingData && product.ingramPartNumber && !pricingData._dbSource) {
            state.pricingData[product.ingramPartNumber] = pricingData;
        }

        const tr = document.createElement('tr');
        tr.className = isSelected ? 'selected' : '';
        if (isQueued) tr.classList.add('queued');
        tr.id = `product-row-${index}`;

        const fullDescription = product.description || '-';
        const vendorCell = isUniversal
            ? `<td class="col-vendor"><span class="vendor-tag">${escapeHtml(DISTRIBUTORS[product._source]?.name || product._source || '-')}</span></td>`
            : '';
        // Simplified table: Checkbox, [Distributor], Part Number, Description (with hover tooltip), MSRP, Info
        tr.innerHTML = `
            <td class="col-checkbox">
                <input type="checkbox"
                       onchange="toggleProduct('${partNumber}', this.checked)"
                       ${isSelected ? 'checked' : ''}
                       ${isQueued ? 'disabled title="Already in queue"' : ''}>
            </td>
            ${vendorCell}
            <td class="col-part"><strong>${product.vendorPartNumber || '-'}</strong></td>
            <td class="col-desc desc-cell" title="${fullDescription.replace(/"/g, '&quot;')}">${fullDescription}</td>
            <td class="col-live" id="live-cost-${index}">${liveCostPlaceholder(product, index, pagination)}</td>
            <td class="col-price">${msrpDisplay}</td>
            <td class="col-action">
                <button class="info-btn" onclick="showProductDetails(${index})" title="View details">i</button>
            </td>
        `;
        tbody.appendChild(tr);

        tr.dataset.product = JSON.stringify(product);
    });

    // Use stored total records for accurate count across all pages
    document.getElementById('productCount').textContent =
        `${state.totalRecords.toLocaleString()} products`;

    renderPagination(pagination);
    updateSelectedCount();
    loadTopLivePrices(sortedProducts, pagination);
}

// =====================================================
// LIVE COST COLUMN (2026-12-07)
// Shows the distributor's live price next to MSRP, but ONLY for the first
// LIVE_PRICE_ROW_LIMIT rows on page 1 of a search, so a search never makes
// more than that many API calls (user: don't abuse the distributor APIs).
// Rows further down, other pages, and distributors without a live API
// (Almo, Vendor Direct) show "-"; their price is still in the details (i).
// =====================================================
const LIVE_PRICE_ROW_LIMIT = 5;
let livePriceSearchToken = 0;

function liveCostEligible(product, index, pagination) {
    if (index >= LIVE_PRICE_ROW_LIMIT) return false;
    if (pagination && pagination.page && pagination.page !== 1) return false;
    return !!liveCostLookup(product);
}

function liveCostPlaceholder(product, index, pagination) {
    return liveCostEligible(product, index, pagination)
        ? '<span class="live-cost-pending" title="Looking up live price...">&hellip;</span>'
        : '<span class="price-unavailable" title="Live price is looked up for the first 5 results only - open (i) for this product&#39;s pricing">-</span>';
}

// Returns an async function resolving to the live price (number) or null,
// or null itself when this product's distributor has no live price API.
function liveCostLookup(product) {
    const num = (v) => { const n = parseFloat(v); return Number.isFinite(n) && n > 0 ? n : null; };
    switch (product._source) {
        case 'tdsynnex':
        case 'sonypro':
        case 'sonyconsumer':
            if (!product.tdSynnexSkuNumber) return null;
            return async () => {
                const d = await fetchTDSynnexWarehouseAvailability(product.tdSynnexSkuNumber, product._source);
                return d && !d.error ? num(d.price) : null;
            };
        case 'adi': {
            const vpn = product.adiSku || product.distributorPartNumber || '';
            if (!vpn) return null;
            return async () => {
                const res = await fetch(`${ADI_PROXY_BASE}?action=pricing&vpns=${encodeURIComponent(vpn)}`);
                if (!res.ok) return null;
                const data = await res.json();
                return num(data?.ItemList?.[0]?.ItemPrice);
            };
        }
        case 'ingram': {
            const pn = product.ingramPartNumber;
            if (!pn) return null;
            return async () => {
                const res = await fetch(`${PROXY_BASE}?action=pricing`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ partNumbers: [pn], sandbox: false })
                });
                if (!res.ok) return null;
                const data = await res.json();
                const item = Array.isArray(data) ? data[0] : null;
                // Keep it so opening the details doesn't call Ingram again
                if (item && item.pricing) state.pricingData[pn] = item;
                return num(item?.pricing?.customerPrice);
            };
        }
        case 'dandh':
            if (!product.dandhItemNumber) return null;
            return async () => {
                const res = await fetch(`${DANDH_PROXY_BASE}?action=availability&itemId=${encodeURIComponent(product.dandhItemNumber)}`);
                const live = await res.json();
                return res.ok && !live.error ? num(live.price) : null;
            };
        case 'teledynamics':
            if (!product.teledynamicsPn) return null;
            return async () => {
                const res = await fetch(`${TELEDYNAMICS_PROXY_BASE}?action=availability&partNumber=${encodeURIComponent(product.teledynamicsPn)}`);
                const live = await res.json();
                return res.ok && !live.error ? num(live.price) : null;
            };
        default:
            return null;   // Almo, Vendor Direct: no live API
    }
}

function loadTopLivePrices(products, pagination) {
    const token = ++livePriceSearchToken;
    products.slice(0, LIVE_PRICE_ROW_LIMIT).forEach((product, index) => {
        if (!liveCostEligible(product, index, pagination)) return;
        liveCostLookup(product)()
            .catch(err => { console.warn('[Live Cost] lookup failed:', product._source, err); return null; })
            .then(price => {
                if (token !== livePriceSearchToken) return;   // a newer search replaced the table
                const cell = document.getElementById(`live-cost-${index}`);
                if (!cell) return;
                cell.innerHTML = price !== null
                    ? `<span class="live-cost-value" title="Live price from the distributor API">$${price.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span><span class="price-source-live live-cost-tag">LIVE</span>`
                    : '<span class="price-unavailable" title="Live price not available - open (i) for the price sheet values">-</span>';
            });
    });
}

function renderPagination(pagination) {
    const paginationDiv = document.getElementById('pagination');

    if (!pagination || pagination.totalPages <= 1) {
        paginationDiv.innerHTML = '';
        return;
    }

    paginationDiv.innerHTML = `
        <button onclick="loadProducts(${pagination.page - 1})"
                ${pagination.page === 1 ? 'disabled' : ''} class="btn-secondary btn-small">
            Prev
        </button>
        <span>Page ${pagination.page} of ${pagination.totalPages} (${state.totalRecords.toLocaleString()} total)</span>
        <button onclick="loadProducts(${pagination.page + 1})"
                ${pagination.page >= pagination.totalPages ? 'disabled' : ''} class="btn-secondary btn-small">
            Next
        </button>
    `;
}

// =====================================================
// PRODUCT SELECTION
// =====================================================
function toggleProduct(partNumber, isChecked) {
    const rows = document.querySelectorAll('#productsBody tr');

    rows.forEach(row => {
        const productData = row.dataset.product;
        if (productData) {
            const product = JSON.parse(productData);
            const pn = getProductKey(product);

            if (pn === partNumber) {
                if (isChecked) {
                    state.selectedProducts.set(partNumber, product);
                    row.classList.add('selected');
                } else {
                    state.selectedProducts.delete(partNumber);
                    row.classList.remove('selected');
                }
            }
        }
    });

    updateSelectedCount();
}

function toggleSelectAll() {
    const selectAllChecked = document.getElementById('selectAll').checked;
    const checkboxes = document.querySelectorAll('#productsBody input[type="checkbox"]:not(:disabled)');

    checkboxes.forEach(cb => {
        cb.checked = selectAllChecked;
        const row = cb.closest('tr');
        const productData = row.dataset.product;

        if (productData) {
            const product = JSON.parse(productData);
            const partNumber = getProductKey(product);

            if (selectAllChecked) {
                state.selectedProducts.set(partNumber, product);
                row.classList.add('selected');
            } else {
                state.selectedProducts.delete(partNumber);
                row.classList.remove('selected');
            }
        }
    });

    updateSelectedCount();
}

function updateFooterStats() {
    var el = document.getElementById('footerStats');
    if (!el) return;

    if (state.searchMode === 'bulk') {
        var parsed = bulkState.parsedSkus ? bulkState.parsedSkus.length : 0;
        var found = bulkState.products ? bulkState.products.length : 0;
        var notFound = bulkState.unmatchedMpns ? bulkState.unmatchedMpns.length : 0;
        var selected = bulkState.selectedProductIndices ? bulkState.selectedProductIndices.size : 0;
        var hasResults = found > 0 || notFound > 0;

        if (!parsed && !hasResults) {
            el.innerHTML = '';
        } else if (parsed > 0 && !hasResults) {
            el.innerHTML = '<strong>' + parsed + '</strong> SKUs parsed';
        } else if (hasResults && selected > 0) {
            el.innerHTML = '<strong>' + found + '</strong> of ' + parsed + ' found · <strong>' + notFound + '</strong> not found · <strong>' + selected + '</strong> selected';
        } else if (hasResults) {
            el.innerHTML = '<strong>' + found + '</strong> of ' + parsed + ' found · <strong>' + notFound + '</strong> not found';
        }
    } else {
        var count = state.selectedProducts ? state.selectedProducts.size : 0;
        el.innerHTML = '<strong>' + count + '</strong> selected from search';
    }
}

function updateSelectedCount() {
    var count = state.selectedProducts.size;
    var addToQueueBtn = document.getElementById('addToQueueBtn');
    if (addToQueueBtn) {
        addToQueueBtn.disabled = count === 0;
    }
    updateFooterStats();
}

function updateFooterDateTime() {
    var el = document.getElementById('footerDateTime');
    if (!el) return;
    var now = new Date();
    var options = {
        timeZone: 'America/Denver',
        month: '2-digit',
        day: '2-digit',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit',
        hour12: true
    };
    var formatted = now.toLocaleString('en-US', options).replace(',', ' -');
    el.textContent = formatted;
}

// Start footer clock — update every 30 seconds
updateFooterDateTime();
setInterval(updateFooterDateTime, 30000);

// =====================================================
// QUEUE MANAGEMENT
// =====================================================
function addSelectedToQueue() {
    const selectedArray = Array.from(state.selectedProducts.values());

    if (selectedArray.length === 0) {
        showStatus('No products selected', 'error');
        return;
    }

    let addedCount = 0;
    const addedProducts = [];
    selectedArray.forEach(product => {
        const partNumber = getProductKey(product);
        const alreadyQueued = state.queuedProducts.some(p => getProductKey(p) === partNumber);

        if (!alreadyQueued) {
            // Enrich product with pricing data if available
            const pricingData = product.pricingData || state.pricingData?.[product.ingramPartNumber];
            const enrichedProduct = { ...product, pricingData, customerDiscount: 0 };
            state.queuedProducts.push(enrichedProduct);
            addedProducts.push(enrichedProduct);
            addedCount++;
        }
    });

    // Teledynamics: swap in today's live prices (in the background; the
    // quote save re-checks anything this misses)
    if (addedProducts.some(p => p._source === 'teledynamics')) {
        applyTeledynamicsLivePrices(addedProducts).then(r => { if (r.updated) updateQueueUI(); });
    }

    // Clear current selection
    state.selectedProducts.clear();
    updateSelectedCount();

    // Uncheck all checkboxes
    document.querySelectorAll('#productsBody input[type="checkbox"]').forEach(cb => {
        cb.checked = false;
        cb.closest('tr').classList.remove('selected');
    });
    document.getElementById('selectAll').checked = false;

    // Refresh product display to show queued items as disabled
    if (state.currentProducts.length > 0) {
        displayProductsWithPricing(state.currentProducts, {
            totalRecords: state.totalRecords,
            page: state.currentPage,
            totalPages: state.totalPages
        });
    }

    updateQueueUI();
    document.querySelector('.queue-panel').scrollIntoView({ behavior: 'smooth', block: 'start' });

    if (addedCount > 0) {
        showStatus(`Added ${addedCount} product(s) to queue`, 'success');
    } else {
        showStatus('Products already in queue', 'info');
    }
}

function updateQueueItemQty(mpn, value) {
    const product = getActiveQueue().find(p => getProductKey(p) === mpn);
    if (!product) return;
    let qty = parseInt(value, 10);
    if (isNaN(qty) || qty < 1) qty = 1;
    if (qty > 9999) qty = 9999;
    product.qty = qty;
    try { if (typeof updateQueueTotals === 'function') updateQueueTotals(); } catch (e) { /* Task 4 */ }
}

function removeFromQueue(partNumber) {
    setActiveQueue(getActiveQueue().filter(p => getProductKey(p) !== partNumber));
    updateQueueUI();

    // Re-enable checkbox in products table if visible
    document.querySelectorAll('#productsBody input[type="checkbox"][disabled]').forEach(cb => {
        const row = cb.closest('tr');
        const productData = row.dataset.product;
        if (productData) {
            const product = JSON.parse(productData);
            const pn = getProductKey(product);
            if (pn === partNumber) {
                cb.disabled = false;
                cb.title = '';
                row.classList.remove('queued');
            }
        }
    });
}

function clearQueue() {
    setActiveQueue([]);
    updateQueueUI();

    // Re-enable all disabled checkboxes
    document.querySelectorAll('#productsBody input[type="checkbox"][disabled]').forEach(cb => {
        cb.disabled = false;
        cb.title = '';
        cb.closest('tr').classList.remove('queued');
    });

    showStatus('Queue cleared', 'info');
}

function getActiveQueue() {
    return state.searchMode === 'bulk' ? bulkState.queuedProducts : state.queuedProducts;
}

function setActiveQueue(newArray) {
    if (state.searchMode === 'bulk') {
        bulkState.queuedProducts = newArray;
    } else {
        state.queuedProducts = newArray;
    }
}

function getActivePricingMode() {
    return state.searchMode === 'bulk' ? bulkState.pricingMode : state.pricingMode;
}

function updateQueueTotals() {
    const totalQtyEl = document.getElementById('totalQty');
    const totalPriceEl = document.getElementById('totalPrice');
    const totalPriceLabelEl = document.getElementById('totalPriceLabel');
    if (!totalQtyEl || !totalPriceEl) return;

    const totalQty = getActiveQueue().reduce((sum, item) => sum + (item.qty || 1), 0);

    const totalPrice = getActiveQueue().reduce((sum, item) => {
        const qty = item.qty || 1;
        const msrp = item.pricingData?.pricing?.retailPrice || item.retailPrice || item.msrp || 0;
        const resellerPrice = item.resellerPrice || item.pricingData?.pricing?.customerPrice || null;
        const price = (getActivePricingMode() === 'reseller' && resellerPrice !== null) ? resellerPrice : msrp;
        return sum + (qty * price);
    }, 0);

    totalQtyEl.textContent = totalQty.toLocaleString();
    totalPriceEl.textContent = '$' + totalPrice.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    totalPriceLabelEl.textContent = getActivePricingMode() === 'reseller' ? 'Total Reseller' : 'Total MSRP';
}

function updateQueueUI() {
    const queueCount = getActiveQueue().length;

    document.getElementById('queueCount').textContent = queueCount;

    const queueEmpty = document.getElementById('queueEmpty');
    const queueList = document.getElementById('queueList');
    const queueFooter = document.getElementById('queueFooter');
    const clearQueueBtn = document.getElementById('clearQueueBtn');
    const queueOptions = document.getElementById('queueOptions');
    const queueTotals = document.getElementById('queueTotals');

    if (queueCount === 0) {
        queueEmpty.style.display = 'flex';
        queueList.style.display = 'none';
        queueFooter.style.display = 'none';
        clearQueueBtn.style.display = 'none';
        if (queueOptions) queueOptions.style.display = 'none';
        if (queueTotals) queueTotals.style.display = 'none';
    } else {
        queueEmpty.style.display = 'none';
        queueList.style.display = 'block';
        queueFooter.style.display = 'block';
        clearQueueBtn.style.display = 'block';
        if (queueOptions) queueOptions.style.display = 'block';
        if (queueTotals) queueTotals.style.display = 'flex';

        renderQueueItems();
        updateQueueTotals();
    }
}

function renderQueueItems() {
    const queueItems = document.getElementById('queueItems');
    queueItems.innerHTML = '';

    if (state.groupByManufacturer) {
        // Group products by manufacturer
        const groups = {};
        getActiveQueue().forEach(product => {
            const mfr = product.vendorName || product.manufacturer || 'Unknown';
            if (!groups[mfr]) {
                groups[mfr] = [];
            }
            groups[mfr].push(product);
        });

        // Render grouped (preserve insertion order, not alphabetical)
        Object.keys(groups).forEach(mfr => {
            // Add manufacturer header (draggable)
            const header = document.createElement('div');
            header.className = 'queue-mfr-group';
            header.innerHTML = '<span class="queue-mfr-group-left">' + escapeHtml(mfr) + '</span>' +
                    '<span class="queue-mfr-group-discount">' +
                        '<input type="number" class="mfr-discount-input" value="0" min="0" max="100" step="1" ' +
                            'placeholder="0" data-mfr="' + mfr.replace(/"/g, '&quot;') + '" ' +
                            'onclick="event.stopPropagation(); this.select()" ' +
                            'onkeydown="if(event.key===\'Enter\'){event.stopPropagation(); applyMfrDiscount(\'' + mfr.replace(/'/g, "\\'") + '\'); this.blur();}" ' +
                            'onblur="applyMfrDiscountIfNonZero(\'' + mfr.replace(/'/g, "\\'") + '\')">' +
                        '<span class="mfr-discount-pct">%</span>' +
                        '<button class="mfr-discount-apply" data-tooltip="Apply to group" onclick="event.stopPropagation(); applyMfrDiscount(\'' + mfr.replace(/'/g, "\\'") + '\')">' +
                            '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M5 13l4 4L19 7"/></svg>' +
                        '</button>' +
                    '</span>';
            header.style.display = 'flex';
            header.style.justifyContent = 'space-between';
            header.style.alignItems = 'center';
            header.style.textAlign = 'left';
            header.draggable = true;
            header.dataset.manufacturer = mfr;
            queueItems.appendChild(header);
                queueItems.insertAdjacentHTML('beforeend', createQueueColumnLabelsHTML());

            // Add items for this manufacturer
            groups[mfr].forEach((product, index) => {
                queueItems.appendChild(createQueueItemElement(product, index));
            });
        });
    } else {
        // Render flat list
        queueItems.insertAdjacentHTML('beforeend', createQueueColumnLabelsHTML());
        getActiveQueue().forEach((product, index) => {
            queueItems.appendChild(createQueueItemElement(product, index));
        });
    }
}

function createQueueItemElement(product, index) {
    const partNumber = getProductKey(product);
    const msrp = product.pricingData?.pricing?.retailPrice || product.retailPrice || product.msrp;
    const resellerPrice = product.resellerPrice || product.pricingData?.pricing?.customerPrice || null;
    const displayPrice = (getActivePricingMode() === 'reseller' && resellerPrice !== null) ? resellerPrice : msrp;
    const msrpDisplay = displayPrice
        ? `$${displayPrice.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`
        : '-';

    const li = document.createElement('li');
    li.className = 'queue-item';
    const submitError = state.submitErrors.get(partNumber);
    if (submitError) {
        li.classList.add('queue-item-error');
        li.title = 'Not added to quote: ' + submitError;
    }
    li.draggable = true;
    li.dataset.partNumber = partNumber;
    li.dataset.index = index;

    // Tooltip data
    const description = product.description || product.descriptionLine || '';
    const tooltipMsrp = msrp
        ? `$${Number(msrp).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`
        : '-';
    const tooltipReseller = resellerPrice
        ? `$${Number(resellerPrice).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`
        : 'N/A';

    // Minimal: drag handle, part number, price, remove button
    li.innerHTML = `
        <div class="queue-item-tooltip">
            <div class="tooltip-desc">${description}</div>
            <div class="tooltip-prices">
                <div class="tooltip-price-item">
                    <span class="tooltip-price-label">MSRP</span>
                    <span class="tooltip-price-value">${tooltipMsrp}</span>
                </div>
                <div class="tooltip-price-item">
                    <span class="tooltip-price-label">Reseller</span>
                    <span class="tooltip-price-value">${tooltipReseller}</span>
                </div>
            </div>
        </div>
        <div class="queue-item-drag">
            <svg width="9" height="9" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                <circle cx="9" cy="5" r="1"/><circle cx="9" cy="12" r="1"/><circle cx="9" cy="19" r="1"/>
                <circle cx="15" cy="5" r="1"/><circle cx="15" cy="12" r="1"/><circle cx="15" cy="19" r="1"/>
            </svg>
        </div>
        <input type="number" class="queue-item-qty" value="${product.qty || 1}" min="1" max="9999"
               onchange="updateQueueItemQty('${partNumber.replace(/'/g, "\\'")}', this.value)"
               onclick="event.stopPropagation()">
        <div class="queue-item-info">
            <div class="queue-item-part">${product.vendorPartNumber || '-'}</div>
        </div>
        ${state.searchMode === 'bulk'
            ? `<span class="queue-item-msrp-indicator">${product._msrpAdjusted
                ? (getActivePricingMode() === 'msrp'
                    ? `<span class="bulk-msrp-indicator bulk-msrp-${product._msrpDirection}">${product._msrpDirection === 'down' ? '▼' : '▲'}</span>`
                    : `<span class="bulk-msrp-dot bulk-msrp-${product._msrpDirection}">●</span>`)
                : ''}</span>`
            : ''}
        <div class="queue-item-price">${msrpDisplay}</div>
        <div class="queue-item-discount-wrap">
            <input type="number" class="queue-item-discount${product.customerDiscount > 0 ? ' has-value' : ''}" value="${product.customerDiscount || 0}" min="0" max="100" step="1" data-mpn="${partNumber}" onclick="event.stopPropagation(); this.select()" oninput="updateQueueItemDiscount('${partNumber.replace(/'/g, "\\'")}', this)" onblur="finalizeQueueItemDiscount('${partNumber.replace(/'/g, "\\'")}', this)">
            <span class="queue-item-discount-pct">%</span>
        </div>
        <button class="queue-item-remove" onclick="removeFromQueue('${partNumber}')" title="Remove">
            <svg width="9" height="9" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                <path d="M18 6 6 18M6 6l12 12"/>
            </svg>
        </button>
    `;

    return li;
}

// =====================================================
// MANUFACTURER NORMALIZATION
// =====================================================
async function normalizeManufacturer(name, distributor) {
    if (!name) return name;
    try {
        console.log(`[MfrNorm] Calling RPC for: "${name}" (${distributor})`);
        const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/normalize_manufacturer_name`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify({
                input_name: name,
                source_distributor: distributor
            })
        });
        console.log(`[MfrNorm] Response status: ${response.status}`);
        const result = await response.json();
        console.log(`[MfrNorm] Result: ${JSON.stringify(result)}`);
        if (response.ok && result) {
            console.log(`[MfrNorm] SUCCESS: "${name}" -> "${result}"`);
            return result;
        }
        console.log(`[MfrNorm] No result, returning original: "${name}"`);
        return name;
    } catch (error) {
        console.error('[MfrNorm] ERROR:', error);
        return name;
    }
}

// =====================================================
// MANUFACTURER RESOLUTION - BATCH RPC FUNCTIONS
// =====================================================

/**
 * Check manufacturer mappings in batch via Supabase RPC
 * @param {Array} manufacturers - Array of {name: string, distributor: string}
 * @returns {Promise<Array>} - Array of {name, distributor, found, canonical_name}
 */
async function checkManufacturerMappingsBatch(manufacturers) {
    if (!manufacturers || manufacturers.length === 0) return [];

    try {
        console.log('[MfrResolution] Checking mappings for:', manufacturers);
        const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/check_manufacturer_mappings_batch`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify({
                p_mappings: manufacturers
            })
        });

        if (!response.ok) {
            throw new Error(`RPC call failed: ${response.status}`);
        }

        const results = await response.json();
        console.log('[MfrResolution] Mapping check results:', results);
        return results || [];
    } catch (error) {
        console.error('[MfrResolution] Error checking mappings:', error);
        throw error;
    }
}

/**
 * Save manufacturer mappings in batch via Supabase RPC
 * @param {Array} mappings - Array of {distributor_name, canonical_name, source}
 * @returns {Promise<Object>} - {success: boolean, saved_count: number}
 */
async function saveManufacturerMappingsBatch(mappings) {
    if (!mappings || mappings.length === 0) return { success: true, saved_count: 0 };

    try {
        console.log('[MfrResolution] Saving mappings:', mappings);
        const response = await fetch(`${SUPABASE_URL}/rest/v1/rpc/save_manufacturer_mappings_batch`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            },
            body: JSON.stringify({
                p_mappings: mappings
            })
        });

        if (!response.ok) {
            throw new Error(`RPC call failed: ${response.status}`);
        }

        const result = await response.json();
        console.log('[MfrResolution] Save result:', result);
        return result || { success: false, saved_count: 0 };
    } catch (error) {
        console.error('[MfrResolution] Error saving mappings:', error);
        throw error;
    }
}

// =====================================================
// MANUFACTURER RESOLUTION - PANEL FUNCTIONS
// =====================================================

/**
 * Show the manufacturer resolution panel with unresolved manufacturers
 * @param {Array} unresolvedList - Array of {distributorName, distributor}
 * @returns {Promise} - Resolves with normalized map or rejects on cancel
 */
async function showMfrResolutionPanel(unresolvedList) {
    // If no prefetched manufacturers, try to fetch from Zoho directly
    if (state.prefetchedManufacturers.length === 0 && typeof ZOHO !== 'undefined') {
        console.log('[MfrResolution] No prefetched manufacturers, attempting direct Zoho fetch...');
        try {
            let allRecords = [];
            let page = 1;
            let hasMore = true;
            while (hasMore) {
                const response = await ZOHO.CRM.API.getAllRecords({
                    Entity: "Manufacturers",
                    sort_by: "Name",
                    sort_order: "asc",
                    per_page: 200,
                    page: page
                });
                if (response && response.data && Array.isArray(response.data)) {
                    allRecords = allRecords.concat(response.data);
                    hasMore = response.info && response.info.more_records;
                    page++;
                } else {
                    hasMore = false;
                }
            }
            state.prefetchedManufacturers = allRecords
                .map(record => record.Name || '')
                .filter(name => name.length > 0)
                .sort(compareNamesCaseInsensitive);
            console.log(`[MfrResolution] Fetched ${state.prefetchedManufacturers.length} manufacturers from Zoho (${page - 1} pages)`);
        } catch (error) {
            console.warn('[MfrResolution] Failed to fetch manufacturers from Zoho:', error);
        }
    }

    return new Promise((resolve, reject) => {
        state.unresolvedManufacturers = unresolvedList;
        state.mfrResolutions = new Map();
        state.mfrResolutionPromise = { resolve, reject };

        renderMfrResolutionTable();
        updateMfrResolutionStatus();

        // Initialize tooltip positioning after table is rendered
        initMfrResolutionTooltips();

        const panel = document.getElementById('mfrResolutionPanel');
        if (panel) {
            // In bulk mode, move panel into the bulk search area
            if (state.searchMode === 'bulk') {
                const anchor = document.getElementById('bulkMfrResolutionAnchor');
                if (anchor) anchor.appendChild(panel);
            }
            panel.style.display = 'block';
            panel.classList.remove('collapsed');
            panel.classList.remove('all-resolved');
            panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }

        const collapseBtn = document.getElementById('mfrCollapseBtn');
        if (collapseBtn) {
            collapseBtn.classList.remove('collapsed');
        }
    });
}

/**
 * Hide the manufacturer resolution panel
 */
function hideMfrResolutionPanel() {
    const panel = document.getElementById('mfrResolutionPanel');
    if (panel) {
        panel.style.display = 'none';
        // If panel was moved to bulk anchor, move it back to original location
        const bulkAnchor = document.getElementById('bulkMfrResolutionAnchor');
        if (bulkAnchor && bulkAnchor.contains(panel)) {
            // Move back to original parent (after the details-panel placeholder in single-search-panel)
            const singlePanel = document.querySelector('.single-search-panel');
            if (singlePanel) singlePanel.appendChild(panel);
        }
    }
    state.unresolvedManufacturers = [];
    state.mfrResolutions = new Map();
    state.mfrResolutionPromise = null;
}

/**
 * Toggle panel collapse state
 */
function toggleMfrPanelCollapse() {
    const panel = document.getElementById('mfrResolutionPanel');
    const collapseBtn = document.getElementById('mfrCollapseBtn');

    if (panel && collapseBtn) {
        panel.classList.toggle('collapsed');
        collapseBtn.classList.toggle('collapsed');
    }
}

/**
 * Render the resolution table rows with distributor group separators
 */
function renderMfrResolutionTable() {
    const tbody = document.getElementById('mfrResolutionTableBody');
    if (!tbody) return;

    // Debug: Log prefetchedManufacturers
    console.log('[MfrResolution] Rendering table with', state.prefetchedManufacturers.length, 'Zoho manufacturers');

    // Dropdown options rendered dynamically via shared panel when trigger is clicked

    // Group manufacturers by distributor for group separators
    let html = '';
    let currentDistributor = '';

    state.unresolvedManufacturers.forEach((mfr, index) => {
        // Debug: Log manufacturer data to verify correct fields
        console.log(`[MfrResolution] Row ${index}: name="${mfr.distributorName}", distributor="${mfr.distributor}"`);

        // Determine distributor label and class based on source
        const distributorLabel = (DISTRIBUTORS[mfr.distributor]?.name || mfr.distributor || 'Unknown').toUpperCase();
        const distributorClass = DISTRIBUTORS[mfr.distributor] ? mfr.distributor : 'unknown';

        // Add distributor group separator when distributor changes
        if (mfr.distributor !== currentDistributor) {
            currentDistributor = mfr.distributor;
            const count = state.unresolvedManufacturers.filter(m => m.distributor === currentDistributor).length;
            html += `
                <tr class="mfr-group-separator">
                    <td colspan="4">
                        <div class="mfr-group-label">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                                <path d="M20 7l-8-4-8 4m16 0l-8 4m8-4v10l-8 4m0-10L4 7m8 4v10M4 7v10l8 4"/>
                            </svg>
                            ${distributorLabel}
                            <span class="mfr-group-count">${count}</span>
                        </div>
                    </td>
                </tr>
            `;
        }

        // Add manufacturer row
        html += `
            <tr id="mfr-row-${index}" class="mfr-row">
                <td class="col-source">
                    <div class="mfr-distributor-cell">
                        <span class="mfr-name-cell">${escapeHtml(mfr.distributorName)}</span>
                    </div>
                </td>
                <td>
                    <div class="res-dropdown" id="mfr-res-dd-${index}">
                        <button type="button" class="res-dropdown-trigger" id="mfr-res-dd-trigger-${index}" onclick="toggleResDropdown('mfr', ${index})">
                            <span class="res-dropdown-text placeholder" id="mfr-res-dd-text-${index}">-- Select Common Name --</span>
                            <svg class="mfr-dropdown-arrow" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9l6 6 6-6"/></svg>
                        </button>
                    </div>
                    ${hasSimilarZohoManufacturer(mfr.distributorName) ? '' : `<div class="mfr-similar-hint">No "${escapeHtml(mfr.distributorName)}" in Zoho yet. Type the name under Create New and it will be added to Zoho with the product.</div>`}
                </td>
                <td class="td-or"></td>
                <td>
                    <div class="mfr-input-wrapper">
                        <input
                            type="text"
                            class="mfr-input"
                            id="mfr-input-${index}"
                            data-index="${index}"
                            placeholder="Enter new name..."
                            oninput="handleMfrInputChange(${index})"
                        />
                        <span id="mfr-status-${index}" class="mfr-row-status">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                                <path d="M5 12l5 5L20 7"/>
                            </svg>
                        </span>
                    </div>
                    <div id="mfr-similar-${index}" class="mfr-similar-hint" style="display:none;"></div>
                </td>
            </tr>
        `;
    });

    tbody.innerHTML = html;
}

/**
 * True when some Zoho manufacturer looks like this distributor name (one
 * contains the other, ignoring case and punctuation), e.g. "Araknis" and
 * "Araknis Networks". When nothing does, the dropdown has nothing to pick and
 * the row says to use Create New. Also true when the Zoho list didn't load,
 * since a separate warning covers that.
 */
function hasSimilarZohoManufacturer(name) {
    const zoho = state.prefetchedManufacturers || [];
    if (zoho.length === 0) return true;
    const norm = s => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const target = norm(name);
    if (!target) return true;
    return zoho.some(z => {
        const n = norm(z);
        return n && (n.includes(target) || (n.length >= 3 && target.includes(n)));
    });
}

/**
 * Handle text input change
 */
function handleMfrInputChange(index) {
    const input = document.getElementById(`mfr-input-${index}`);
    const row = document.getElementById(`mfr-row-${index}`);
    const status = document.getElementById(`mfr-status-${index}`);

    // Auto-convert to Title Case while preserving cursor position
    const cursorPos = input.selectionStart;
    const originalLength = input.value.length;
    input.value = toTitleCase(input.value);
    const newLength = input.value.length;
    input.setSelectionRange(cursorPos + (newLength - originalLength), cursorPos + (newLength - originalLength));

    if (input.value.trim()) {
        // Disable dropdown, clear its selection
        const dd = document.getElementById(`mfr-res-dd-${index}`);
        if (dd) dd.classList.add('dd-disabled');
        clearResDropdownSelection('mfr', index);
        state.mfrResolutions.set(index, { type: 'new', value: input.value.trim() });
        if (row) row.classList.add('row-valid');
        if (status) status.classList.add('show', 'valid');
    } else {
        // Re-enable dropdown
        const dd = document.getElementById(`mfr-res-dd-${index}`);
        if (dd) dd.classList.remove('dd-disabled');
        state.mfrResolutions.delete(index);
        if (row) row.classList.remove('row-valid');
        if (status) status.classList.remove('show', 'valid');
    }

    renderSimilarManufacturerHint(index, input.value);
    updateMfrResolutionStatus();
}

/**
 * Strip everything but letters/digits and lowercase, for loose name comparison
 */
function normalizeForCompare(str) {
    return (str || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

/**
 * First "word" of a name (splitting on space/comma/period/dash/parens), lowercased
 */
function firstNameWord(str) {
    return (str || '').trim().toLowerCase().split(/[\s,.\-()]+/)[0] || '';
}

/**
 * Find existing Zoho manufacturers that loosely match a typed "Create New" name,
 * so a user typing "Sony" when "Sony Electronics Inc." already exists gets a nudge
 * before creating a near-duplicate. Non-blocking — just a hint.
 */
function findSimilarManufacturers(typedName) {
    const typed = (typedName || '').trim();
    if (typed.length < 2) return [];
    const typedLower = typed.toLowerCase();
    const typedNorm = normalizeForCompare(typed);
    const typedFirst = firstNameWord(typed);
    if (!typedNorm) return [];

    return (state.prefetchedManufacturers || []).filter(existing => {
        const existingLower = existing.toLowerCase();
        if (existingLower === typedLower) return false;
        const existingNorm = normalizeForCompare(existing);
        const existingFirst = firstNameWord(existing);
        return existingNorm.startsWith(typedNorm) ||
               typedNorm.startsWith(existingNorm) ||
               (typedFirst.length >= 3 && typedFirst === existingFirst);
    }).slice(0, 4);
}

/**
 * Show/hide the "did you mean an existing manufacturer?" hint under the free-text input
 */
function renderSimilarManufacturerHint(index, typedName) {
    const hint = document.getElementById(`mfr-similar-${index}`);
    if (!hint) return;

    const matches = findSimilarManufacturers(typedName);
    if (matches.length === 0) {
        hint.style.display = 'none';
        hint.innerHTML = '';
        return;
    }

    const links = matches.map(name => {
        const esc = escapeHtml(name);
        return `<span class="mfr-similar-option" onclick="useSimilarManufacturer(${index}, '${esc.replace(/'/g, "\\'")}')">${esc}</span>`;
    }).join(', ');
    hint.innerHTML = `Already in Zoho: ${links} — click to use instead of creating new`;
    hint.style.display = '';
}

/**
 * User clicked a suggested existing manufacturer from the similarity hint —
 * treat it exactly like picking that name from the dropdown.
 */
function useSimilarManufacturer(index, value) {
    resDropdownState = { open: false, prefix: 'mfr', index };
    selectResDropdownOption(value);
    const hint = document.getElementById(`mfr-similar-${index}`);
    if (hint) { hint.style.display = 'none'; hint.innerHTML = ''; }
}

/**
 * Update the resolution status display
 */
function updateMfrResolutionStatus() {
    const total = state.unresolvedManufacturers.length;
    const resolved = state.mfrResolutions.size;
    const allResolved = resolved === total && total > 0;

    // Update count badge
    const countEl = document.getElementById('mfrUnresolvedCount');
    if (countEl) {
        countEl.textContent = total - resolved || total;
    }

    // Update status text
    const statusText = document.getElementById('mfrStatusText');
    if (statusText) {
        statusText.textContent = `${resolved} of ${total} resolved`;
    }

    // Update status dot
    const statusDot = document.getElementById('mfrStatusDot');
    if (statusDot) {
        statusDot.classList.toggle('complete', allResolved);
        statusDot.classList.toggle('incomplete', !allResolved);
    }

    // Update confirm button
    const confirmBtn = document.getElementById('mfrConfirmBtn');
    if (confirmBtn) {
        confirmBtn.disabled = !allResolved;
    }

    // Update panel border color when all resolved
    const panel = document.getElementById('mfrResolutionPanel');
    if (panel) {
        panel.classList.toggle('all-resolved', allResolved);
    }
}

/**
 * Cancel resolution - reject the promise and hide panel
 */
function cancelMfrResolution() {
    if (state.mfrResolutionPromise) {
        state.mfrResolutionPromise.reject(new Error('Resolution cancelled by user'));
    }
    hideMfrResolutionPanel();
    showStatus('Submission cancelled. Queue remains intact.', 'info');
}

/**
 * Confirm all resolutions - save to Supabase and resolve promise
 */
async function confirmMfrResolutions() {
    if (state.mfrResolutions.size !== state.unresolvedManufacturers.length) {
        showStatus('Please resolve all manufacturers before confirming', 'error');
        return;
    }

    // Disable button to prevent double-clicks
    const confirmBtn = document.getElementById('mfrConfirmBtn');
    if (confirmBtn) confirmBtn.disabled = true;

    showStatus('Saving manufacturer mappings...', 'loading');

    try {
        // Build the mapping list for batch save
        const mappingsToSave = [];
        const normalizedMap = new Map();

        for (const [index, resolution] of state.mfrResolutions) {
            const mfr = state.unresolvedManufacturers[index];
            const canonicalName = resolution.value;
            const source = mfr.distributor;

            // Add to mappings to save
            mappingsToSave.push({
                distributor_name: mfr.distributorName,
                canonical_name: canonicalName,
                distributor: source
            });

            // Add to normalized map for immediate use
            normalizedMap.set(mfr.distributorName, canonicalName);
        }

        // Save to Supabase
        const saveResult = await saveManufacturerMappingsBatch(mappingsToSave);

        if (saveResult.success || saveResult.saved_count >= 0) {
            console.log(`[MfrResolution] Saved ${saveResult.saved_count} mappings`);

            // Refresh manufacturer mappings reference panel so new mappings appear
            loadManufacturerMappings().then(() => renderMfrMappingsTable());

            // Hide panel and resolve promise with the normalized map.
            // hideMfrResolutionPanel() clears state.mfrResolutionPromise, so
            // keep a reference first - otherwise the waiting caller never continues.
            const pending = state.mfrResolutionPromise;
            hideMfrResolutionPanel();

            if (pending) {
                pending.resolve(normalizedMap);
            }

            showStatus(`Saved ${saveResult.saved_count} manufacturer mapping(s). Continuing...`, 'success');
        } else {
            throw new Error('Failed to save mappings');
        }
    } catch (error) {
        console.error('[MfrResolution] Error confirming resolutions:', error);
        showStatus('Error saving mappings: ' + error.message, 'error');
        // Re-enable button on error
        if (confirmBtn) confirmBtn.disabled = false;
    }
}

/**
 * Escape HTML for safe rendering
 */
function escapeHtml(text) {
    if (!text) return '';
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}

/**
 * Alphabetical, ignoring case. Plain .sort() puts every capital before every
 * lowercase letter, so "ADI PRO" landed above "Absen" instead of beside "Adi Global".
 */
function compareNamesCaseInsensitive(a, b) {
    return a.localeCompare(b, undefined, { sensitivity: 'base' });
}

/**
 * Convert string to Title Case (first letter of each word capitalized, rest lowercase)
 */
function toTitleCase(str) {
    if (!str) return '';
    return str.toLowerCase().replace(/(?:^|\s)\S/g, char => char.toUpperCase());
}

// =====================================================
// MANUFACTURER MAPPINGS REFERENCE PANEL
// =====================================================

/**
 * Load manufacturer mappings from Supabase
 */
async function loadManufacturerMappings() {
    try {
        console.log('[MfrMappings] Loading manufacturer mappings from Supabase...');
        const response = await fetch(`${SUPABASE_URL}/rest/v1/manufacturer_mappings?select=*&order=canonical_name`, {
            headers: {
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`,
                'Cache-Control': 'no-cache'
            },
            cache: 'no-store'
        });

        if (!response.ok) {
            throw new Error(`Failed to load mappings: ${response.status}`);
        }

        state.manufacturerMappingsData = await response.json();
        console.log(`[MfrMappings] Loaded ${state.manufacturerMappingsData.length} mappings`);
    } catch (error) {
        console.error('[MfrMappings] Error loading mappings:', error);
        state.manufacturerMappingsData = [];
    }
}

/**
 * Toggle the manufacturer mappings panel visibility
 */
function toggleMfrMappingsPanel() {
    const isBulk = state.searchMode === 'bulk';
    const panel = document.getElementById(isBulk ? 'bulkMfrMappingsPanel' : 'mfrMappingsPanel');
    const singleBtn = document.getElementById('mfrMappingsBtn');
    const bulkBtn = document.getElementById('bulkMfrMappingsBtn');

    if (!panel) return;

    const isVisible = panel.style.display !== 'none';

    if (isVisible) {
        panel.style.display = 'none';
        singleBtn?.classList.remove('active');
        bulkBtn?.classList.remove('active');
    } else {
        renderMfrMappingsTable(isBulk);
        panel.style.display = 'block';
        if (isBulk) {
            bulkBtn?.classList.add('active');
        } else {
            singleBtn?.classList.add('active');
        }
        panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
}

/**
 * Render the manufacturer mappings table
 */
function renderMfrMappingsTable(isBulk) {
    const tbody = document.getElementById(isBulk ? 'bulkMfrMappingsTableBody' : 'mfrMappingsTableBody');
    const countEl = document.getElementById(isBulk ? 'bulkMfrMappingsCount' : 'mfrMappingsCount');
    if (!tbody) return;

    const data = state.manufacturerMappingsData || [];
    if (countEl) countEl.textContent = data.length;

    function renderAliasCell(aliases, tagClass) {
        if (!aliases || aliases.length === 0) {
            return '<td><span class="mfr-mappings-no-alias">--</span></td>';
        }
        const tags = aliases.map(a => '<span class="mfr-alias-tag ' + tagClass + '">' + escapeHtml(a) + '</span>').join('');
        return '<td><div class="mfr-alias-tags">' + tags + '</div></td>';
    }

    tbody.innerHTML = data.map(function(mapping) {
        return '<tr>' +
            '<td><span style="font-weight:600">' + escapeHtml(mapping.canonical_name) + '</span></td>' +
            renderAliasCell(mapping.ingram_micro_aliases, 'mfr-alias-tag-ingram') +
            renderAliasCell(mapping.td_synnex_aliases, 'mfr-alias-tag-synnex') +
            renderAliasCell(mapping.adi_global_aliases, 'mfr-alias-tag-adi') +
            '</tr>';
    }).join('');
}

/**
 * Initialize vertical resize for mappings panel
 */
function initMfrMappingsResize() {
    const resizeHandle = document.getElementById('mfrMappingsResize');
    const container = document.getElementById('mfrMappingsTableContainer');

    if (!resizeHandle || !container) return;

    let isResizing = false;
    let startY = 0;
    let startHeight = 0;

    resizeHandle.addEventListener('mousedown', (e) => {
        isResizing = true;
        startY = e.clientY;
        startHeight = container.offsetHeight;
        document.body.style.cursor = 'ns-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isResizing) return;
        const deltaY = e.clientY - startY;
        const newHeight = Math.max(80, Math.min(400, startHeight + deltaY));
        container.style.maxHeight = newHeight + 'px';
    });

    document.addEventListener('mouseup', () => {
        if (isResizing) {
            isResizing = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });

    // Also init bulk mappings resize
    const bulkResizeHandle = document.getElementById('bulkMfrMappingsResize');
    const bulkContainer = document.getElementById('bulkMfrMappingsTableContainer');

    if (bulkResizeHandle && bulkContainer) {
        let isBulkResizing = false;
        let bulkStartY = 0;
        let bulkStartHeight = 0;

        bulkResizeHandle.addEventListener('mousedown', (e) => {
            isBulkResizing = true;
            bulkStartY = e.clientY;
            bulkStartHeight = bulkContainer.offsetHeight;
            document.body.style.cursor = 'ns-resize';
            document.body.style.userSelect = 'none';
            e.preventDefault();
        });

        document.addEventListener('mousemove', (e) => {
            if (!isBulkResizing) return;
            const deltaY = e.clientY - bulkStartY;
            const newHeight = Math.max(80, Math.min(400, bulkStartHeight + deltaY));
            bulkContainer.style.maxHeight = newHeight + 'px';
        });

        document.addEventListener('mouseup', () => {
            if (isBulkResizing) {
                isBulkResizing = false;
                document.body.style.cursor = '';
                document.body.style.userSelect = '';
            }
        });
    }
}

// ============================================
// CUSTOMER DISCOUNT % — Queue Enhancement
// ============================================

// Clamp discount to integer 0-100, default 0
function clampDiscount(val) {
    var n = parseInt(val, 10);
    if (isNaN(n) || n < 0) return 0;
    if (n > 100) return 100;
    return Math.floor(n);
}

// Update per-row discount on input
function updateQueueItemDiscount(mpn, inputEl) {
    var queue = getActiveQueue();
    var product = queue.find(function(p) {
        return getProductKey(p) === mpn;
    });
    if (!product) return;
    if (inputEl.value === '') return;
    var val = clampDiscount(inputEl.value);
    product.customerDiscount = val;
    inputEl.classList.toggle('has-value', val > 0);
}

// Finalize per-row discount on blur (default empty to 0)
function finalizeQueueItemDiscount(mpn, inputEl) {
    var queue = getActiveQueue();
    var product = queue.find(function(p) {
        return getProductKey(p) === mpn;
    });
    if (!product) return;
    product.customerDiscount = clampDiscount(inputEl.value);
    inputEl.value = product.customerDiscount;
    inputEl.classList.toggle('has-value', product.customerDiscount > 0);
}

// Apply discount to ALL products in queue
function applyAllDiscount() {
    var input = document.getElementById('discountApplyAllInput');
    var val = clampDiscount(input.value);
    input.value = val;
    var queue = getActiveQueue();
    queue.forEach(function(p) { p.customerDiscount = val; });

    // Update all per-row inputs
    document.querySelectorAll('.queue-item-discount').forEach(function(el) {
        el.value = val;
        el.classList.toggle('has-value', val > 0);
        flashQueueItem(el.closest('.queue-item'));
    });

    // Sync mfr header inputs
    document.querySelectorAll('.mfr-discount-input').forEach(function(el) {
        el.value = val;
    });
}

// Apply discount to a single manufacturer group
function applyMfrDiscount(mfr) {
    var headerInput = document.querySelector('.mfr-discount-input[data-mfr="' + mfr.replace(/"/g, '\\"') + '"]');
    if (!headerInput) return;
    var val = clampDiscount(headerInput.value);
    headerInput.value = val;
    var queue = getActiveQueue();
    queue.forEach(function(p) {
        var pMfr = p.vendorName || p.manufacturer || 'Unknown';
        if (pMfr === mfr) {
            p.customerDiscount = val;
        }
    });

    // Update matching per-row inputs
    document.querySelectorAll('.queue-item-discount').forEach(function(el) {
        var itemMpn = el.getAttribute('data-mpn');
        var product = queue.find(function(p) {
            return getProductKey(p) === itemMpn;
        });
        if (product) {
            var pMfr = product.vendorName || product.manufacturer || 'Unknown';
            if (pMfr === mfr) {
                el.value = val;
                el.classList.toggle('has-value', val > 0);
                flashQueueItem(el.closest('.queue-item'));
            }
        }
    });
}

// Auto-apply mfr discount on blur (only if non-zero)
function applyMfrDiscountIfNonZero(mfr) {
    var headerInput = document.querySelector('.mfr-discount-input[data-mfr="' + mfr.replace(/"/g, '\\"') + '"]');
    if (!headerInput) return;
    var val = clampDiscount(headerInput.value);
    headerInput.value = val;
    if (val > 0) {
        applyMfrDiscount(mfr);
    }
}

// Reset ALL discounts to 0
function clearAllDiscounts() {
    var input = document.getElementById('discountApplyAllInput');
    if (input) input.value = 0;
    var queue = getActiveQueue();
    queue.forEach(function(p) { p.customerDiscount = 0; });

    document.querySelectorAll('.queue-item-discount').forEach(function(el) {
        el.value = 0;
        el.classList.remove('has-value');
        flashQueueItem(el.closest('.queue-item'));
    });

    document.querySelectorAll('.mfr-discount-input').forEach(function(el) {
        el.value = 0;
    });
}

// Flash animation on queue item
function flashQueueItem(el) {
    if (!el) return;
    el.classList.remove('discount-flash');
    void el.offsetWidth;
    el.classList.add('discount-flash');
}

// Toggle discount field visibility (eye icon)
function toggleDiscountVisibility() {
    var panel = document.querySelector('.queue-panel');
    var toggleBtn = document.getElementById('discountVisibilityToggle');
    var eyeOpen = document.getElementById('discountEyeOpen');
    var eyeClosed = document.getElementById('discountEyeClosed');
    if (!panel || !toggleBtn) return;

    var isHidden = panel.classList.toggle('discount-fields-hidden');
    toggleBtn.classList.toggle('fields-hidden', isHidden);
    if (eyeOpen) eyeOpen.style.display = isHidden ? 'none' : '';
    if (eyeClosed) eyeClosed.style.display = isHidden ? '' : 'none';
}

// Generate column labels HTML for queue
function createQueueColumnLabelsHTML() {
    return '<div class="queue-column-labels">' +
        '<span class="queue-col-label queue-col-label-drag"></span>' +
        '<span class="queue-col-label queue-col-label-qty">QTY</span>' +
        '<span class="queue-col-label queue-col-label-part"></span>' +
        '<span class="queue-col-label queue-col-label-indicator"></span>' +
        '<span class="queue-col-label queue-col-label-price"></span>' +
        '<span class="queue-col-label queue-col-label-disc">CUST DISC %</span>' +
        '<span class="queue-col-label queue-col-label-pct-spacer"></span>' +
        '<span class="queue-col-label queue-col-label-remove"></span>' +
        '</div>';
}

async function submitQueue() {
    console.log('[SubmitQueue] Function called');

    if (state.submitInProgress) return;
    hideSubmitErrors();

    if (getActiveQueue().length === 0) {
        showStatus('No products in queue', 'error');
        return;
    }

    showStatus('Checking manufacturer mappings...', 'loading');
    console.log(`[SubmitQueue] Processing ${getActiveQueue().length} products`);

    // Step 1: Extract unique manufacturers from queued products
    const uniqueManufacturers = new Map();
    for (const product of getActiveQueue()) {
        const mfr = product.vendorName || product.manufacturer;
        const distributor = product._source || 'ingram';
        if (mfr && !uniqueManufacturers.has(mfr)) {
            uniqueManufacturers.set(mfr, distributor);
        }
    }
    console.log('[SubmitQueue] Unique manufacturers:', Array.from(uniqueManufacturers.keys()));

    // Step 2: Check mappings in batch via Supabase RPC
    const manufacturerList = Array.from(uniqueManufacturers.entries()).map(([name, distributor]) => ({
        name: name,
        distributor: distributor
    }));

    let mappingResults = [];
    try {
        mappingResults = await checkManufacturerMappingsBatch(manufacturerList);
    } catch (error) {
        console.error('[SubmitQueue] Error checking mappings:', error);
        showStatus('Error checking manufacturer mappings: ' + error.message, 'error');
        return;
    }

    // Step 3: Separate resolved vs. unresolved
    const normalizedMap = new Map();
    const unresolvedList = [];

    for (const result of mappingResults) {
        // RPC returns: distributor_name, distributor_source, found, canonical_name, suggested_name
        if (result.found) {
            normalizedMap.set(result.distributor_name, result.canonical_name);
        } else {
            unresolvedList.push({
                distributorName: result.distributor_name,
                distributor: result.distributor_source
            });
        }
    }

    console.log('[SubmitQueue] Resolved:', Object.fromEntries(normalizedMap));
    console.log('[SubmitQueue] Unresolved:', unresolvedList);

    // Step 4: If any unresolved, show resolution panel and wait
    if (unresolvedList.length > 0) {
        console.log('[SubmitQueue] Showing resolution panel for', unresolvedList.length, 'manufacturers');

        // Check if we have pre-fetched manufacturers
        if (state.prefetchedManufacturers.length === 0) {
            showStatus('Warning: No Zoho manufacturers available. You may only create new names.', 'info');
        }

        try {
            // Wait for user to resolve all manufacturers
            const userResolutions = await showMfrResolutionPanel(unresolvedList);

            // Merge user resolutions into normalizedMap
            for (const [distributorName, canonicalName] of userResolutions) {
                normalizedMap.set(distributorName, canonicalName);
            }

            console.log('[SubmitQueue] After resolution, normalizedMap:', Object.fromEntries(normalizedMap));
        } catch (error) {
            // User cancelled
            console.log('[SubmitQueue] Resolution cancelled by user');
            return;
        }
    }

    // Step 5: Format products with normalized manufacturers
    // Teledynamics: quote with today's live price (cost + MSRP), not the
    // nightly import's. Anything priced live in the last 10 minutes is kept.
    if (getActiveQueue().some(p => p._source === 'teledynamics')) {
        showStatus('Getting live Teledynamics prices...', 'loading');
        const tdLive = await applyTeledynamicsLivePrices(getActiveQueue(), 10 * 60 * 1000);
        if (tdLive.updated) updateQueueUI();
        if (tdLive.failed) console.warn('[SubmitQueue] Teledynamics live prices unavailable - quoting nightly prices');
    }

    showStatus('Preparing products for submission...', 'loading');

    // Normalize bulk products to single-mode shape for formatting
    let productsToFormat = getActiveQueue();
    if (state.searchMode === 'bulk') {
        productsToFormat = productsToFormat.map(product => {
            // Engineering Quotes items are already full single-mode products
            // (from the distributor mappers) - re-mapping them would drop the
            // manufacturer and distributor SKUs
            if (product._fullyMapped) return product;

            const raw = product._rawRpcRow;
            const dist = product._source || state.currentDistributor;

            if (raw) {
                // Use existing mappers to get single-mode shape
                let mapped;
                switch (dist) {
                    case 'tdsynnex':
                    case 'sonypro':
                    case 'sonyconsumer':
                        mapped = mapTDSynnexProduct(raw, dist); break;
                    case 'adi': mapped = mapADIGlobalProduct(raw); break;
                    case 'teledynamics': mapped = mapTeledynamicsProduct(raw); break;
                    case 'vendordirect': mapped = mapVendorDirectProduct(raw); break;
                    case 'almo': mapped = mapAlmoProduct(raw); break;
                    case 'dandh': mapped = mapDandhProduct(raw); break;
                    default: mapped = {
                        ingramPartNumber: raw.ingram_part_number || product._fileVpn || product.mpn || '',
                        vendorPartNumber: raw.vendor_part_number || raw.manufacturer_part_number || '',
                        vendorName: raw.manufacturer || raw.vendor_name || '',
                        description: raw.description_line_1 || raw.description || '',
                        category: raw.category || '',
                        subCategory: raw.subcategory || '',
                        retailPrice: parseFloat(raw.retail_price) || 0,
                        pricingData: { pricing: { retailPrice: parseFloat(raw.retail_price) || 0, customerPrice: parseFloat(raw.customer_price) || null } },
                        upcCode: raw.upc || '',
                        productType: raw.im_product_type || '',
                        _source: 'ingram'
                    };
                }
                mapped.qty = product.qty || 1;
                    mapped.customerDiscount = product.customerDiscount || 0;
                mapped.resellerPrice = product.resellerPrice || null;
                // For mapped products, ensure resellerPrice is accessible for the formatter
                if (!mapped.resellerPrice && raw) {
                    mapped.resellerPrice = parseFloat(raw.contract_price || raw.reseller_price || raw.customer_price || raw.unit_cost) || null;
                }
                // Overlay spreadsheet MSRP so it flows through to Zoho
                if (product.msrp !== null && product.msrp !== undefined) {
                    mapped.retailPrice = product.msrp;
                    if (mapped.pricingData && mapped.pricingData.pricing) {
                        mapped.pricingData.pricing.retailPrice = product.msrp;
                    }
                }
                return mapped;
            } else {
                // Fallback: build minimal shape from bulk fields
                return {
                    vendorPartNumber: product.mpn || product.vendorPartNumber || '',
                    vendorName: product.manufacturer || product.vendorName || '',
                    description: product.description || '',
                    retailPrice: product.msrp || 0,
                    pricingData: { pricing: { retailPrice: product.msrp, customerPrice: product.resellerPrice } },
                    resellerPrice: product.resellerPrice || null,
                    _source: product._source || state.currentDistributor,
                    qty: product.qty || 1,
                        customerDiscount: product.customerDiscount || 0,
                    ...(dist === 'ingram' && { ingramPartNumber: product._fileVpn || product.vpn || product.mpn || '' }),
                    ...(isTdFamily(dist) && { tdSynnexSkuNumber: product.vpn || '', distributorPartNumber: product.vpn || '' }),
                    ...(dist === 'adi' && { adiSku: product.vpn || '', distributorPartNumber: product.vpn || '' }),
                    ...(dist === 'teledynamics' && { teledynamicsPn: product.vpn || '', distributorPartNumber: product.vpn || '' }),
                    ...(dist === 'almo' && { almoSku: product.vpn || '', distributorPartNumber: product.vpn || '' }),
                    ...(dist === 'dandh' && { dandhItemNumber: product.vpn || '', distributorPartNumber: product.vpn || '' }),
                    ...(dist === 'vendordirect' && { distributorPartNumber: product.mpn || '' }),
                };
            }
        });
    }

    const productsWithMissingMfr = [];

    // Vendor Direct only: vendor chosen per Vendor Direct manufacturer name on
    // the admin Name Resolution page (Client Script v1.27+ applies it).
    let vdVendorOverrides = new Map();
    if (productsToFormat.some(p => p._source === 'vendordirect')) {
        try {
            vdVendorOverrides = await loadVdVendorOverrides();
        } catch (err) {
            console.warn('[SubmitQueue] Vendor overrides unavailable, using manufacturer defaults:', err);
        }
    }

    const formattedProducts = productsToFormat.map(product => {
        const pricingData = product.pricingData || state.pricingData?.[product.ingramPartNumber] || {};
        const msrp = pricingData?.pricing?.retailPrice || product.retailPrice || null;
        const originalMfr = product.vendorName || product.manufacturer;
        const normalizedMfr = normalizedMap.get(originalMfr) || originalMfr;

        // Defensive check: Track products with missing manufacturer
        if (!normalizedMfr) {
            const sku = product.vendorPartNumber || product.ingramPartNumber || 'Unknown SKU';
            console.error(`[SubmitQueue] Missing manufacturer for product: ${sku}`, {
                vendorName: product.vendorName,
                stateManufacturer: state.manufacturer,
                originalMfr,
                normalizedMfr,
                product
            });
            productsWithMissingMfr.push(sku);
        }

        // TD Synnex format (also Sony Pro / Sony Consumer, which are TD SYNNEX
        // accounts: same Zoho fields, but their own Last_Sync_Source so the
        // Client Script uses their Deluge function and vendor)
        if (isTdFamily(product._source)) {
            return {
                Product_Code: product.vendorPartNumber || '',
                Product_Name: product.description || '',
                Manufacturer: normalizedMfr,
                TDSynnex_SKU: product.distributorPartNumber || '',
                Replacement_SKU: (product.replacementSku && product.replacementSku.trim() && !/^[\r\n]+$/.test(product.replacementSku)) ? product.replacementSku.trim() : 'None',
                MSRP: msrp,
                // Customer_Price MUST match what the queue displays as reseller price — no transformation
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || product.contractPrice || product.unitCost || null,
                Category_Level_1: product.category || state.category || '',
                Category_Level_2: product.subCategory || state.subcategory || '',
                Category_Level_3: product.cat3 || state.cat3 || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: TD_FAMILY[product._source].syncSource,
                UNSPSC_Commodity: product.commodityName || '',
                Kit_or_Standalone: product.kitStandaloneFlag === 'K' ? 'Yes' : 'No',
                Quantity: product.qty || 1,
                        Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // ADI Global format
        if (product._source === 'adi') {
            return {
                Product_Code: product.vendorPartNumber || '',
                Product_Name: quoteProductName(product),
                Manufacturer: normalizedMfr,
                ADI_SKU: product.adiSku || product.distributorPartNumber || '',
                MSRP: msrp,
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
                ADI_Category_1: product.category || '',
                ADI_Category_2: product.category2 || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: 'ADI Global',
                Quantity: product.qty || 1,
                Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // D&H format (Product_Code = manufacturer part #, like TD SYNNEX; the
        // D&H item number goes to the Product's D&H SKU field)
        if (product._source === 'dandh') {
            return {
                Product_Code: product.vendorPartNumber || product.dandhItemNumber || '',
                Product_Name: product.description || '',
                Manufacturer: normalizedMfr,
                DandH_SKU: product.dandhItemNumber || product.distributorPartNumber || '',
                MSRP: msrp,
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
                DandH_Category_1: product.category || '',
                DandH_Category_2: product.category2 || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: 'D&H',
                Quantity: product.qty || 1,
                Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // Teledynamics format
        if (product._source === 'teledynamics') {
            return {
                Product_Code: product.teledynamicsPn || product.vendorPartNumber || '',
                Product_Name: product.description || '',
                Manufacturer: normalizedMfr,
                Teledynamics_SKU: product.teledynamicsPn || '',
                MSRP: msrp,
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
                Teledynamics_Category_1: product.category || '',
                Teledynamics_Category_2: product.category2 || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: 'Teledynamics',
                Quantity: product.qty || 1,
                Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // Almo format
        if (product._source === 'almo') {
            return {
                Product_Code: product.almoSku || product.vendorPartNumber || '',
                Product_Name: product.description || '',
                Manufacturer: normalizedMfr,
                Almo_SKU: product.almoSku || '',
                MSRP: msrp,
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
                Almo_Category_1: product.category || '',
                Almo_Category_2: product.category2 || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: 'Almo',
                Quantity: product.qty || 1,
                Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // Vendor Direct format
        if (product._source === 'vendordirect') {
            const vdVendor = vdVendorOverrides.get(String(originalMfr || '').toLowerCase());
            return {
                ...(vdVendor && { Vendor_Override_Id: vdVendor.id, Vendor_Override_Name: vdVendor.name }),
                Product_Code: product.vendorPartNumber || '',
                Product_Name: quoteProductName(product),
                Manufacturer: normalizedMfr,
                MSRP: msrp,
                Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
                Vendor_Direct_Category: product.category || '',
                UPC: product.upcCode || '',
                Description: product.extraDescription || '',
                Last_Sync_Source: 'Vendor Direct',
                Quantity: product.qty || 1,
                Customer_Discount: parseInt(product.customerDiscount) || 0
            };
        }

        // Ingram Micro format (default)
        return {
            Product_Code: product.vendorPartNumber || '',
            Product_Name: product.description || '',
            Manufacturer: normalizedMfr,
            Ingram_Micro_SKU: product.ingramPartNumber || '',
            Replacement_SKU: (product.replacementSku && product.replacementSku.trim() && !/^[\r\n]+$/.test(product.replacementSku)) ? product.replacementSku.trim() : 'None',
            MSRP: msrp,
            // Customer_Price MUST match what the queue displays as reseller price — no transformation
            Customer_Price: product.resellerPrice || pricingData?.pricing?.customerPrice || null,
            Category: product.category || state.category || '',
            Subcategory: product.subCategory || state.subcategory || '',
            UPC: pricingData?.upc || product.upcCode || '',
            Description: product.extraDescription || pricingData?.description || '',
            Last_Sync_Source: 'Ingram Micro',
            IM_Product_Type: product.productType || '',
            Kit_or_Standalone: pricingData?.bundlePartIndicator ? 'Yes' : 'No',
            Quantity: product.qty || 1,
                        Customer_Discount: parseInt(product.customerDiscount) || 0
        };
    });

    console.log('[SubmitQueue] Formatted products:', formattedProducts);
    console.log('[SubmitQueue] Manufacturer values:', formattedProducts.map(p => p.Manufacturer));

    // Prevent submission if any products have missing manufacturer
    if (productsWithMissingMfr.length > 0) {
        const errorMsg = `Cannot submit: Missing manufacturer for SKU(s): ${productsWithMissingMfr.join(', ')}. Please try re-searching for these products.`;
        console.error('[SubmitQueue] Aborting submission due to missing manufacturers:', productsWithMissingMfr);
        showStatus(errorMsg, 'error');
        return;
    }

    // Step 6: Create/update every product in Zoho BEFORE closing, so a failure is
    // reported here with the queue still intact instead of inside the Client
    // Script after the widget is gone.
    if (typeof $Client === 'undefined') {
        console.log('[SubmitQueue] Standalone mode - would send:', formattedProducts);
        showStatus(`Queued ${formattedProducts.length} products (standalone mode)`, 'info');
        return;
    }

    if (!ZOHO_PRESAVE_ENABLED) {
        closeWithProducts(formattedProducts);
        return;
    }

    const queueKeys = getActiveQueue().map(getProductKey);
    setSubmitBusy(true);
    let failures;
    try {
        failures = await preflightZohoProducts(formattedProducts, queueKeys);
    } finally {
        setSubmitBusy(false);
    }

    if (failures.length > 0) {
        showSubmitErrors(failures, formattedProducts);
        return;
    }

    closeWithProducts(formattedProducts);
}

// =====================================================
// PRE-CLOSE PRODUCT UPSERT
// =====================================================
// Off until the create-*-product Deluge functions accept the widget's call.
// They read each field from crmAPIRequest "params" (how the Client Script's
// ZDK.Apps.CRM.Functions.execute sends them), but ZOHO.CRM.FUNCTIONS.execute
// sends one JSON "arguments" value, so every product failed with
// "Missing manufacturer_part_number". While off, Add to Quote hands the queue
// straight to the Client Script (v1.26 reports per-SKU failures itself).
const ZOHO_PRESAVE_ENABLED = false;

// Same Deluge functions the Client Script calls, keyed by Last_Sync_Source.
const ZOHO_UPSERT_FUNCTIONS = {
    'Ingram Micro': 'createingramproduct',
    'TD SYNNEX': 'createtdsynnexproduct',
    'TD SYNNEX (Sony Pro)': 'create_sonypro_product',
    'TD SYNNEX (Sony Consumer)': 'create_sonyconsumer_product',
    'ADI Global': 'createadiglobalproduct',
    'Almo': 'create_almo_product',
    'Teledynamics': 'create_teledynamics_product',
    'D&H': 'create_dandh_product',
    'Vendor Direct': 'createvendordirectproduct'
};
const ZOHO_UPSERT_TIMEOUT_MS = 60000;
const LAST_SUBMISSION_KEY = 'cv_last_submission';
const LAST_SUBMISSION_MAX_AGE_MS = 24 * 60 * 60 * 1000;

// Mirrors the productData the Client Script sends. Free-text fields the Deluge
// functions run through zoho.encryption.urlDecode are URI-encoded so "+", "%"
// and "#" survive the round trip.
function buildUpsertPayload(p) {
    const str = v => (v === null || v === undefined) ? '' : String(v);
    const enc = v => encodeURIComponent(str(v));
    return {
        manufacturer_part_number: str(p.Product_Code),
        manufacturer_name: str(p.Manufacturer),
        product_name: enc(p.Product_Name),
        msrp: str(p.MSRP),
        customer_price: str(p.Customer_Price),
        description: enc(p.Description),
        upc: str(p.UPC),
        last_sync_source: str(p.Last_Sync_Source),
        ingram_micro_sku: str(p.Ingram_Micro_SKU),
        category: enc(p.Category),
        subcategory: enc(p.Subcategory),
        im_product_type: str(p.IM_Product_Type),
        tdsynnex_sku: str(p.TDSynnex_SKU),
        category_level_1: enc(p.Category_Level_1),
        category_level_2: enc(p.Category_Level_2),
        category_level_3: enc(p.Category_Level_3),
        adi_sku: str(p.ADI_SKU),
        category_1: enc(p.ADI_Category_1),
        category_2: enc(p.ADI_Category_2),
        almo_sku: str(p.Almo_SKU),
        almo_category_1: enc(p.Almo_Category_1),
        almo_category_2: enc(p.Almo_Category_2),
        teledynamics_pn: str(p.Teledynamics_SKU),
        teledynamics_category_1: enc(p.Teledynamics_Category_1),
        teledynamics_category_2: enc(p.Teledynamics_Category_2),
        dandh_sku: str(p.DandH_SKU),
        dandh_category_1: enc(p.DandH_Category_1),
        dandh_category_2: enc(p.DandH_Category_2),
        vendor_direct_category: str(p.Vendor_Direct_Category),
        unspsc_commodity: str(p.UNSPSC_Commodity),
        kit_or_standalone: str(p.Kit_or_Standalone),
        replacement_sku: enc(p.Replacement_SKU)
    };
}

// Pull a readable reason out of a Deluge failure map; "details" is often a
// stringified CRM API error like {"code":"DUPLICATE_DATA","message":"..."}.
function describeUpsertFailure(result) {
    let reason = result.error || 'Unknown error';
    if (result.details) {
        let detail = String(result.details);
        try {
            const parsed = JSON.parse(detail);
            const d = Array.isArray(parsed) ? parsed[0] : parsed;
            if (d && (d.code || d.message)) detail = [d.code, d.message].filter(Boolean).join(': ');
        } catch (e) { /* not JSON, use as-is */ }
        reason += ' - ' + (detail.length > 200 ? detail.slice(0, 200) + '...' : detail);
    }
    return reason;
}

async function runZohoUpsert(fnName, payload) {
    let timer;
    const timeout = new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error(`Timed out after ${ZOHO_UPSERT_TIMEOUT_MS / 1000}s`)), ZOHO_UPSERT_TIMEOUT_MS);
    });
    if (typeof ZOHO === 'undefined' || !ZOHO.CRM || !ZOHO.CRM.FUNCTIONS || !ZOHO.CRM.FUNCTIONS.execute) {
        throw new Error('Zoho SDK function API is not available in this widget');
    }
    let resp;
    try {
        resp = await Promise.race([
            ZOHO.CRM.FUNCTIONS.execute(fnName, { arguments: JSON.stringify(payload) }),
            timeout
        ]);
    } finally {
        clearTimeout(timer);
    }
    console.log(`[Preflight] ${fnName} response:`, resp);

    if (!resp || resp.code !== 'success') {
        throw new Error((resp && (resp.message || resp.code)) || 'Function call failed');
    }
    const output = resp.details ? resp.details.output : undefined;
    let result;
    try {
        result = typeof output === 'string' ? JSON.parse(output) : output;
    } catch (e) {
        throw new Error('Unreadable function output: ' + String(output).slice(0, 200));
    }
    if (!result || result.success !== true || !result.product_id) {
        throw new Error(result ? describeUpsertFailure(result) : 'Empty function output');
    }
    return {
        productId: String(result.product_id),
        manufacturerId: result.manufacturer_id ? String(result.manufacturer_id) : null,
        action: result.action_taken || null
    };
}

// Fields the Client Script reads to skip its own Deluge call for this product.
function applyUpsertResult(product, upsert) {
    product.Zoho_Product_Id = upsert.productId;
    product.Zoho_Manufacturer_Id = upsert.manufacturerId;
    product.Zoho_Action = upsert.action;
}

// Runs the create/update function for every product, sequentially (same as the
// Client Script). Sets Zoho_Product_Id / Zoho_Manufacturer_Id on each successful product and returns
// [{index, sku, reason}] for the ones that failed. Never throws.
async function preflightZohoProducts(formattedProducts, queueKeys) {
    const failures = [];
    state.submitErrors.clear();

    for (let i = 0; i < formattedProducts.length; i++) {
        const product = formattedProducts[i];
        const sku = product.Product_Code || `item ${i + 1}`;
        showStatus(`Saving product ${i + 1} of ${formattedProducts.length} to Zoho: ${escapeHtml(sku)}...`, 'loading');

        const fnName = ZOHO_UPSERT_FUNCTIONS[product.Last_Sync_Source];
        if (!fnName) {
            failures.push({ index: i, sku, reason: `No Zoho function for source "${product.Last_Sync_Source}"` });
            continue;
        }

        const payload = buildUpsertPayload(product);
        const cacheKey = fnName + '|' + JSON.stringify(payload);
        const cached = state.upsertedProductIds.get(cacheKey);
        if (cached) {
            applyUpsertResult(product, cached);
            continue;
        }

        try {
            const upsert = await runZohoUpsert(fnName, payload);
            applyUpsertResult(product, upsert);
            state.upsertedProductIds.set(cacheKey, upsert);
        } catch (error) {
            console.error(`[Preflight] ${sku} failed:`, error);
            failures.push({ index: i, sku, reason: error.message || String(error) });
        }
    }

    for (const f of failures) {
        if (queueKeys[f.index]) state.submitErrors.set(queueKeys[f.index], f.reason);
    }
    return failures;
}

function setSubmitBusy(busy) {
    state.submitInProgress = busy;
    const btn = document.getElementById('submitQueueBtn');
    if (btn) btn.disabled = busy;
    const retryBtn = document.getElementById('submitErrorRetryBtn');
    if (retryBtn) retryBtn.disabled = busy;
    const anywayBtn = document.getElementById('submitErrorSendAnywayBtn');
    if (anywayBtn) anywayBtn.disabled = busy;
}

function showSubmitErrors(failures, formattedProducts) {
    const panel = document.getElementById('submitErrorPanel');
    const list = document.getElementById('submitErrorList');
    const title = document.getElementById('submitErrorTitle');
    const anywayBtn = document.getElementById('submitErrorSendAnywayBtn');

    title.textContent = `${failures.length} of ${formattedProducts.length} product(s) could not be saved to Zoho. Nothing was added to the quote and your queue is unchanged.`;
    list.innerHTML = failures.map(f =>
        `<li><strong>${escapeHtml(f.sku)}</strong>: ${escapeHtml(f.reason)}</li>`
    ).join('');
    // "Send anyway" hands the full list to the Client Script the old way, which
    // re-runs these functions itself. Kept as an escape hatch.
    anywayBtn.onclick = () => closeWithProducts(formattedProducts);
    panel.style.display = 'block';

    showStatus(`${failures.length} product(s) failed to save - see the queue panel for details.`, 'error');
    updateQueueUI();
    panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

function hideSubmitErrors() {
    const panel = document.getElementById('submitErrorPanel');
    if (panel) panel.style.display = 'none';
    if (state.submitErrors.size > 0) {
        state.submitErrors.clear();
        updateQueueUI();
    }
}

function closeWithProducts(formattedProducts) {
    saveLastSubmission();
    console.log('[SubmitQueue] Calling $Client.close...');
    $Client.close({
        products: formattedProducts,
        distributor: state.currentDistributor
    });
}

// =====================================================
// LAST-SUBMISSION RECOVERY
// =====================================================
// The quote line items are still written by the Client Script after the widget
// closes; if that step fails, the queue would otherwise be gone. Keep a copy so
// the next open can restore it.
function saveLastSubmission() {
    try {
        localStorage.setItem(LAST_SUBMISSION_KEY, JSON.stringify({
            savedAt: Date.now(),
            searchMode: state.searchMode,
            queue: getActiveQueue()
        }));
    } catch (e) {
        console.warn('[LastSubmission] Could not save queue:', e);
    }
}

function loadLastSubmission() {
    try {
        const raw = localStorage.getItem(LAST_SUBMISSION_KEY);
        if (!raw) return null;
        const saved = JSON.parse(raw);
        if (!saved || !Array.isArray(saved.queue) || saved.queue.length === 0 ||
            Date.now() - saved.savedAt > LAST_SUBMISSION_MAX_AGE_MS) {
            localStorage.removeItem(LAST_SUBMISSION_KEY);
            return null;
        }
        return saved;
    } catch (e) {
        return null;
    }
}

function discardLastSubmission() {
    try { localStorage.removeItem(LAST_SUBMISSION_KEY); } catch (e) { /* storage blocked */ }
    const banner = document.getElementById('restoreQueueBanner');
    if (banner) banner.style.display = 'none';
}

function initLastSubmissionBanner() {
    const saved = loadLastSubmission();
    const banner = document.getElementById('restoreQueueBanner');
    if (!saved || !banner) return;
    const when = new Date(saved.savedAt).toLocaleString([], { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
    document.getElementById('restoreQueueText').textContent =
        `Last submission (${saved.queue.length} item${saved.queue.length === 1 ? '' : 's'}, ${when}) is saved. Items missing from the quote?`;
    banner.style.display = 'flex';
}

function restoreLastSubmission() {
    const saved = loadLastSubmission();
    if (!saved) {
        discardLastSubmission();
        return;
    }
    if (saved.searchMode && saved.searchMode !== state.searchMode) {
        setSearchMode(saved.searchMode);
    }
    const existingKeys = new Set(getActiveQueue().map(getProductKey));
    const toAdd = saved.queue.filter(p => !existingKeys.has(getProductKey(p)));
    setActiveQueue(getActiveQueue().concat(toAdd));
    updateQueueUI();
    discardLastSubmission();
    showStatus(`Restored ${toAdd.length} item(s) from your last submission`, 'success');
}

// =====================================================
// BATCH PRICING (fallback)
// =====================================================
async function fetchBatchPricing(products) {
    const partNumbers = products
        .map(p => p.ingramPartNumber)
        .filter(pn => pn);

    if (partNumbers.length === 0) return;

    try {
        const response = await fetch(`${PROXY_BASE}?action=pricing`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ partNumbers, sandbox: false })
        });

        const data = await response.json();
        state.pricingData = {};

        if (Array.isArray(data)) {
            data.forEach(item => {
                state.pricingData[item.ingramPartNumber] = item;
            });
        }
    } catch (error) {
        console.error('[Pricing] Error:', error);
    }
}

// =====================================================
// PRODUCT DETAILS
// =====================================================
async function showProductDetails(productIndex) {
    const product = state.currentProducts[productIndex];
    if (!product) {
        console.error('Product not found at index:', productIndex);
        return;
    }

    // TD Synnex, Sony Pro and Sony Consumer share this details layout
    const isTDSynnex = isTdFamily(product._source);
    const isADI = product._source === 'adi';
    const distLabel = isTDSynnex ? TD_FAMILY[product._source].label : isADI ? 'ADI Global' : 'Ingram';
    console.log(`[Details] Loading details for ${product.vendorPartNumber} (${distLabel})...`);

    const detailsSection = document.getElementById('productDetailsSection');
    detailsSection.style.display = 'block';
    detailsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });

    // Reset raw API visibility
    state.rawApiVisible = false;
    const rawContainer = document.getElementById('rawApiContainer');
    const rawToggle = document.getElementById('rawApiToggle');
    if (rawContainer) rawContainer.style.display = 'none';
    if (rawToggle) rawToggle.classList.remove('active');

    // Clear previous data and show loading indicator
    document.getElementById('detailsProductName').innerHTML = '';
    document.getElementById('detailsSubtitle').innerHTML = '';
    var longDescClear = document.getElementById('detailsLongDesc');
    if (longDescClear) longDescClear.style.display = 'none';
    ['productInfoGrid', 'pricingGrid', 'availabilityGrid', 'flagsGrid'].forEach(function(id) {
        var el = document.getElementById(id);
        if (el) el.innerHTML = '';
    });
    document.querySelectorAll('.price-source-slot').forEach(function(el) { el.innerHTML = ''; });
    document.querySelectorAll('.price-sheet-date').forEach(function(el) {
        el.textContent = '';
        el.style.display = 'none';
        delete el.dataset.requestKey;
    });
    var discG = document.getElementById('discountsGroup');
    if (discG) discG.style.display = 'none';
    var whSec = document.getElementById('warehouseSection');
    if (whSec) whSec.style.display = 'none';
    document.getElementById('rawApiResponse').textContent = '';

    // Show loading indicator inside details content
    var detailsContent = document.querySelector('#productDetailsSection .details-content');
    var loadingEl = document.getElementById('detailsLoadingIndicator');
    if (!loadingEl && detailsContent) {
        loadingEl = document.createElement('div');
        loadingEl.id = 'detailsLoadingIndicator';
        loadingEl.style.cssText = 'display:flex;align-items:center;justify-content:center;gap:10px;padding:32px 16px;color:var(--color-text-secondary);font-size:var(--font-size-sm);';
        loadingEl.innerHTML = '<div style="width:20px;height:20px;border:2.5px solid var(--color-border);border-top-color:var(--color-accent);border-radius:50%;animation:spin 0.8s linear infinite;flex-shrink:0;"></div>Loading realtime pricing and inventory data';
        detailsContent.insertBefore(loadingEl, detailsContent.querySelector('.details-section'));
    }
    if (loadingEl) loadingEl.style.display = 'flex';

    // Helper functions (shared between distributors)
    const yesNo = (val) => {
        if (val === true) return 'Yes';
        if (val === false) return 'No';
        if (typeof val === 'string') {
            const lower = val.toLowerCase();
            if (lower === 'true' || lower === 'yes') return 'Yes';
            if (lower === 'false' || lower === 'no') return 'No';
        }
        return '-';
    };

    const formatCurrency = (val) => {
        if (val === null || val === undefined) return '-';
        return `$${Number(val).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    // Price source badge: LIVE = pricing fetched from the distributor API,
    // Price Sheet = pricing from the Supabase price sheet tables
    // Price Sheet also shows the last sync date underneath, once it resolves
    const setPriceSourceBadge = (isLive) => {
        const card = document.getElementById('pricingGrid')?.closest('.details-card');
        const slot = card?.querySelector('.price-source-slot');
        const dateEl = card?.querySelector('.price-sheet-date');
        if (!slot) return;
        slot.innerHTML = isLive
            ? '<span class="price-source-live" title="Pricing captured live from the distributor API">LIVE</span>'
            : '<span class="price-source-sheet" title="Pricing pulled from the price sheet database">Price Sheet</span>';
        if (!dateEl) return;
        dateEl.textContent = '';
        dateEl.style.display = 'none';
        if (isLive) return;

        const requestKey = `${product._source || 'ingram'}::${product.distributorPartNumber || product.ingramPartNumber || ''}`;
        dateEl.dataset.requestKey = requestKey;
        fetchPriceSheetDate(product).then(date => {
            // Ignore if another product's details opened in the meantime
            if (dateEl.dataset.requestKey !== requestKey) return;
            const formatted = date ? formatPriceSheetDate(date) : null;
            if (!formatted) return;
            dateEl.textContent = `Last synced ${formatted}`;
            dateEl.style.display = 'block';
        });
    };

    const renderGrid = (elementId, fields) => {
        const grid = document.getElementById(elementId);
        if (grid) {
            grid.innerHTML = fields.map(f => `
                <div class="field-mapping-item">
                    <span class="field-label">${f.label}</span>
                    <span class="field-value">${f.value}</span>
                </div>
            `).join('');
        }
    };

    const renderGridWithOptions = (elementId, fields) => {
        const grid = document.getElementById(elementId);
        if (grid) {
            grid.innerHTML = fields.map(f => `
                <div class="field-mapping-item${f.fullWidth ? ' full-width' : ''}">
                    <span class="field-label">${f.label}</span>
                    <span class="field-value">${f.value}</span>
                </div>
            `).join('');
        }
    };

    const renderFlagsGrid = (elementId, fields) => {
        const grid = document.getElementById(elementId);
        if (grid) {
            grid.innerHTML = fields.map(f => `
                <div class="field-mapping-item">
                    <span class="field-label">${f.label}</span>
                    <span class="field-value">${f.isHtml ? f.value : f.value}</span>
                </div>
            `).join('');
        }
    };

    // ========================================
    // TD SYNNEX PRODUCT DETAILS
    // ========================================
    if (isTDSynnex) {
        // Access raw product data for TD SYNNEX fields
        const rawProduct = product._rawProduct || {};
        let warehouseData = { warehouses: [], totalQty: 0, totalOnOrder: 0, status: null };

        // Fetch warehouse availability from TD SYNNEX XML API using numeric SKU (Field 5)
        if (product.tdSynnexSkuNumber) {
            warehouseData = await fetchTDSynnexWarehouseAvailability(product.tdSynnexSkuNumber, product._source);
        }

        const fullProductData = { ...product, warehouseData };

        // Determine authorization status from API response ("N/A" when the
        // lookup failed, e.g. a Sony account before its API login is set)
        const isNotAuthorized = warehouseData.status === 'Notauthorized';
        const authorizedText = warehouseData.error ? 'N/A' : isNotAuthorized ? 'No' : 'Yes';
        const authorizedClass = warehouseData.error ? '' : isNotAuthorized ? 'authorized-no' : 'authorized-yes';

        // Header - Product Name (from part_description)
        document.getElementById('detailsProductName').innerHTML = `
            <strong>Product Name:</strong> ${product.description || 'N/A'}
        `;

        // Header - TD Synnex SKU (Field 5), Vendor Part (manufacturer_part_number), Manufacturer, Authorized
        document.getElementById('detailsSubtitle').innerHTML = `
            <strong>${product._source === 'tdsynnex' ? 'TD Synnex' : `TD Synnex (${TD_FAMILY[product._source].label})`} SKU:</strong> ${product.tdSynnexSkuNumber || 'N/A'} |
            <strong>Vendor Part:</strong> ${product.vendorPartNumber || 'N/A'} |
            <strong>Manufacturer:</strong> ${product.vendorName || state.manufacturer} |
            <strong>Authorized:</strong> <span class="${authorizedClass}">${authorizedText}</span>
        `;

        // Long Description (from long_description)
        const longDesc = product.extraDescription || '';
        const longDescEl = document.getElementById('detailsLongDesc');
        if (longDesc) {
            longDescEl.innerHTML = `<strong>Long Description:</strong> ${longDesc}`;
            longDescEl.style.display = 'block';
        } else {
            longDescEl.style.display = 'none';
        }

        // Product Information Grid - TD SYNNEX specific labels
        // Category 1 = cat_description_1, Category 2 = cat_description_2, Category 3 = cat_description_3
        // SKU Type = derived from Fields 28,53,54,55 (weight/dimensions)
        // UNSPSC = commodity_name
        // Replacement SKU = replacement_sku
        const productInfoFields = [
            { label: 'Category 1', value: product.category || '-' },
            { label: 'Category 2', value: product.subCategory || '-' },
            { label: 'Category 3', value: product.cat3 || '-' },
            { label: 'SKU Type', value: product.skuType || '-' },
            { label: 'UNSPSC', value: product.commodityName || '-' },
            { label: 'Replacement SKU', value: product.replacementSku || '-' }
        ];
        renderGrid('productInfoGrid', productInfoFields);

        // Pricing: LIVE when the lookup returned a price (Sony Pro / Sony Consumer);
        // otherwise the daily flat-file values (main TD SYNNEX: its API returns stock only).
        const hasLiveTdPrice = !warehouseData.error && warehouseData.price !== null && warehouseData.price !== undefined;
        setPriceSourceBadge(hasLiveTdPrice);

        // Pricing Grid - TD SYNNEX: MSRP from msrp, Customer Price from contract_price
        // Using pricingData.pricing which is set in mapTDSynnexProduct from raw fields
        const pricingFields = [
            { label: 'MSRP', value: formatCurrency(hasLiveTdPrice && warehouseData.msrp !== null ? warehouseData.msrp : product.pricingData?.pricing?.retailPrice) },
            { label: 'Customer Price', value: formatCurrency(hasLiveTdPrice ? warehouseData.price : product.pricingData?.pricing?.customerPrice) },
            { label: 'Regular Price', value: formatCurrency(product.unitCost) }
        ];
        renderGrid('pricingGrid', pricingFields);

        // Availability Grid - use API response if available, else flat file data (qty_total)
        const apiTotalQty = warehouseData.totalQty;
        const flatFileTotalQty = product.pricingData?.availability?.totalAvailability ?? 0;
        const displayQty = apiTotalQty > 0 ? apiTotalQty : flatFileTotalQty;
        const inStock = displayQty > 0;

        const availabilityFields = [
            { label: 'In Stock', value: yesNo(inStock) },
            { label: 'Available Qty', value: displayQty === 9999 ? 'Unlimited' : displayQty }
        ];
        renderGrid('availabilityGrid', availabilityFields);

        // Flags Grid - TD SYNNEX specific derivation
        // Digital = SKU Type derived from weight/dimensions
        // Bundle = kit_standalone_flag = "K"
        // Licensed = td_assigned_use (Field 36) contains "License"
        // Service SKU = cat_description_1 = "Service / Support" OR cat_description_2 contains "Service"/"Support"
        // Direct Ship = sku_attributes first char is "Y"
        // New = sku_created_date (Field 37) <= 90 days
        // Discontinued = abc_code = "C" or "T"
        const discontinuedValue = product.isDiscontinued
            ? '<span class="discontinued-yes">Yes</span>'
            : '<span class="discontinued-no">No</span>';

        const flagsFields = [
            { label: 'Digital', value: yesNo(product.isDigital) },
            { label: 'Bundle', value: yesNo(product.kitStandaloneFlag === 'K') },
            { label: 'Licensed', value: yesNo(product.isLicensed) },
            { label: 'Service SKU', value: yesNo(product.isServiceSku) },
            { label: 'Direct Ship', value: yesNo(product.skuAttributes?.charAt(0) === 'Y') },
            { label: 'New', value: yesNo(product.isNew) },
            { label: 'Discontinued', value: discontinuedValue, isHtml: true }
        ];
        renderFlagsGrid('flagsGrid', flagsFields);

        // Discounts - TD SYNNEX: show only if promo_flag = "Y"
        // Type = "Rebate" (static), Bid Number = "N/A" (static)
        // Discount = unit_cost - contract_price
        // Qty = 99999 (static), Effective = "N/A" (static), Expires = promo_expiration
        const discountsGroup = document.getElementById('discountsGroup');
        const discountsBody = document.getElementById('discountsBody');

        if (product.promoFlag === 'Y') {
            discountsGroup.style.display = 'block';
            // Discount = unit_cost - contract_price (from raw fields via mapped properties)
            const discountAmount = (product.unitCost && product.contractPrice)
                ? product.unitCost - product.contractPrice
                : null;
            discountsBody.innerHTML = `
                <tr>
                    <td>Rebate</td>
                    <td>N/A</td>
                    <td class="text-right">${formatCurrency(discountAmount)}</td>
                    <td class="text-right">99999</td>
                    <td>N/A</td>
                    <td>${formatPromoDate(product.promoExpiration)}</td>
                </tr>
            `;
        } else {
            discountsGroup.style.display = 'none';
        }

        // Warehouse Availability - from TD SYNNEX XML API response
        // Warehouse = WHS-001 (number), Location = WHS-003 (city)
        // Available = WHS-005 (qty), Backordered = WHS-006 (onOrderQuantity)
        const warehouseSection = document.getElementById('warehouseSection');
        const warehouseBody = document.getElementById('warehouseBody');

        // Only show warehouse card when In Stock (qty > 0)
        const availableWarehouses = (warehouseData.warehouses || []).filter(wh => (wh.qty ?? 0) > 0);

        if (availableWarehouses.length > 0) {
            warehouseSection.style.display = 'block';
            warehouseBody.innerHTML = availableWarehouses.map(wh => `
                <tr>
                    <td>${wh.warehouseId || wh.number || '-'}</td>
                    <td>${wh.city || '-'}</td>
                    <td class="text-right">${wh.qty ?? 0}</td>
                    <td class="text-right">${wh.onOrder ?? wh.onOrderQuantity ?? 0}</td>
                </tr>
            `).join('');
        } else {
            warehouseSection.style.display = 'none';
        }

        document.getElementById('rawApiResponse').textContent = JSON.stringify(fullProductData, null, 2);
        var _li = document.getElementById('detailsLoadingIndicator');
        if (_li) _li.style.display = 'none';
        scrollToPanel('productDetailsSection');
        return;
    }

    // ========================================
    // ADI GLOBAL PRODUCT DETAILS
    // ========================================
    if (isADI) {
        // Fetch live pricing/inventory from ADI proxy using VPN (item/adiSku)
        const adiVpn = product.adiSku || product.distributorPartNumber || '';
        let adiApiData = null;
        let adiItemData = null;

        if (adiVpn) {
            try {
                const adiResponse = await fetch(`${ADI_PROXY_BASE}?action=pricing&vpns=${encodeURIComponent(adiVpn)}`);
                if (adiResponse.ok) {
                    adiApiData = await adiResponse.json();
                    // Extract item from ItemList array
                    if (adiApiData?.ItemList && Array.isArray(adiApiData.ItemList) && adiApiData.ItemList.length > 0) {
                        adiItemData = adiApiData.ItemList[0];
                    }
                }
            } catch (err) {
                console.error('[ADI Details] Error fetching pricing:', err);
            }
        }

        const fullProductData = { ...product, adiApiResponse: adiApiData };

        // Determine authorization from API response (AllowedToBuy: "Y"/"N")
        const isAuthorized = adiItemData?.AllowedToBuy === 'Y';
        const authorizedText = isAuthorized ? 'Yes' : 'No';
        const authorizedClass = isAuthorized ? 'authorized-yes' : 'authorized-no';

        // Header - Product Name
        document.getElementById('detailsProductName').innerHTML = `
            <strong>Product Name:</strong> ${quoteProductName(product) || 'N/A'}
        `;

        // Header - ADI SKU, Vendor Part, Manufacturer, Authorized
        document.getElementById('detailsSubtitle').innerHTML = `
            <strong>ADI SKU:</strong> ${adiVpn || 'N/A'} |
            <strong>Vendor Part:</strong> ${product.vendorPartNumber || 'N/A'} |
            <strong>Manufacturer:</strong> ${product.vendorName || state.manufacturer} |
            <strong>Authorized:</strong> <span class="${authorizedClass}">${authorizedText}</span>
        `;

        // Long Description
        const longDesc = product.extraDescription || '';
        const longDescEl = document.getElementById('detailsLongDesc');
        if (longDesc) {
            longDescEl.innerHTML = `<strong>Long Description:</strong> ${longDesc}`;
            longDescEl.style.display = 'block';
        } else {
            longDescEl.style.display = 'none';
        }

        // Product Information Grid - ADI specific
        const productInfoFields = [
            { label: 'Category 1', value: product.category || '-' },
            { label: 'Category 2', value: product.category2 || '-' },
            { label: 'UPC', value: product.upcCode || '-' }
        ];
        renderGrid('productInfoGrid', productInfoFields);

        // Pricing Grid - ADI: use live API price if available, fall back to DB
        const adiLivePrice = adiItemData?.ItemPrice ? parseFloat(adiItemData.ItemPrice) : null;
        const adiMsrp = product.pricingData?.pricing?.retailPrice;
        const adiCustomerPrice = adiLivePrice || product.pricingData?.pricing?.customerPrice;
        const pricingFields = [
            { label: 'MSRP', value: formatCurrency(adiMsrp) },
            { label: 'Customer Price', value: formatCurrency(adiCustomerPrice) }
        ];
        renderGrid('pricingGrid', pricingFields);
        setPriceSourceBadge(!!adiLivePrice);

        // Availability from API — NationalInventory is a string number
        const nationalInventoryStr = adiItemData?.NationalInventory;
        const nationalInventory = nationalInventoryStr ? parseInt(nationalInventoryStr, 10) : 0;
        const inStock = nationalInventory > 0;
        const availabilityFields = [
            { label: 'In Stock', value: yesNo(inStock) },
            { label: 'Available Qty', value: nationalInventory || 0 }
        ];
        renderGrid('availabilityGrid', availabilityFields);

        // No flags for ADI
        renderFlagsGrid('flagsGrid', []);

        // No discounts section for ADI
        const discountsGroup = document.getElementById('discountsGroup');
        if (discountsGroup) discountsGroup.style.display = 'none';

        // No warehouse section for ADI
        const warehouseSection = document.getElementById('warehouseSection');
        if (warehouseSection) warehouseSection.style.display = 'none';

        document.getElementById('rawApiResponse').textContent = JSON.stringify(fullProductData, null, 2);
        var _li = document.getElementById('detailsLoadingIndicator');
        if (_li) _li.style.display = 'none';
        scrollToPanel('productDetailsSection');
        return;
    }

    // ========================================
    // PRICE-SHEET-ONLY DISTRIBUTORS (Almo, Teledynamics, Vendor Direct)
    // ========================================
    // No distributor API exists for these, so everything comes from the
    // Supabase price sheet row and Authorized is N/A (not an assumed Yes).
    // They must never fall through to the Ingram section below, which would
    // query Ingram's API with a non-Ingram part number.
    const PRICE_SHEET_ONLY = {
        almo: { skuLabel: 'Almo SKU', sku: product.almoSku },
        // Teledynamics: shown from the nightly import first, then refreshed
        // live (price, MAP, stock, status) by the teledynamics-proxy block below.
        teledynamics: { skuLabel: 'Teledynamics SKU', sku: product.teledynamicsPn },
        // D&H: shown from the daily item file first, then refreshed live
        // (price + branch stock) by loadDandhLiveDetails below.
        dandh: { skuLabel: 'D&H Item #', sku: product.dandhItemNumber },
        vendordirect: { skuLabel: null, sku: null }
    };
    const sheetOnly = PRICE_SHEET_ONLY[product._source];
    if (sheetOnly) {
        const raw = product._rawProduct || {};

        document.getElementById('detailsProductName').innerHTML = `
            <strong>Product Name:</strong> ${quoteProductName(product) || 'N/A'}
        `;

        const skuPart = sheetOnly.skuLabel
            ? `<strong>${sheetOnly.skuLabel}:</strong> ${sheetOnly.sku || product.distributorPartNumber || 'N/A'} | `
            : '';
        const vendorPart = raw.mpn || product.vendorPartNumber;
        document.getElementById('detailsSubtitle').innerHTML = `
            ${skuPart}<strong>Vendor Part:</strong> ${vendorPart || 'N/A'} |
            <strong>Manufacturer:</strong> ${product.vendorName || state.manufacturer} |
            <strong>Authorized:</strong> <span class="authorized-na" title="No distributor API connected, so authorization can't be checked">N/A</span>
        `;

        const longDesc = product.extraDescription || '';
        const longDescEl = document.getElementById('detailsLongDesc');
        if (longDesc) {
            longDescEl.innerHTML = `<strong>Long Description:</strong> ${longDesc}`;
            longDescEl.style.display = 'block';
        } else {
            longDescEl.style.display = 'none';
        }

        const productInfoFields = [
            { label: product._source === 'vendordirect' ? 'Category' : 'Category 1', value: product.category || '-' }
        ];
        if (product._source !== 'vendordirect') {
            productInfoFields.push({ label: 'Category 2', value: product.category2 || '-' });
        }
        productInfoFields.push({ label: 'UPC', value: product.upcCode || '-' });
        renderGrid('productInfoGrid', productInfoFields);

        const pricingFields = [
            { label: 'MSRP', value: formatCurrency(product.pricingData?.pricing?.retailPrice) },
            { label: 'Customer Price', value: formatCurrency(product.pricingData?.pricing?.customerPrice) }
        ];
        if (product._source === 'dandh') {
            pricingFields.push({ label: 'MAP', value: product.mapPrice ? formatCurrency(product.mapPrice) : '-' });
            pricingFields.push({
                label: 'Rebate (included in price)',
                value: product.rebateAmount
                    ? `${formatCurrency(product.rebateAmount)}${product.rebateEndDate ? ` (ends ${product.rebateEndDate})` : ''}`
                    : '-'
            });
        }
        if (product._source === 'teledynamics') {
            const sheetMap = parseFloat(raw.map_price);
            pricingFields.push({ label: 'MAP', value: Number.isFinite(sheetMap) && sheetMap > 0 ? formatCurrency(sheetMap) : '-' });
        }
        renderGrid('pricingGrid', pricingFields);
        setPriceSourceBadge(false);

        // Almo/Teledynamics sheets carry a stock count; Vendor Direct sheets don't
        const qty = raw.quantity_in_stock;
        const hasQty = qty !== null && qty !== undefined && qty !== '';
        const availabilityFields = hasQty
            ? [
                { label: 'In Stock', value: yesNo(Number(qty) > 0) },
                { label: 'Available Qty', value: Number(qty) }
            ]
            : [
                { label: 'In Stock', value: '-' },
                { label: 'Available Qty', value: '-' }
            ];
        renderGrid('availabilityGrid', availabilityFields);

        renderFlagsGrid('flagsGrid', []);

        const discountsGroup = document.getElementById('discountsGroup');
        if (discountsGroup) discountsGroup.style.display = 'none';
        const warehouseSection = document.getElementById('warehouseSection');
        if (warehouseSection) warehouseSection.style.display = 'none';

        document.getElementById('rawApiResponse').textContent = JSON.stringify(product, null, 2);
        var _li = document.getElementById('detailsLoadingIndicator');
        if (_li) _li.style.display = 'none';
        scrollToPanel('productDetailsSection');

        // D&H: refresh price, rebate and branch stock live from the D&H API
        // (dandh-proxy). If the proxy isn't deployed or D&H doesn't answer,
        // the item-file values above simply stay.
        if (product._source === 'dandh' && product.dandhItemNumber) {
            const detailsEl = document.getElementById('productDetailsSection');
            const token = `dandh::${product.dandhItemNumber}::${Date.now()}`;
            if (detailsEl) detailsEl.dataset.dandhLive = token;
            (async () => {
                try {
                    const res = await fetch(`${DANDH_PROXY_BASE}?action=availability&itemId=${encodeURIComponent(product.dandhItemNumber)}`);
                    const live = await res.json();
                    if (!detailsEl || detailsEl.dataset.dandhLive !== token) return;   // another product opened
                    if (!res.ok || live.error || live.status === 'Not found' || live.price === null || live.price === undefined) {
                        console.warn('[D&H] Live lookup unavailable, showing item-file values:', live.error || live.status || res.status);
                        return;
                    }
                    const liveFields = [
                        { label: 'MSRP', value: formatCurrency(product.pricingData?.pricing?.retailPrice) },
                        { label: 'Customer Price', value: formatCurrency(live.price) },
                        { label: 'MAP', value: product.mapPrice ? formatCurrency(product.mapPrice) : '-' },
                        { label: 'Rebate (included in price)', value: live.rebate?.amount
                            ? `${formatCurrency(live.rebate.amount)}${live.rebate.endDate ? ` (ends ${String(live.rebate.endDate).slice(0, 10)})` : ''}`
                            : '-' }
                    ];
                    renderGrid('pricingGrid', liveFields);
                    setPriceSourceBadge(true);
                    renderGrid('availabilityGrid', [
                        { label: 'In Stock', value: yesNo(Number(live.totalQty) > 0) },
                        { label: 'Available Qty', value: Number(live.totalQty) || 0 }
                    ]);
                    const whSection = document.getElementById('warehouseSection');
                    const whBody = document.getElementById('warehouseBody');
                    const branches = (live.warehouses || []).filter(w => (w.qty ?? 0) > 0);
                    if (whSection && whBody && branches.length > 0) {
                        whSection.style.display = 'block';
                        whBody.innerHTML = branches.map(w => `
                            <tr>
                                <td>${escapeHtml(w.warehouseId || '-')}</td>
                                <td>${escapeHtml(DANDH_BRANCH_CITIES[w.warehouseId] || w.city || '-')}</td>
                                <td class="text-right">${w.qty ?? 0}</td>
                                <td class="text-right">-</td>
                            </tr>
                        `).join('');
                    }
                    document.getElementById('rawApiResponse').textContent =
                        JSON.stringify({ ...product, _dandhLive: live }, null, 2);
                } catch (err) {
                    console.warn('[D&H] Live lookup failed, showing item-file values:', err);
                }
            })();
        }

        // Teledynamics: refresh price, MAP, stock and status live from the
        // Teledynamics API (teledynamics-proxy). If the proxy isn't deployed or
        // Teledynamics doesn't answer, the nightly-import values above stay.
        if (product._source === 'teledynamics' && product.teledynamicsPn) {
            const detailsEl = document.getElementById('productDetailsSection');
            const token = `teledynamics::${product.teledynamicsPn}::${Date.now()}`;
            if (detailsEl) detailsEl.dataset.teledynamicsLive = token;
            (async () => {
                try {
                    const res = await fetch(`${TELEDYNAMICS_PROXY_BASE}?action=availability&partNumber=${encodeURIComponent(product.teledynamicsPn)}`);
                    const live = await res.json();
                    if (!detailsEl || detailsEl.dataset.teledynamicsLive !== token) return;   // another product opened
                    if (!res.ok || live.error || live.status === 'Not found' || live.price === null || live.price === undefined) {
                        console.warn('[Teledynamics] Live lookup unavailable, showing nightly-import values:', live.error || live.status || res.status);
                        return;
                    }
                    const sheetMsrp = product.pricingData?.pricing?.retailPrice;
                    renderGrid('pricingGrid', [
                        { label: 'MSRP', value: formatCurrency(live.msrp ?? sheetMsrp) },
                        { label: 'Customer Price', value: formatCurrency(live.price) },
                        { label: 'MAP', value: live.map ? formatCurrency(live.map) : '-' }
                    ]);
                    setPriceSourceBadge(true);
                    const availFields = [
                        { label: 'In Stock', value: yesNo(Number(live.totalQty) > 0) },
                        { label: 'Available Qty', value: Number(live.totalQty) || 0 },
                        { label: 'Status', value: escapeHtml(live.status || '-') }
                    ];
                    if (live.specialOrder) availFields.push({ label: 'Special Order', value: 'Yes' });
                    renderGrid('availabilityGrid', availFields);
                    document.getElementById('rawApiResponse').textContent =
                        JSON.stringify({ ...product, _teledynamicsLive: live }, null, 2);
                } catch (err) {
                    console.warn('[Teledynamics] Live lookup failed, showing nightly-import values:', err);
                }
            })();
        }
        return;
    }

    // ========================================
    // INGRAM MICRO PRODUCT DETAILS
    // ========================================
    const ingramPn = product.ingramPartNumber;
    let pricingData = state.pricingData?.[ingramPn];
    let productDetails = null;

    if (ingramPn) {
        const fetchPromises = [];

        if (!pricingData) {
            fetchPromises.push(
                fetch(`${PROXY_BASE}?action=pricing`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ partNumbers: [ingramPn], sandbox: false })
                })
                .then(res => res.json())
                .then(data => {
                    if (Array.isArray(data) && data.length > 0) {
                        pricingData = data[0];
                        state.pricingData[ingramPn] = pricingData;
                    }
                })
                .catch(err => console.error('[Details] Error fetching pricing:', err))
            );
        }

        fetchPromises.push(
            fetch(`${PROXY_BASE}?action=productDetails&ingramPartNumber=${encodeURIComponent(ingramPn)}`)
                .then(res => res.json())
                .then(data => {
                    if (data && !data.error) {
                        productDetails = data;
                    }
                })
                .catch(err => console.error('[Details] Error fetching product details:', err))
        );

        await Promise.all(fetchPromises);
    }

    // Live pricing = an API response with a customer price; otherwise fall back to the DB price sheet
    const hasLivePricing = !!(pricingData && !pricingData._dbSource && pricingData.pricing?.customerPrice != null);
    if (!hasLivePricing && product.pricingData?._dbSource) {
        pricingData = { ...pricingData, ...product.pricingData };
    }

    const fullProductData = { ...product, pricingData, productDetails };

    const isAuthorized = product.authorizedToPurchase === 'true' ||
                         product.authorizedToPurchase === true ||
                         pricingData?.productAuthorized === true;
    const authorizedText = isAuthorized ? 'Yes' : 'No';
    const authorizedClass = isAuthorized ? 'authorized-yes' : 'authorized-no';

    // Row 1: Product Name
    document.getElementById('detailsProductName').innerHTML = `
        <strong>Product Name:</strong> ${product.description || 'N/A'}
    `;
    // Row 2: Ingram SKU, Vendor Part, Manufacturer, Authorized
    document.getElementById('detailsSubtitle').innerHTML = `
        <strong>Ingram SKU:</strong> ${ingramPn || 'N/A'} |
        <strong>Vendor Part:</strong> ${product.vendorPartNumber || 'N/A'} |
        <strong>Manufacturer:</strong> ${product.vendorName || state.manufacturer} |
        <strong>Authorized:</strong> <span class="${authorizedClass}">${authorizedText}</span>
    `;

    const longDesc = product.extraDescription || pricingData?.description || '';
    const longDescEl = document.getElementById('detailsLongDesc');
    if (longDesc) {
        longDescEl.innerHTML = `<strong>Long Description:</strong> ${longDesc}`;
        longDescEl.style.display = 'block';
    } else {
        longDescEl.style.display = 'none';
    }

    // Ingram: Category, Subcategory, Product Type, SKU Type, Product Class, Replacement SKU
    const productInfoFields = [
        { label: 'Category', value: product.category || state.category || '-' },
        { label: 'Subcategory', value: product.subCategory || state.subcategory || '-' },
        { label: 'Product Type', value: product.productType || '-' },
        { label: 'Media Type', value: product.type || product.productType || '-' },
        { label: 'Product Class', value: formatProductClass(pricingData?.productClass || product.productClass), fullWidth: true },
        { label: 'Replacement SKU', value: product.replacementSku || '-', fullWidth: true }
    ];
    renderGridWithOptions('productInfoGrid', productInfoFields);

    // Ingram pricing: MSRP (retailPrice) and Customer Price (customerPrice) - no Subscription Price
    const msrpValue = formatCurrency(pricingData?.pricing?.retailPrice);
    const customerPriceValue = formatCurrency(pricingData?.pricing?.customerPrice);

    // Calculate Regular Price = Customer Price + sum of all discounts
    const customerPrice = pricingData?.pricing?.customerPrice || 0;
    let totalDiscounts = 0;
    if (pricingData?.discounts && Array.isArray(pricingData.discounts)) {
        pricingData.discounts.forEach(discountGroup => {
            if (discountGroup.specialPricing && Array.isArray(discountGroup.specialPricing)) {
                discountGroup.specialPricing.forEach(sp => {
                    if (sp.specialPricingDiscount) {
                        totalDiscounts += parseFloat(sp.specialPricingDiscount) || 0;
                    }
                });
            }
        });
    }
    const regularPrice = customerPrice + totalDiscounts;

    const pricingFields = [
        { label: 'MSRP', value: msrpValue },
        { label: 'Customer Price', value: customerPriceValue },
        { label: 'Regular Price', value: formatCurrency(regularPrice) }
    ];
    renderGrid('pricingGrid', pricingFields);
    setPriceSourceBadge(hasLivePricing);

    // Ingram discounts
    const discountsGroup = document.getElementById('discountsGroup');
    const discountsBody = document.getElementById('discountsBody');

    let allDiscounts = [];
    if (pricingData?.discounts && Array.isArray(pricingData.discounts)) {
        pricingData.discounts.forEach(discountGroup => {
            if (discountGroup.specialPricing && Array.isArray(discountGroup.specialPricing)) {
                allDiscounts.push(...discountGroup.specialPricing);
            }
        });
    }

    if (allDiscounts.length > 0) {
        discountsGroup.style.display = 'block';
        discountsBody.innerHTML = allDiscounts.map(d => `
            <tr>
                <td>${d.discountType || '-'}</td>
                <td>${d.specialBidNumber || '-'}</td>
                <td class="text-right">${formatCurrency(d.specialPricingDiscount)}</td>
                <td class="text-right">${d.specialPricingAvailableQuantity ?? '-'}</td>
                <td>${d.specialPricingEffectiveDate || '-'}</td>
                <td>${d.specialPricingExpirationDate || '-'}</td>
            </tr>
        `).join('');
    } else {
        discountsGroup.style.display = 'none';
    }

    const availabilityFields = [
        { label: 'In Stock', value: yesNo(pricingData?.availability?.available) },
        { label: 'Available Qty', value: pricingData?.availability?.totalAvailability ?? '-' }
    ];
    renderGrid('availabilityGrid', availabilityFields);

    const indicators = productDetails?.indicators || {};

    // Discontinued badge with color
    const isDiscontinued = product.discontinued || indicators.isDiscontinuedProduct;
    const discontinuedValue = isDiscontinued === true || isDiscontinued === 'true'
        ? '<span class="discontinued-yes">Yes</span>'
        : '<span class="discontinued-no">No</span>';

    // Ingram flags
    const flagsFields = [
        { label: 'Digital', value: yesNo(indicators.isDigitalType || product.type === 'IM::Digital' || product.type === 'IM::digital') },
        { label: 'Bundle', value: yesNo(indicators.hasBundle || pricingData?.bundlePartIndicator) },
        { label: 'Licensed', value: yesNo(indicators.isLicenseProduct) },
        { label: 'Service SKU', value: yesNo(indicators.isServiceSku) },
        { label: 'Direct Ship', value: yesNo(product.directShip || indicators.isDirectship) },
        { label: 'New', value: yesNo(product.newProduct || indicators.isNewProduct) },
        { label: 'Discontinued', value: discontinuedValue, isHtml: true }
    ];
    renderFlagsGrid('flagsGrid', flagsFields);

    // Ingram warehouse availability
    const warehouseSection = document.getElementById('warehouseSection');
    const warehouseBody = document.getElementById('warehouseBody');

    const totalAvailability = pricingData?.availability?.totalAvailability ?? 0;

    if (totalAvailability > 0 && pricingData?.availability?.availabilityByWarehouse?.length > 0) {
        const availableWarehouses = pricingData.availability.availabilityByWarehouse
            .filter(wh => (wh.quantityAvailable ?? 0) > 0);

        if (availableWarehouses.length > 0) {
            warehouseSection.style.display = 'block';
            warehouseBody.innerHTML = availableWarehouses.map(wh => `
                <tr>
                    <td>${wh.warehouseId}</td>
                    <td>${wh.location || '-'}</td>
                    <td class="text-right">${wh.quantityAvailable ?? 0}</td>
                    <td class="text-right">${wh.quantityBackordered ?? 0}</td>
                </tr>
            `).join('');
        } else {
            warehouseSection.style.display = 'none';
        }
    } else {
        warehouseSection.style.display = 'none';
    }

    document.getElementById('rawApiResponse').textContent = JSON.stringify(fullProductData, null, 2);
    var _li = document.getElementById('detailsLoadingIndicator');
    if (_li) _li.style.display = 'none';
    scrollToPanel('productDetailsSection');
}

function hideProductDetails() {
    document.getElementById('productDetailsSection').style.display = 'none';
}

// =====================================================
// ACTION HANDLERS (Legacy support)
// =====================================================
function addSelectedProducts() {
    // Legacy function - now redirects to queue workflow
    addSelectedToQueue();
}

function closeWidget() {
    if (typeof $Client !== 'undefined') {
        $Client.close({ cancelled: true, products: [] });
    }
}

function cancelSelection() {
    console.log('Cancel clicked');

    if (typeof $Client !== 'undefined') {
        $Client.close({ cancelled: true, products: [] });
    }

    state.selectedProducts.clear();
    state.queuedProducts = [];
    bulkState.queuedProducts = [];
    updateSelectedCount();
    updateQueueUI();
}

// =====================================================
// UTILITY FUNCTIONS
// =====================================================
function resetFilters() {
    state.manufacturer = '';
    state.currentPage = 1;
    state.totalRecords = 0;
    state.totalPages = 1;

    // Reset SKU search mode
    state.skuSearchMode = false;
    state.pendingSkuFilter = '';
    state.skuManufacturerOptions = [];

    // Reset custom dropdown
    closeMfrDropdown(true);
    const triggerText = document.getElementById('mfrDropdownText');
    if (triggerText) {
        triggerText.textContent = '-- Select Manufacturer --';
        triggerText.classList.add('placeholder');
    }
    if (state.currentDistributor === 'ingram') {
        loadIngramManufacturers();
    } else if (isTdFamily(state.currentDistributor)) {
        loadTDSynnexManufacturers(state.currentDistributor);
    } else if (state.currentDistributor === 'adi') {
        loadADIManufacturers();
    }
    document.getElementById('mfrCount').textContent = '';
    document.getElementById('selectedMfrBadge').textContent = '';

    // Clear SKU search input and reset placeholder
    const skuSearch = document.getElementById('skuSearch');
    const skuSearchRow = document.getElementById('skuSearchRow');
    if (skuSearch) {
        skuSearch.value = '';
        skuSearch.placeholder = (state.currentDistributor === 'universal')
            ? 'Enter a full or partial part number (e.g. AB123, XYZ-456)...'
            : 'Enter partial or full SKU (e.g. AB123, XYZ-456)...';
    }
    if (skuSearchRow) {
        skuSearchRow.classList.remove('filter-mode');
    }

    // Show OR divider
    const orDivider = document.getElementById('orDivider');
    if (orDivider) {
        orDivider.classList.remove('hidden');
    }

    document.getElementById('optionalFiltersRow').style.display = 'none';

    resetOptionalFilters();
    resetProducts();

    document.getElementById('productsSection').style.display = 'none';
    showStatus('Select a manufacturer or enter a SKU to begin', 'info');

    // Close Manufacturer Mappings panel if open
    const mappingsPanel = document.getElementById('mfrMappingsPanel');
    const mappingsBtn = document.getElementById('mfrMappingsBtn');
    if (mappingsPanel) mappingsPanel.style.display = 'none';
    if (mappingsBtn) mappingsBtn.classList.remove('active');

    // Close Resolve Manufacturer Names panel if open
    hideMfrResolutionPanel();
}

function resetOptionalFilters() {
    state.category = '';
    state.subcategory = '';
    state.cat3 = '';
    state.skuType = '';
    state.skuKeyword = '';

    state.filterParams.category = '';
    state.filterParams.subcategory = '';
    state.filterParams.cat3 = '';
    state.filterParams.skuType = '';

    const catSelect = document.getElementById('categorySelect');
    if (catSelect) {
        catSelect.innerHTML = '<option value="">-- Any --</option>';
        document.getElementById('catCount').textContent = '';
    }

    const subSelect = document.getElementById('subcategorySelect');
    if (subSelect) {
        subSelect.innerHTML = '<option value="">-- Any --</option>';
        document.getElementById('subCatCount').textContent = '';
    }

    const cat3Select = document.getElementById('cat3Select');
    if (cat3Select) {
        cat3Select.innerHTML = '<option value="">-- Any --</option>';
        document.getElementById('cat3Count').textContent = '';
    }

    const skuTypeSelect = document.getElementById('skuTypeSelect');
    if (skuTypeSelect) {
        skuTypeSelect.innerHTML = '<option value="">-- Any --</option>';
    }
    const skuTypeCount = document.getElementById('skuTypeCount');
    if (skuTypeCount) skuTypeCount.textContent = '';

    const skuSearch = document.getElementById('skuSearch');
    if (skuSearch) {
        skuSearch.value = '';
    }
}

function resetProducts() {
    document.getElementById('productsBody').innerHTML = '';
    document.getElementById('pagination').innerHTML = '';
    document.getElementById('productCount').textContent = '0 products';
    document.getElementById('productDetailsSection').style.display = 'none';

    // Only clear current page selection, NOT the queue
    state.selectedProducts.clear();
    state.currentProducts = [];
    state.pricingData = {};

    updateSelectedCount();

    // Reset select all checkbox
    const selectAll = document.getElementById('selectAll');
    if (selectAll) selectAll.checked = false;
}

let statusTimeout = null;

function showStatus(message, type) {
    const el = document.getElementById('filterStatus');
    if (!el) return;

    // Clear any existing timeout
    if (statusTimeout) {
        clearTimeout(statusTimeout);
        statusTimeout = null;
    }

    el.className = `status-bar ${type}`;
    el.innerHTML = `<span class="status-message">${message}</span>`;

    if (!message) {
        el.style.display = 'none';
    } else {
        el.style.display = 'flex';

        // Auto-dismiss success and info messages after 10 seconds
        if (type === 'success' || type === 'info') {
            statusTimeout = setTimeout(() => {
                el.style.display = 'none';
            }, 10000);
        }
    }
}

// =====================================================
// BULK SEARCH — STATE & MODE TOGGLE (Phase 1)
// Completely independent from single-search code above.
// =====================================================

const bulkState = {
    initialized: false,
    detectedDistributor: null,
    detectionSucceeded: false,
    workbook: null,
    fileRows: [],
    parsedSkus: [],
    fileName: null,
    // Phase 3
    parsedFileData: null,
    selectionMode: null,
    hiddenColumns: new Set(),
    hiddenRows: new Set(),
    previewZoom: 55,
    userManuallyZoomed: false,
    userHasResized: false,
    activeHiddenRowsDropdown: null,
    lastDataColumn: 0, // 0-based index of last column with actual data
    products: [],
    unmatchedMpns: [],
    isLoading: false,
    rawRpcRows: new Map(),
    // Phase 5
    selectedProductIndices: new Set(),
    collapsedGroups: new Set(),
    pricingMode: 'reseller',
    // Phase 6 — isolated queue
    queuedProducts: [],
    // Phase 7b — MSRP comparison
    msrpMismatches: [],
    msrpChoices: new Map(),
    resultsPricingMode: 'reseller',
    // Phase 8 — pagination
    resultsPage: 1,
    resultsPerPage: 50,
};

const BULK_PREVIEW_MAX_ROWS = 50;

function setSearchMode(mode) {
    if (mode === state.searchMode) return;
    state.searchMode = mode;

    const singlePanel = document.querySelector('.single-search-panel');
    const bulkPanel = document.querySelector('.bulk-search-panel-container');
    // Update bulk toggle button active state
    const bulkToggle = document.getElementById('bulkToggle');
    if (bulkToggle) {
        bulkToggle.classList.toggle('active', mode === 'bulk');
    }

    // Close product details panel when switching modes
    hideProductDetails();

    // Close manufacturer mappings panel and deactivate both buttons
    const mfrPanel = document.getElementById('mfrMappingsPanel');
    if (mfrPanel) mfrPanel.style.display = 'none';
    const bulkMfrPanel = document.getElementById('bulkMfrMappingsPanel');
    if (bulkMfrPanel) bulkMfrPanel.style.display = 'none';
    document.getElementById('mfrMappingsBtn')?.classList.remove('active');
    document.getElementById('bulkMfrMappingsBtn')?.classList.remove('active');

    // Queue panel (#rightPanel) lives inside .single-search-panel > .panels-row.
    // To keep it visible in bulk mode, we hide single-mode children selectively
    // instead of hiding the entire .single-search-panel.
    const contentWrapper = document.querySelector('.content-wrapper');

    if (mode === 'single') {
        // Restore single-search-panel: show always-visible children, leave conditionally-hidden ones alone
        singlePanel.querySelectorAll('.left-panel').forEach(el => el.style.display = '');
        singlePanel.style.display = '';
        bulkPanel.style.display = 'none';
        // Restore normal layout
        contentWrapper.classList.remove('bulk-mode-active');
        singlePanel.classList.remove('queue-only');
        // Single mode: restore default distributor (full UI sync via selectDistributor)
        selectDistributor('ingram');
    } else {
        // Hide single-mode content but keep queue (.right-panel) visible
        singlePanel.querySelectorAll('.left-panel').forEach(el => el.style.display = 'none');
        // Hide any lingering status notification from single mode
        const filterStatus = document.getElementById('filterStatus');
        if (filterStatus) filterStatus.style.display = 'none';
        bulkPanel.style.display = '';
        // Activate flex row layout so bulk content + queue sit side by side
        contentWrapper.classList.add('bulk-mode-active');
        singlePanel.classList.add('queue-only');
        // Lazy init drop zone on first bulk activation
        if (!bulkState.initialized) {
            bulkState.initialized = true;
            bulkInitDropZone();
            document.addEventListener('click', bulkHandleDropdownOutsideClick);
        }
        // Bulk mode: no default distributor — user must select or auto-detect
        state.currentDistributor = null;
        document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
        // Update distributor badges AFTER null reset so stale single-mode value is cleared
        updateBulkDistributorBadges();
        bulkUpdateLoadButtonState();
    }

    // Sync pricing toggle to active mode's pricing state
    const activePricing = getActivePricingMode();
    document.querySelectorAll('.pricing-toggle-btn').forEach(btn =>
        btn.classList.toggle('active', btn.dataset.price === activePricing)
    );
    // Hide pricing toggle in single mode (MSRP only)
    const pricingToggle = document.getElementById('pricingToggle');
    if (pricingToggle) {
        pricingToggle.style.display = (mode === 'single') ? 'none' : '';
    }
            // Customer Discount: hidden by default in single mode, visible in bulk mode
            var queuePanel = document.querySelector('.queue-panel');
            var discountToggleBtn = document.getElementById('discountVisibilityToggle');
            var eyeOpen = document.getElementById('discountEyeOpen');
            var eyeClosed = document.getElementById('discountEyeClosed');
            if (queuePanel) {
                if (mode === 'single') {
                    queuePanel.classList.add('discount-fields-hidden');
                    if (discountToggleBtn) discountToggleBtn.classList.add('fields-hidden');
                    if (eyeOpen) eyeOpen.style.display = 'none';
                    if (eyeClosed) eyeClosed.style.display = '';
                } else {
                    queuePanel.classList.remove('discount-fields-hidden');
                    if (discountToggleBtn) discountToggleBtn.classList.remove('fields-hidden');
                    if (eyeOpen) eyeOpen.style.display = '';
                    if (eyeClosed) eyeClosed.style.display = 'none';
                }
            }
    // Re-render queue for active mode
    updateQueueUI();
    updateFooterStats();
}

function handleBulkToggleClick() {
    if (state.searchMode === 'bulk') {
        setSearchMode('single');
        document.getElementById('bulkToggle').classList.remove('active');
    } else {
        setSearchMode('bulk');
        document.getElementById('bulkToggle').classList.add('active');
    }
}

function bulkUpdateLoadButtonState() {
    const loadBtn = document.getElementById('bulkLoadProductsBtn');
    if (!loadBtn) return;

    const hasDistributor = !!state.currentDistributor;
    const hasPasteContent = !!(document.getElementById('bulkPasteArea') && document.getElementById('bulkPasteArea').value.trim());
    const hasFile = !!(bulkState.fileRows && bulkState.fileRows.length > 0);
    const hasInput = hasFile || hasPasteContent;

    let shouldDisable = false;
    let pulseButtons = false;
    let statusMsg = null;
    // Reason shown beside the button. The status bar message alone was easy
    // to miss and was overwritten by the next action (Auto Map / Apply).
    let hint = '';
    const pickDistHint = 'Select a distributor from the <a onclick="toggleDistMenu(event)">Distributors</a> menu at the top to enable Load Products.';

    if (!hasInput) {
        // No file or paste — disable but no pulse (user hasn't done anything yet)
        shouldDisable = true;
        hint = 'Upload a quote or paste MPNs to enable Load Products.';
    } else if (hasFile && bulkState.detectionSucceeded && hasDistributor && bulkState.detectedDistributor !== state.currentDistributor
               // A TD SYNNEX quote is also right for the Sony Pro / Sony
               // Consumer tabs (they are TD SYNNEX accounts)
               && !(bulkState.detectedDistributor === 'tdsynnex' && isTdFamily(state.currentDistributor))) {
        // File mode: detection succeeded but user selected WRONG distributor
        shouldDisable = true;
        pulseButtons = true;
        const detectedName = DISTRIBUTORS[bulkState.detectedDistributor]?.name || bulkState.detectedDistributor;
        const selectedName = DISTRIBUTORS[state.currentDistributor]?.name || state.currentDistributor;
        statusMsg = { text: 'Detected ' + detectedName + ' in file but ' + selectedName + ' is selected. Please select ' + detectedName + ' to proceed.', type: 'warning' };
        hint = statusMsg.text;
    } else if (hasFile && !bulkState.detectionSucceeded && !hasDistributor) {
        // File mode: detection failed AND no distributor selected
        shouldDisable = true;
        pulseButtons = true;
        statusMsg = { text: 'Could not auto-detect distributor from file. You must choose a distributor manually to proceed.', type: 'warning' };
        hint = 'This file doesn\'t name a distributor we recognize. ' + pickDistHint + ' (Use Vendor Direct for manufacturer quotes, e.g. Extron.)';
    } else if (hasPasteContent && !hasDistributor) {
        // Paste mode: no distributor selected
        shouldDisable = true;
        pulseButtons = true;
        statusMsg = { text: 'Please select a distributor to proceed.', type: 'warning' };
        hint = pickDistHint;
    } else if (!hasDistributor) {
        // Has input but no distributor — disable, no pulse (shouldn't normally reach here)
        shouldDisable = true;
        hint = pickDistHint;
    }

    loadBtn.disabled = shouldDisable;
    const hintEl = document.getElementById('bulkLoadHint');
    if (hintEl) hintEl.innerHTML = shouldDisable ? hint : '';

    // Pulse animation on distributor buttons
    const tabsContainer = document.querySelector('.distributor-tabs');
    if (tabsContainer) {
        if (pulseButtons) {
            tabsContainer.classList.add('pulse-attention');
        } else {
            tabsContainer.classList.remove('pulse-attention');
        }
    }

    // Show persistent status message if needed
    if (statusMsg) {
        showStatus(statusMsg.text, statusMsg.type);
    }
}

// =====================================================
// BULK SEARCH — FILE & PASTE HANDLING (Phase 2d)
// =====================================================

/**
 * Initialize drag/drop event listeners on the bulk drop zone.
 * Called once lazily when bulk mode is first activated.
 */
function bulkInitDropZone() {
    const dropZone = document.getElementById('bulkDropZone');
    if (!dropZone) return;

    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'copy';
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');

        const files = e.dataTransfer.files;
        if (files.length > 0) {
            const fileInput = document.getElementById('bulkFileInput');
            if (fileInput) {
                fileInput.files = files;
                bulkHandleFileSelect({ target: fileInput });
            }
        }
    });

    console.log('[BulkSearch] Drop zone initialized');
}

/**
 * Handle file selection for bulk search (file input or drag/drop).
 * Reads the file with SheetJS and stores the workbook in bulkState.
 */
function bulkHandleFileSelect(event) {
    const file = event.target.files ? event.target.files[0] : null;
    if (!file) return;

    const dropZone = document.getElementById('bulkDropZone');
    const statusEl = document.getElementById('bulkDropZoneStatus');
    const spinner = document.getElementById('bulkLoadingSpinner');

    if (statusEl) {
        statusEl.textContent = `Processing ${file.name}...`;
        statusEl.style.color = 'var(--color-warning)';
    }

    // Show loading spinner
    if (spinner) spinner.classList.add('visible');

    const reader = new FileReader();

    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            // raw: keep CSV cells as typed, so part numbers like "02134-001"
            // aren't turned into dates (only affects CSV/text files)
            const workbook = XLSX.read(data, { type: 'array', raw: true });

            bulkState.workbook = workbook;
            bulkState.fileName = file.name;

            // Sheet selector (Phase 3 elements — guard since they don't exist yet)
            const el = document.getElementById('bulkSheetSelect');
            if (el) {
                if (workbook.SheetNames.length > 1) {
                    el.innerHTML = '';
                    workbook.SheetNames.forEach((name, index) => {
                        const option = document.createElement('option');
                        option.value = index;
                        option.textContent = name;
                        el.appendChild(option);
                    });
                    el.classList.add('visible');
                    const label = document.getElementById('bulkSheetSelectLabel');
                    if (label) label.classList.add('visible');
                } else {
                    el.classList.remove('visible');
                    const label = document.getElementById('bulkSheetSelectLabel');
                    if (label) label.classList.remove('visible');
                }
            }

            // Load first sheet by default
            bulkLoadSheetData(0);

            // Update drop zone UI on success
            if (dropZone) dropZone.classList.add('has-file');
            const clearBtn = document.getElementById('bulkDropZoneClearBtn');
            if (clearBtn) clearBtn.classList.add('visible');
            if (statusEl) {
                statusEl.textContent = `${file.name} loaded`;
                statusEl.style.color = 'var(--color-success)';
            }

            console.log(`[BulkSearch] Loaded ${workbook.SheetNames.length} sheet(s) from ${file.name}`);
        } catch (err) {
            console.error('[BulkSearch] Parse error:', err);
            if (statusEl) {
                statusEl.textContent = `Error: ${err.message}`;
                statusEl.style.color = 'var(--color-error)';
            }
        } finally {
            // Hide spinner regardless of outcome
            if (spinner) spinner.classList.remove('visible');
        }
    };

    reader.onerror = function() {
        if (statusEl) {
            statusEl.textContent = 'Error reading file';
            statusEl.style.color = 'var(--color-error)';
        }
        if (spinner) spinner.classList.remove('visible');
    };

    reader.readAsArrayBuffer(file);
}

/**
 * Load data from a specific sheet in the bulk workbook.
 * Stores raw 2D array in bulkState.fileRows.
 */
function bulkLoadSheetData(sheetIndex) {
    if (!bulkState.workbook) return;

    const sheetName = bulkState.workbook.SheetNames[sheetIndex];
    const worksheet = bulkState.workbook.Sheets[sheetName];

    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });

    if (rows.length === 0) {
        console.warn('[BulkSearch] Empty sheet:', sheetName);
        bulkState.fileRows = [];
        bulkHideSpreadsheetPreview();
        return;
    }

    bulkState.fileRows = rows;
    console.log(`[BulkSearch] Loaded ${rows.length} rows from sheet: ${sheetName}`);

    // Auto-detect distributor from spreadsheet content (Phase 9.2 Step 2)
    console.log('[BulkDetect] About to call bulkDetectDistributor(), fileRows length:', bulkState.fileRows.length);
    bulkDetectDistributor();

    // Phase 3: Enable mappings panel and render preview
    const mappingsPanel = document.getElementById('bulkMappingsPanel');
    if (mappingsPanel) mappingsPanel.classList.remove('disabled');

    // Populate column dropdowns from row 0 (default header row 1) without auto-selecting
    bulkUpdateColumnSelectionDropdown(0, null, true);

    // Render preview immediately
    bulkState.userManuallyZoomed = false;
    bulkState.previewZoom = 55;
    bulkRenderSpreadsheetPreview();

    showStatus('File loaded \u2014 use Auto Map or select columns manually', 'info');
}

/**
 * Auto Map button handler: detects header row, fetches mapping rules,
 * auto-maps columns, and detects last data row.
 */
function bulkAutoMapColumns() {
    if (!bulkState.fileRows || bulkState.fileRows.length === 0) {
        showStatus('Load a file first', 'warning');
        return;
    }

    // Re-detect distributor
    bulkDetectDistributor();

    // Auto-detect header row (async), then fetch rules, then map columns
    bulkAutoDetectHeaderRow().then(function(detectedHeaderRow) {
        var headerRowInput = document.getElementById('bulkHeaderRowInput');
        if (headerRowInput) {
            headerRowInput.value = detectedHeaderRow + 1; // 1-based for UI
        }
        console.log('[BulkAutoMap] Setting header row to', detectedHeaderRow + 1);

        return bulkFetchMappingRules().then(function(rules) {
            bulkUpdateColumnSelectionDropdown(detectedHeaderRow, rules);

            var lastRow = bulkAutoDetectLastRow(detectedHeaderRow);
            var bulkLastRowInput = document.getElementById('bulkLastRowInput');
            if (bulkLastRowInput && lastRow > detectedHeaderRow) {
                bulkLastRowInput.value = lastRow + 1;
                console.log('[BulkAutoMap] Auto-detected last data row:', lastRow + 1);
            }
        });
    }).then(function() {
        bulkState.userManuallyZoomed = false;
        bulkState.previewZoom = 55;
        bulkRenderSpreadsheetPreview();

        var headerRowInput = document.getElementById('bulkHeaderRowInput');
        var lastRowInput = document.getElementById('bulkLastRowInput');
        var detectedRow = headerRowInput ? parseInt(headerRowInput.value) : 1;
        var detectedLastRow = lastRowInput ? lastRowInput.value : '';
        var statusMsg = 'Auto-mapped: header row ' + detectedRow;
        if (detectedLastRow) statusMsg += ', last row ' + detectedLastRow;
        showStatus(statusMsg, 'info');
    });
}

// =====================================================
// BULK SEARCH — Phase 9.2+9.4: Mapping Rules Editor
// =====================================================

var _bulkMappingRulesResizeInited = false;

// Column definitions for the mapping rules editor
var BULK_RULES_COLUMNS = [
    { key: 'distributor', label: 'Distributor', collapsible: false, editable: false },
    { key: 'sheet_name', label: 'Sheet', collapsible: true, editable: true },
    { key: 'mpn', label: 'MPN', collapsible: true, editable: true },
    { key: 'qty', label: 'QTY', collapsible: true, editable: true },
    { key: 'price', label: 'Price', collapsible: true, editable: true },
    { key: 'vpn', label: 'VPN', collapsible: true, editable: true },
    { key: 'msrp', label: 'MSRP', collapsible: true, editable: true }
];

var BULK_RULES_DIST_NAMES = { ingram: 'Ingram Micro', tdsynnex: 'TD Synnex', adiglobal: 'ADI Global' };

// Track collapsed columns and current edit cell
var _bulkRuleCollapsedCols = {};
var _bulkRulesCurrentEditCell = null;

function bulkToggleMappingRulesPanel() {
    var panel = document.getElementById('bulkMappingRulesPanel');
    var btn = document.getElementById('bulkMappingRulesBtn');
    if (!panel) return;

    var isVisible = panel.style.display !== 'none';

    if (isVisible) {
        panel.style.display = 'none';
        if (btn) btn.classList.remove('active');
    } else {
        bulkFetchAllMappingRules();
        panel.style.display = 'block';
        if (btn) btn.classList.add('active');
        if (!_bulkMappingRulesResizeInited) {
            initBulkMappingRulesResize();
            _bulkMappingRulesResizeInited = true;
        }
        document.getElementById('bulkMappingRulesPanel').scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
}

function initBulkMappingRulesResize() {
    var handle = document.getElementById('bulkMappingRulesResize');
    var wrap = document.getElementById('bulkMappingRulesTableContainer');
    if (!handle || !wrap) return;

    var isResizing = false;
    var startY = 0;
    var startH = 0;

    handle.addEventListener('mousedown', function(e) {
        isResizing = true;
        startY = e.clientY;
        startH = wrap.offsetHeight;
        document.body.style.cursor = 'ns-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', function(e) {
        if (!isResizing) return;
        var delta = e.clientY - startY;
        var newH = Math.max(100, Math.min(600, startH + delta));
        wrap.style.maxHeight = newH + 'px';
    });

    document.addEventListener('mouseup', function() {
        if (isResizing) {
            isResizing = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });

    console.log('[BulkRulesEditor] Resize handle initialized');
}

function bulkFetchAllMappingRules() {
    var url = SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?select=distributor,sheet_name,mpn,qty,price,vpn,msrp&order=distributor.asc';

    fetch(url, {
        headers: {
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + SUPABASE_ANON_KEY
        }
    })
    .then(function(res) { return res.json(); })
    .then(function(rows) {
        console.log('[BulkRulesEditor] Fetched', rows.length, 'mapping rules');
        bulkRenderMappingRulesTable(rows);
    })
    .catch(function(err) {
        console.error('[BulkRulesEditor] Failed to fetch rules:', err);
        var tbody = document.getElementById('bulkMappingRulesTableBody');
        if (tbody) {
            tbody.innerHTML = '<tr><td colspan="7" style="text-align: center; color: var(--color-text-muted); padding: 12px;">Failed to load mapping rules</td></tr>';
        }
    });
}

function bulkRenderMappingRulesTable(rows) {
    if (!rows || rows.length === 0) {
        var tbody = document.getElementById('bulkMappingRulesTableBody');
        if (tbody) {
            tbody.innerHTML = '<tr><td colspan="7" style="text-align: center; color: var(--color-text-muted); padding: 12px;">No mapping rules found</td></tr>';
        }
        return;
    }

    bulkRenderMappingRulesHeader();
    bulkRenderMappingRulesBody(rows);
    bulkSetupRuleColumnResizeHandles();
}

function bulkRenderMappingRulesHeader() {
    var headerRow = document.getElementById('bulkMappingRulesHeaderRow');
    if (!headerRow) return;
    var html = '';

    for (var i = 0; i < BULK_RULES_COLUMNS.length; i++) {
        var col = BULK_RULES_COLUMNS[i];
        var isCollapsed = !!_bulkRuleCollapsedCols[i];
        var colClass = isCollapsed ? ' bulk-rules-col-collapsed' : '';

        html += '<th class="' + colClass.trim() + '" data-col="' + i + '">';
        html += '<span class="bulk-rules-col-label">' + col.label + '</span>';

        if (col.collapsible) {
            html += '<button class="bulk-rules-col-toggle" data-col="' + i + '" title="' + (isCollapsed ? 'Expand' : 'Collapse') + ' column">';
            html += '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M19 9l-7 7-7-7"/></svg>';
            html += '</button>';
        }

        // Resize handle (skip last column)
        if (i < BULK_RULES_COLUMNS.length - 1) {
            html += '<div class="bulk-rules-col-resize" data-col="' + i + '"></div>';
        }

        html += '</th>';
    }

    headerRow.innerHTML = html;

    // Bind toggle events on chevron buttons
    var toggleBtns = headerRow.querySelectorAll('.bulk-rules-col-toggle');
    for (var t = 0; t < toggleBtns.length; t++) {
        (function(btn) {
            btn.addEventListener('click', function(e) {
                e.stopPropagation();
                var colIdx = parseInt(btn.getAttribute('data-col'), 10);
                bulkToggleRuleColumn(colIdx);
            });
        })(toggleBtns[t]);
    }

    // Bind click-to-expand on collapsed column headers
    var allThs = headerRow.querySelectorAll('th[data-col]');
    for (var h = 0; h < allThs.length; h++) {
        (function(th) {
            th.addEventListener('click', function() {
                var colIdx = parseInt(th.getAttribute('data-col'), 10);
                if (_bulkRuleCollapsedCols[colIdx]) {
                    bulkToggleRuleColumn(colIdx);
                }
            });
        })(allThs[h]);
    }
}

function bulkRenderMappingRulesBody(data) {
    var tbody = document.getElementById('bulkMappingRulesTableBody');
    if (!tbody) return;
    var html = '';

    for (var r = 0; r < data.length; r++) {
        var row = data[r];
        var isUniversal = row.distributor === 'universal';
        var rowClass = isUniversal ? ' class="bulk-rules-universal-row"' : '';

        html += '<tr' + rowClass + ' data-distributor="' + escapeHtml(row.distributor) + '">';

        // Distributor cell
        if (isUniversal) {
            html += '<td><span class="bulk-rules-universal-label">Universal</span>';
            html += '<span class="bulk-rules-universal-sub">(fallback)</span></td>';
        } else {
            var name = BULK_RULES_DIST_NAMES[row.distributor] || row.distributor;
            html += '<td>' + escapeHtml(name) + '</td>';
        }

        // Data cells
        for (var c = 1; c < BULK_RULES_COLUMNS.length; c++) {
            var col = BULK_RULES_COLUMNS[c];
            var value = row[col.key] || '';
            var isCollapsed = !!_bulkRuleCollapsedCols[c];
            var tdClass = 'bulk-rules-editable';
            if (isCollapsed) tdClass += ' bulk-rules-col-collapsed';

            html += '<td class="' + tdClass + '" data-col="' + c + '" data-field="' + col.key + '" data-distributor="' + escapeHtml(row.distributor) + '">';

            // Edit icon
            html += '<svg class="bulk-rules-edit-icon" width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">';
            html += '<path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>';
            html += '<path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>';

            // Content
            html += '<span class="bulk-rules-cell-content">';
            if (value) {
                html += bulkRenderKeywordTags(value);
            } else {
                html += '<span class="bulk-rules-cell-empty">(none)</span>';
            }
            html += '</span>';

            // Collapsed indicator
            html += '<span class="bulk-rules-cell-collapsed-indicator ' + (value ? 'has-data' : 'no-data') + '"></span>';

            html += '</td>';
        }

        html += '</tr>';
    }

    tbody.innerHTML = html;

    // Bind click-to-edit on editable cells
    var editCells = tbody.querySelectorAll('td.bulk-rules-editable');
    for (var e = 0; e < editCells.length; e++) {
        (function(cell) {
            cell.addEventListener('click', function() {
                if (cell.classList.contains('bulk-rules-col-collapsed')) return;
                bulkEditMappingRuleCell(cell);
            });
        })(editCells[e]);
    }
}

function bulkRenderKeywordTags(value) {
    var parts = value.split(',');
    var html = '<span class="bulk-rules-keywords">';
    for (var i = 0; i < parts.length; i++) {
        var kw = parts[i].trim();
        if (kw) {
            html += '<span class="bulk-rules-keyword-tag">' + escapeHtml(kw) + '</span>';
        }
    }
    html += '</span>';
    return html;
}

function bulkEditMappingRuleCell(td) {
    // If already editing another cell, save it first
    if (_bulkRulesCurrentEditCell && _bulkRulesCurrentEditCell !== td) {
        bulkFinishEditingRuleCell(_bulkRulesCurrentEditCell, true);
    }
    if (td.classList.contains('bulk-rules-editing')) return;

    var field = td.getAttribute('data-field');
    var distributor = td.getAttribute('data-distributor');

    // Extract current raw value from tags
    var tags = td.querySelectorAll('.bulk-rules-keyword-tag');
    var currentValue = '';
    if (tags.length > 0) {
        var vals = [];
        for (var i = 0; i < tags.length; i++) {
            vals.push(tags[i].textContent);
        }
        currentValue = vals.join(', ');
    }

    td.classList.add('bulk-rules-editing');
    _bulkRulesCurrentEditCell = td;

    var textarea = document.createElement('textarea');
    textarea.className = 'bulk-rules-edit-textarea';
    textarea.value = currentValue;
    textarea.placeholder = 'e.g. keyword1, keyword2';
    textarea.setAttribute('data-original', currentValue);

    var hint = document.createElement('div');
    hint.className = 'bulk-rules-edit-hint';
    hint.innerHTML = '<span><kbd>Enter</kbd> save &middot; <kbd>Esc</kbd> cancel</span>';

    // Clear cell and insert editor
    td.innerHTML = '';
    td.appendChild(textarea);
    td.appendChild(hint);

    // Auto-size
    bulkAutoResizeRuleTextarea(textarea);
    textarea.focus();
    textarea.select();

    // Events
    textarea.addEventListener('input', function() {
        bulkAutoResizeRuleTextarea(textarea);
    });

    textarea.addEventListener('keydown', function(e) {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            bulkFinishEditingRuleCell(td, true);
        }
        if (e.key === 'Escape') {
            e.preventDefault();
            bulkFinishEditingRuleCell(td, false);
        }
    });

    textarea.addEventListener('blur', function() {
        // Small delay to allow button clicks
        setTimeout(function() {
            if (td.classList.contains('bulk-rules-editing')) {
                bulkFinishEditingRuleCell(td, true);
            }
        }, 150);
    });
}

function bulkAutoResizeRuleTextarea(textarea) {
    textarea.style.height = 'auto';
    textarea.style.height = Math.max(52, textarea.scrollHeight) + 'px';
}

function bulkFinishEditingRuleCell(td, shouldSave) {
    var textarea = td.querySelector('.bulk-rules-edit-textarea');
    if (!textarea) return;

    var field = td.getAttribute('data-field');
    var distributor = td.getAttribute('data-distributor');
    var originalValue = textarea.getAttribute('data-original') || '';
    var newValue = textarea.value.trim().toLowerCase();

    // Normalize: trim each keyword, remove empty, deduplicate
    if (newValue) {
        var parts = newValue.split(',');
        var seen = {};
        var cleaned = [];
        for (var i = 0; i < parts.length; i++) {
            var kw = parts[i].trim();
            if (kw && !seen[kw]) {
                seen[kw] = true;
                cleaned.push(kw);
            }
        }
        newValue = cleaned.join(',');
    }

    // Build normalized original for comparison
    var normalizedOriginal = originalValue.split(',').map(function(k) { return k.trim(); }).filter(function(k) { return k; }).join(',');

    if (!shouldSave) {
        // Revert to original
        newValue = normalizedOriginal;
    }

    td.classList.remove('bulk-rules-editing');
    _bulkRulesCurrentEditCell = null;

    // Rebuild cell content
    bulkRestoreMappingRuleCell(td, distributor, field, newValue);

    if (shouldSave && newValue !== normalizedOriginal) {
        bulkSaveMappingRuleField(distributor, field, newValue, td);
    }
}

function bulkSaveMappingRuleField(distributor, field, newValue, td) {
    var patchUrl = SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?distributor=eq.' +
        encodeURIComponent(distributor);

    var patchBody = { updated_at: new Date().toISOString() };
    patchBody[field] = newValue;

    fetch(patchUrl, {
        method: 'PATCH',
        headers: {
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + SUPABASE_ANON_KEY,
            'Content-Type': 'application/json',
            'Prefer': 'return=minimal'
        },
        body: JSON.stringify(patchBody)
    })
    .then(function(res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        console.log('[BulkRulesEditor] Saved ' + field + ' for ' + distributor + ':', newValue);
    })
    .catch(function(err) {
        console.error('[BulkRulesEditor] Failed to save:', err);
        showStatus('Failed to save mapping rule', 'error');
    });
}

function bulkRestoreMappingRuleCell(td, distributor, field, value) {
    var html = '';
    html += '<svg class="bulk-rules-edit-icon" width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">';
    html += '<path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>';
    html += '<path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>';
    html += '<span class="bulk-rules-cell-content">';
    if (value) {
        html += bulkRenderKeywordTags(value);
    } else {
        html += '<span class="bulk-rules-cell-empty">(none)</span>';
    }
    html += '</span>';
    html += '<span class="bulk-rules-cell-collapsed-indicator ' + (value ? 'has-data' : 'no-data') + '"></span>';
    td.innerHTML = html;

    // Re-bind click
    td.addEventListener('click', function() {
        if (!td.classList.contains('bulk-rules-col-collapsed')) {
            bulkEditMappingRuleCell(td);
        }
    });
}

function bulkToggleRuleColumn(colIndex) {
    _bulkRuleCollapsedCols[colIndex] = !_bulkRuleCollapsedCols[colIndex];
    console.log('[BulkRulesEditor] Column ' + colIndex + ' collapsed:', _bulkRuleCollapsedCols[colIndex]);
    bulkApplyCollapsedCols();
}

function bulkApplyCollapsedCols() {
    var table = document.querySelector('.bulk-rules-table');
    if (!table) return;

    // Update colgroup
    var cols = document.querySelectorAll('#bulkMappingRulesColgroup col');
    var expandedCount = 0;
    for (var i = 0; i < BULK_RULES_COLUMNS.length; i++) {
        if (i === 0) continue; // distributor col stays fixed
        if (!_bulkRuleCollapsedCols[i]) expandedCount++;
    }

    for (var j = 0; j < cols.length; j++) {
        if (j === 0) {
            cols[j].style.width = '100px';
        } else if (_bulkRuleCollapsedCols[j]) {
            cols[j].style.width = '32px';
        } else {
            // Distribute remaining space equally among expanded columns
            cols[j].style.width = (1 / expandedCount * 100) + '%';
        }
    }

    // Update header
    var ths = table.querySelectorAll('thead th');
    for (var h = 0; h < ths.length; h++) {
        var isCollapsed = !!_bulkRuleCollapsedCols[h];
        if (isCollapsed) {
            ths[h].classList.add('bulk-rules-col-collapsed');
        } else {
            ths[h].classList.remove('bulk-rules-col-collapsed');
        }
        var toggle = ths[h].querySelector('.bulk-rules-col-toggle');
        if (toggle) {
            toggle.title = isCollapsed ? 'Expand column' : 'Collapse column';
        }
    }

    // Update body cells
    var tds = table.querySelectorAll('tbody td[data-col]');
    for (var d = 0; d < tds.length; d++) {
        var ci = parseInt(tds[d].getAttribute('data-col'), 10);
        if (_bulkRuleCollapsedCols[ci]) {
            tds[d].classList.add('bulk-rules-col-collapsed');
        } else {
            tds[d].classList.remove('bulk-rules-col-collapsed');
        }
    }
}

function bulkSetupRuleColumnResizeHandles() {
    var handles = document.querySelectorAll('.bulk-rules-col-resize');
    for (var i = 0; i < handles.length; i++) {
        (function(handle) {
            var colIdx = parseInt(handle.getAttribute('data-col'), 10);
            var isDragging = false;
            var startX = 0;
            var startWidth = 0;
            var colEl = null;

            handle.addEventListener('mousedown', function(e) {
                isDragging = true;
                startX = e.clientX;
                colEl = document.querySelectorAll('#bulkMappingRulesColgroup col')[colIdx];
                var th = handle.parentElement;
                startWidth = th.offsetWidth;
                document.body.style.cursor = 'col-resize';
                document.body.style.userSelect = 'none';
                e.preventDefault();
                e.stopPropagation();
            });

            document.addEventListener('mousemove', function(e) {
                if (!isDragging) return;
                var delta = e.clientX - startX;
                var newW = Math.max(40, startWidth + delta);
                if (colEl) colEl.style.width = newW + 'px';
            });

            document.addEventListener('mouseup', function() {
                if (isDragging) {
                    isDragging = false;
                    document.body.style.cursor = '';
                    document.body.style.userSelect = '';
                }
            });
        })(handles[i]);
    }
}

/**
 * Parse SKUs from the bulk paste textarea.
 * Deduplicates and normalizes (spaces→#).
 * Stores result in bulkState.parsedSkus.
 */
function bulkParsePastedSKUs() {
    const textarea = document.getElementById('bulkPasteArea');
    if (!textarea) return;

    const text = textarea.value.trim();

    if (!text) {
        bulkState.parsedSkus = [];
        bulkUpdateParsedPreview();
        bulkUpdateLoadButtonState();
        updateFooterStats();
        console.log('[BulkSearch] Parsed 0 SKUs from paste (empty input)');
        return;
    }

    const skus = text
        .split(/\r?\n/)
        .filter(line => line.trim().length > 0)
        .flatMap(line => {
            const normalized = line.trim().replace(/\s+/g, '#');
            // Split on comma or tab (separators within a line)
            return normalized.split(/[,\t]+/);
        })
        .map(s => s.trim().toUpperCase())
        .filter(s => s.length > 0);

    // Deduplicate
    bulkState.parsedSkus = [...new Set(skus)];
    console.log(`[BulkSearch] Parsed ${bulkState.parsedSkus.length} SKUs from paste`);
    bulkUpdateParsedPreview();
    bulkUpdateLoadButtonState();
    updateFooterStats();
    scrollToPanel('bulkParsedRow');
}

// =====================================================
// BULK SEARCH — Phase 3: Spreadsheet Preview & Column Mapping
// =====================================================

function bulkEscapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}

function bulkConvertSpacesToHash(value) {
    if (!value || typeof value !== 'string') return value;
    return value.trim().replace(/\s+/g, '#');
}

function bulkShowToast(id, message, containerId) {
    const existing = document.getElementById(id);
    if (existing) existing.remove();
    const container = document.getElementById(containerId);
    if (!container) return;
    const toast = document.createElement('div');
    toast.id = id;
    toast.className = 'selection-flash';
    toast.textContent = message;
    toast.style.cssText = 'position:absolute;top:8px;left:50%;transform:translateX(-50%);z-index:100;padding:4px 12px;border-radius:4px;font-size:12px;font-weight:600;background:var(--color-accent);color:white;pointer-events:none;';
    container.appendChild(toast);
    setTimeout(() => toast.remove(), 1500);
}

function bulkShowHideWarning(message) {
    bulkShowToast('bulkHideWarning', message, 'bulkPreviewSectionContainer');
}

// =====================================================
// BULK SEARCH — Phase 3c: Preview Zoom, Column Mapping & Render
// =====================================================

function bulkUpdatePreviewZoom() {
    const wrapper = document.getElementById('bulkPreviewTableWrapper');
    const zoomLabel = document.getElementById('bulkZoomLevel');

    wrapper.style.transform = `scale(${bulkState.previewZoom / 100})`;
    wrapper.style.transformOrigin = 'top left';
    zoomLabel.textContent = `${bulkState.previewZoom}%`;
}

function bulkZoomPreview(direction) {
    const minZoom = 25;
    const maxZoom = 150;
    const step = 5;

    bulkState.previewZoom += direction * step;
    bulkState.previewZoom = Math.max(minZoom, Math.min(maxZoom, bulkState.previewZoom));
    bulkState.userManuallyZoomed = true;
    bulkUpdatePreviewZoom();
}

/**
 * Determine the last column (0-based) that contains actual data
 * across the visible row range (header through last row).
 */
function bulkGetLastDataRow(rows) {
    for (let r = rows.length - 1; r >= 0; r--) {
        const row = rows[r];
        if (!row) continue;
        for (let c = 0; c < row.length; c++) {
            if (row[c] !== undefined && row[c] !== null && String(row[c]).trim() !== '') {
                return r;
            }
        }
    }
    return 0;
}

function bulkGetLastDataColumn(rows, startRow, endRow) {
    let maxCol = 0;
    for (let r = startRow; r < endRow && r < rows.length; r++) {
        const row = rows[r];
        if (!row) continue;
        for (let c = row.length - 1; c >= 0; c--) {
            if (row[c] !== undefined && row[c] !== null && String(row[c]).trim() !== '') {
                if (c > maxCol) maxCol = c;
                break;
            }
        }
    }
    return maxCol;
}

function bulkAutoFitPreview() {
    if (bulkState.userHasResized) return; // User manually resized, don't auto-fit

    const wrapper = document.getElementById('bulkPreviewTableWrapper');
    const table = document.getElementById('bulkPreviewTable');
    const previewEl = document.getElementById('bulkSpreadsheetPreview');
    const scrollArea = document.getElementById('bulkPreviewContainer');

    if (!table || !wrapper || !previewEl || !scrollArea) return;

    // Disable CSS transition so getBoundingClientRect() measures final transform instantly
    wrapper.style.transition = 'none';

    // --- Step 1: Auto-fit zoom (width) if user hasn't manually zoomed ---
    if (!bulkState.userManuallyZoomed) {
        // Temporarily reset zoom to measure natural table width
        wrapper.style.transform = 'scale(1)';
        const naturalTableWidth = table.offsetWidth;
        const panelWidth = scrollArea.clientWidth - 10; // Small padding buffer

        if (naturalTableWidth > 0 && panelWidth > 0) {
            // Calculate zoom that fits table width to panel width
            const fitZoom = Math.floor((panelWidth / naturalTableWidth) * 100);

            if (fitZoom >= 55) {
                // Content fits at 55% or is narrower — zoom IN to fill width (cap at 100%)
                bulkState.previewZoom = Math.min(fitZoom, 100);
            } else {
                // Content is wider than panel at 55% — keep 55%, allow horizontal scroll
                bulkState.previewZoom = 55;
            }
        }

        bulkUpdatePreviewZoom();
    }

    // --- Step 2: Auto-fit height (priority) — snap to show all selected rows ---
    // getBoundingClientRect() forces a synchronous layout reflow, so the zoom
    // transform set in Step 1 is already applied when we measure here.

    // Measure the fixed chrome (header, toolbar, legend) — everything except the scroll area
    const previewRect = previewEl.getBoundingClientRect();
    const scrollRect = scrollArea.getBoundingClientRect();
    const chromeHeight = scrollRect.top - previewRect.top; // height of header + toolbar above scroll area

    const legend = previewEl.querySelector('.preview-legend');
    const legendHeight = legend ? legend.offsetHeight : 0;

    // Get scaled table height from the actual rendered bounding rect
    const tableRect = table.getBoundingClientRect();
    const scaledTableHeight = tableRect.height;

    // Target height: chrome above + scaled table + legend below + padding + scrollbar
    const BOTTOM_PADDING = 2;
    const SCROLLBAR_HEIGHT = 16; // Account for horizontal scrollbar
    const MIN_HEIGHT = 80;
    const targetHeight = chromeHeight + scaledTableHeight + legendHeight + BOTTOM_PADDING + SCROLLBAR_HEIGHT;
    const finalHeight = Math.max(MIN_HEIGHT, Math.ceil(targetHeight));

    const currentHeight = previewEl.offsetHeight;

    if (Math.abs(finalHeight - currentHeight) > 2) {
        previewEl.style.height = `${finalHeight}px`;
        console.log(`[BulkAutoFit] Snap-fit: content needs ${Math.ceil(targetHeight)}px at ${bulkState.previewZoom}% zoom -> ${finalHeight}px (was ${currentHeight}px)`);
    }

    // Force reflow to commit the instant (non-animated) transform, then restore CSS transition
    wrapper.offsetHeight;
    wrapper.style.transition = '';
}

function bulkResetColumnDropdowns() {
    document.getElementById('bulkColumnSelect').innerHTML = '<option value="">Select column...</option>';
    document.getElementById('bulkQtyColumnSelect').innerHTML = '<option value="">None</option>';
    document.getElementById('bulkResellerPriceColumnSelect').innerHTML = '<option value="">None</option>';
    document.getElementById('bulkVpnColumnSelect').innerHTML = '<option value="">None</option>';
    document.getElementById('bulkMsrpColumnSelect').innerHTML = '<option value="">None</option>';
}

function bulkAppendAutoSelectOption(selectEl, colLetter, headerText, selectId) {
    const option = document.createElement('option');
    option.value = colLetter;
    option.textContent = headerText;
    selectEl.appendChild(option);
}

function bulkUpdateColumnSelectionDropdown(headerRowIndex, rules, skipAutoSelect) {
    if (!bulkState.fileRows || bulkState.fileRows.length === 0) return;

    var headers = bulkState.fileRows[headerRowIndex] || [];

    // Compute last data column across the visible row range
    var lastRowInput = document.getElementById('bulkLastRowInput');
    var lastRowIdx = lastRowInput && lastRowInput.value ? parseInt(lastRowInput.value) - 1 : null;
    var totalRows = bulkState.fileRows.length;
    var endRow = lastRowIdx !== null ? Math.min(lastRowIdx + 1, totalRows) : totalRows;
    bulkState.lastDataColumn = bulkGetLastDataColumn(bulkState.fileRows, headerRowIndex, endRow);
    var maxDropdownCols = bulkState.lastDataColumn + 1;

    var columnSelect = document.getElementById('bulkColumnSelect');
    var qtyColumnSelect = document.getElementById('bulkQtyColumnSelect');
    var resellerPriceColumnSelect = document.getElementById('bulkResellerPriceColumnSelect');
    var vpnColumnSelect = document.getElementById('bulkVpnColumnSelect');
    var msrpColumnSelect = document.getElementById('bulkMsrpColumnSelect');

    // Use rules if provided (from Supabase), otherwise fall back to hardcoded keywords
    var mpnKeywords = (rules && rules.mpn) ? rules.mpn : ['item number', 'mpn', 'part number', 'mfg part', 'manufacturer part', 'mfr part', 'mfr.', 'sku'];
    var qtyKeywords = (rules && rules.qty) ? rules.qty : ['qty', 'quantity'];
    var priceKeywords = (rules && rules.price) ? rules.price : ['reseller price', 'reseller', 'dealer price', 'our price', 'unit price', 'unit cost', 'customer price', 'contract price', 'wholesale price', 'net price'];
    var vpnKeywords = (rules && rules.vpn) ? rules.vpn : ['vpn', 'vendor part', 'ingram part'];
    var msrpKeywords = (rules && rules.msrp) ? rules.msrp : ['msrp', 'list price', 'list', 'retail price', 'suggested retail'];

    // Reset all dropdowns
    bulkResetColumnDropdowns();

    // --- Pass 1: Populate all dropdown options (no auto-selection yet) ---
    // Also build a lookup of which columns match which field keywords
    var mpnCandidates = [];
    var qtyCandidates = [];
    var priceCandidates = [];
    var vpnCandidates = [];
    var msrpCandidates = [];

    headers.forEach(function(header, index) {
        // Skip columns beyond the last data column
        if (index >= maxDropdownCols) return;

        var colLetter = index < 26 ? String.fromCharCode(65 + index) : 'Col' + (index + 1);
        var headerText = colLetter + ': ' + (header || '(empty)');
        var headerLower = String(header).toLowerCase().trim();

        // Check if this is an "Ext"/"Extended" field (line-total columns, not unit values)
        var isExtField = /\bext\b\.?|extended/i.test(String(header));
        // Check if this is a "List Price" or "MSRP" field (not a reseller/cost price)
        var isListOrMsrp = /\blist\b|\bmsrp\b/i.test(String(header));

        // Add option to each dropdown (always — user can manually pick any column)
        var mpnOption = document.createElement('option');
        mpnOption.value = index;
        mpnOption.textContent = headerText;
        columnSelect.appendChild(mpnOption);

        var qtyOption = document.createElement('option');
        qtyOption.value = index;
        qtyOption.textContent = headerText;
        qtyColumnSelect.appendChild(qtyOption);

        var priceOption = document.createElement('option');
        priceOption.value = index;
        priceOption.textContent = headerText;
        resellerPriceColumnSelect.appendChild(priceOption);

        var vpnOption = document.createElement('option');
        vpnOption.value = index;
        vpnOption.textContent = headerText;
        vpnColumnSelect.appendChild(vpnOption);

        var msrpOption = document.createElement('option');
        msrpOption.value = index;
        msrpOption.textContent = headerText;
        msrpColumnSelect.appendChild(msrpOption);

        // Record candidate matches for auto-selection (respecting Ext exclusion)
        if (mpnKeywords.some(function(v) { return headerLower.indexOf(v) !== -1; })) {
            mpnCandidates.push(index);
        }
        if (qtyKeywords.some(function(v) { return headerLower.indexOf(v) !== -1; })) {
            qtyCandidates.push(index);
        }
        if (!isExtField && !isListOrMsrp && priceKeywords.some(function(v) { return headerLower.indexOf(v) !== -1; })) {
            priceCandidates.push(index);
        }
        if (vpnKeywords.some(function(v) { return headerLower.indexOf(v) !== -1; })) {
            vpnCandidates.push(index);
        }
        if (!isExtField && msrpKeywords.some(function(v) { return headerLower.indexOf(v) !== -1; })) {
            msrpCandidates.push(index);
        }
    });

    // --- Pass 2: Auto-select columns with priority ordering and no duplicates ---
    // Skip if caller only wants to populate options (e.g. initial file load)
    if (skipAutoSelect) return;

    // Priority: MPN → QTY → Price → VPN → MSRP
    // Each column index can only be claimed by one field
    var usedColumns = {};

    // Helper: pick the first unclaimed candidate for a dropdown
    function autoSelectFirst(selectEl, candidates, fieldName) {
        for (var i = 0; i < candidates.length; i++) {
            var colIdx = candidates[i];
            if (!usedColumns[colIdx]) {
                selectEl.value = String(colIdx);
                usedColumns[colIdx] = fieldName;
                console.log('[BulkAutoMap] Auto-selected column', colIdx, 'for', fieldName);
                return;
            }
        }
    }

    autoSelectFirst(columnSelect, mpnCandidates, 'mpn');
    autoSelectFirst(qtyColumnSelect, qtyCandidates, 'qty');
    autoSelectFirst(resellerPriceColumnSelect, priceCandidates, 'price');
    autoSelectFirst(vpnColumnSelect, vpnCandidates, 'vpn');
    autoSelectFirst(msrpColumnSelect, msrpCandidates, 'msrp');
}

function bulkRenderSpreadsheetPreview() {
    if (!bulkState.fileRows || bulkState.fileRows.length === 0) {
        bulkHideSpreadsheetPreview();
        return;
    }

    const previewEl = document.getElementById('bulkSpreadsheetPreview');
    const previewInfo = document.getElementById('bulkPreviewInfo');
    const thead = document.getElementById('bulkPreviewTableHead');
    const tbody = document.getElementById('bulkPreviewTableBody');
    const headerRowInput = document.getElementById('bulkHeaderRowInput');
    const lastRowInput = document.getElementById('bulkLastRowInput');

    const headerRowIdx = parseInt(headerRowInput.value) - 1 || 0;
    const lastRowIdx = lastRowInput.value
        ? parseInt(lastRowInput.value) - 1
        : null;
    const totalRows = bulkState.fileRows.length;

    // Determine the row range to display:
    // - Start from header row (include it for context)
    // - End at last row if specified, otherwise cap at last row with content (skip trailing empty rows)
    const startRow = headerRowIdx;
    let endRow;
    if (lastRowIdx !== null) {
        endRow = Math.min(lastRowIdx + 1, totalRows); // +1 to include last row
    } else {
        const lastDataRow = bulkGetLastDataRow(bulkState.fileRows);
        endRow = Math.min(lastDataRow + 1, totalRows); // +1 to include last data row
    }
    const displayRowCount = endRow - startRow;

    // Build column-to-class map for per-group highlighting
    const colClassMap = new Map();
    const mpnColVal = document.getElementById('bulkColumnSelect').value;
    const qtyColVal = document.getElementById('bulkQtyColumnSelect').value;
    const priceColVal = document.getElementById('bulkResellerPriceColumnSelect').value;
    const vpnColVal = document.getElementById('bulkVpnColumnSelect').value;
    const msrpColVal = document.getElementById('bulkMsrpColumnSelect').value;
    if (mpnColVal !== '') colClassMap.set(parseInt(mpnColVal), 'mapped-mpn');
    if (vpnColVal !== '') colClassMap.set(parseInt(vpnColVal), 'mapped-vpn');
    if (msrpColVal !== '') colClassMap.set(parseInt(msrpColVal), 'mapped-pricing');
    if (priceColVal !== '') colClassMap.set(parseInt(priceColVal), 'mapped-pricing');
    if (qtyColVal !== '') colClassMap.set(parseInt(qtyColVal), 'mapped-pricing');

    // Show the preview row container and add visible class
    const previewRow = document.getElementById('bulkPreviewRow');
    if (previewRow) previewRow.style.display = '';
    previewEl.classList.add('visible');

    // Count visible vs hidden for info display
    const hiddenRowCount = [...bulkState.hiddenRows].filter(r => r > headerRowIdx && (lastRowIdx === null || r < lastRowIdx)).length;
    const hiddenColCount = bulkState.hiddenColumns.size;
    let rangeInfo =
        lastRowIdx !== null
            ? `Rows ${startRow + 1}-${endRow} (${displayRowCount} rows)`
            : `Rows ${startRow + 1}-${endRow} of ${totalRows}`;
    if (hiddenRowCount > 0 || hiddenColCount > 0) {
        rangeInfo += ` | Hidden: ${hiddenRowCount > 0 ? hiddenRowCount + ' rows' : ''}${hiddenRowCount > 0 && hiddenColCount > 0 ? ', ' : ''}${hiddenColCount > 0 ? hiddenColCount + ' cols' : ''}`;
    }
    previewInfo.textContent = rangeInfo;

    // Determine column count — only columns that contain actual data (skip trailing empty columns)
    // Scan full data range (not just preview-visible rows) to find all data columns
    const dataEndRow = lastRowIdx !== null ? Math.min(lastRowIdx + 1, totalRows) : totalRows;
    bulkState.lastDataColumn = bulkGetLastDataColumn(bulkState.fileRows, startRow, dataEndRow);
    const maxCols = bulkState.lastDataColumn + 1; // +1 because lastDataColumn is 0-based

    // Build table header with hidden column support
    let theadHtml = '<tr><th class="row-header">#</th>';
    for (let c = 0; c < maxCols; c++) {
        const colLetter =
            c < 26
                ? String.fromCharCode(65 + c)
                : 'A' + String.fromCharCode(65 + c - 26);
        const mappedClass = colClassMap.has(c) ? ` ${colClassMap.get(c)}` : '';
        const isHidden = bulkState.hiddenColumns.has(c);

        if (isHidden) {
            // Hidden column - show narrow "..." indicator
            theadHtml += `<th class="hidden-col" onclick="bulkUnhideColumn(${c})" data-col="${c}" title="Click to unhide column ${colLetter}">...</th>`;
        } else {
            theadHtml += `<th class="${mappedClass}" onclick="bulkHandleColumnClick(${c})" data-col="${c}">${colLetter}</th>`;
        }
    }
    theadHtml += '</tr>';
    thead.innerHTML = theadHtml;

    // Build table body with hidden row support
    let tbodyHtml = '';
    let consecutiveHiddenIndices = [];

    for (let r = startRow; r < endRow; r++) {
        const row = bulkState.fileRows[r] || [];
        const isHeaderRow = r === headerRowIdx;
        const isLastRow = lastRowIdx !== null && r === lastRowIdx;
        const isHiddenRow = bulkState.hiddenRows.has(r) && !isHeaderRow && !isLastRow;

        // Handle hidden rows - collect consecutive hidden row indices
        if (isHiddenRow) {
            consecutiveHiddenIndices.push(r);
            continue;
        }

        // Output hidden rows indicator if we had consecutive hidden rows
        if (consecutiveHiddenIndices.length > 0) {
            tbodyHtml += bulkBuildHiddenRowsHtml(consecutiveHiddenIndices, maxCols + 1);
            consecutiveHiddenIndices = [];
        }

        let rowClass = '';
        if (isHeaderRow) rowClass = 'header-row';
        else if (isLastRow) rowClass = 'last-row';

        tbodyHtml += `<tr class="${rowClass}" onclick="bulkHandleRowClick(${r})" data-row="${r}">`;
        tbodyHtml += `<td class="row-header">${r + 1}</td>`;

        for (let c = 0; c < maxCols; c++) {
            const cellValue = row[c] !== undefined ? String(row[c]) : '';
            const isHiddenCol = bulkState.hiddenColumns.has(c);

            if (isHiddenCol) {
                // Hidden column cell
                tbodyHtml += `<td class="hidden-col" onclick="event.stopPropagation(); bulkUnhideColumn(${c})" title="Click to unhide">...</td>`;
            } else {
                const displayValue =
                    cellValue.length > 20
                        ? cellValue.substring(0, 20) + '...'
                        : cellValue;
                const mappedClass = colClassMap.has(c) ? ` ${colClassMap.get(c)}` : '';
                tbodyHtml += `<td class="${mappedClass}" title="${bulkEscapeHtml(cellValue)}">${bulkEscapeHtml(displayValue)}</td>`;
            }
        }
        tbodyHtml += '</tr>';
    }

    // Handle trailing hidden rows
    if (consecutiveHiddenIndices.length > 0) {
        tbodyHtml += bulkBuildHiddenRowsHtml(consecutiveHiddenIndices, maxCols + 1);
    }

    tbody.innerHTML = tbodyHtml;

    // Scroll preview to top on render
    const previewContainer = document.getElementById('bulkPreviewContainer');
    if (previewContainer) {
        previewContainer.scrollTop = 0;
        previewContainer.scrollLeft = 0;
    }

    // Update zoom display
    bulkUpdatePreviewZoom();
    // Auto-fit zoom (width) and snap-fit height after render
    bulkAutoFitPreview();
}

function bulkHideSpreadsheetPreview() {
    const previewRow = document.getElementById('bulkPreviewRow');
    if (previewRow) previewRow.style.display = 'none';
    document.getElementById('bulkSpreadsheetPreview').classList.remove('visible');
    // Clear selection mode and reset hide state when hiding preview
    bulkClearSelectionMode();
    bulkState.hiddenColumns.clear();
    bulkState.hiddenRows.clear();
    bulkState.userHasResized = false;
}

function bulkBuildHiddenRowsHtml(indices, colSpan) {
    const count = indices.length;
    const indicesJson = JSON.stringify(indices);
    return `<tr class="hidden-rows-indicator"><td colspan="${colSpan}" data-indices='${indicesJson}' onclick="bulkToggleHiddenRowsDropdown(event, JSON.parse(this.dataset.indices))">... ${count} hidden row${count > 1 ? 's' : ''} (click to manage) ...</td></tr>`;
}

// =====================================================
// BULK SEARCH — Phase 3c: Selection Mode, Toolbar, Mapping & Parsed Preview
// =====================================================

function bulkToggleSelectionMode(mode) {
    const previewTable = document.getElementById('bulkPreviewTable');
    const allBtns = document.getElementById('bulkSelectionToolbar').querySelectorAll('.sel-btn');

    // If clicking the same mode, deactivate
    if (bulkState.selectionMode === mode) {
        bulkState.selectionMode = null;
        allBtns.forEach(btn => btn.classList.remove('active'));
        previewTable.classList.remove('mode-row', 'mode-col', 'mode-hide-col', 'mode-hide-row');
        return;
    }

    // Activate new mode
    bulkState.selectionMode = mode;
    allBtns.forEach(btn => btn.classList.remove('active'));
    document.getElementById('bulkSelectionToolbar').querySelector(`[data-mode="${mode}"]`).classList.add('active');

    // Set table class for hover styling
    previewTable.classList.remove('mode-row', 'mode-col', 'mode-hide-col', 'mode-hide-row');
    if (mode === 'headerRow' || mode === 'lastRow') {
        previewTable.classList.add('mode-row');
    } else if (mode === 'hideCol') {
        previewTable.classList.add('mode-hide-col');
    } else if (mode === 'hideRow') {
        previewTable.classList.add('mode-hide-row');
    } else {
        previewTable.classList.add('mode-col');
    }
}

function bulkClearSelectionMode() {
    bulkState.selectionMode = null;
    const previewTable = document.getElementById('bulkPreviewTable');
    const allBtns = document.getElementById('bulkSelectionToolbar').querySelectorAll('.sel-btn');

    allBtns.forEach(btn => btn.classList.remove('active'));
    previewTable.classList.remove('mode-row', 'mode-col', 'mode-hide-col', 'mode-hide-row');
}

function bulkHandleRowClick(rowIndex) {
    if (!bulkState.selectionMode) return;

    // Handle hide row mode
    if (bulkState.selectionMode === 'hideRow') {
        bulkHandleHideRowClick(rowIndex);
        return;
    }

    if (bulkState.selectionMode !== 'headerRow' && bulkState.selectionMode !== 'lastRow') return;

    const currentMode = bulkState.selectionMode; // Save before clearing
    const input = currentMode === 'headerRow'
        ? document.getElementById('bulkHeaderRowInput')
        : document.getElementById('bulkLastRowInput');

    // Set the value (1-based for display)
    input.value = rowIndex + 1;

    // Flash the input to show it changed
    input.classList.add('selection-flash');
    setTimeout(() => input.classList.remove('selection-flash'), 500);

    // Update the dropdown options if header row changed
    if (currentMode === 'headerRow') {
        bulkUpdateColumnSelectionDropdown(rowIndex);
    }

    // Reset userHasResized when header/last row changes
    bulkState.userHasResized = false;

    // Clear mode and re-render
    bulkClearSelectionMode();
    bulkOnRowInputChange();

    console.log(`[BulkSearch] Set ${currentMode} to row ${rowIndex + 1}`);
}

function bulkHandleHideRowClick(rowIndex) {
    const headerRowInput = document.getElementById('bulkHeaderRowInput');
    const lastRowInput = document.getElementById('bulkLastRowInput');
    const headerRowIdx = parseInt(headerRowInput.value) - 1 || 0;
    const lastRowIdx = lastRowInput.value ? parseInt(lastRowInput.value) - 1 : null;

    // Can't hide header or last row
    if (rowIndex === headerRowIdx) {
        bulkShowHideWarning('Cannot hide the header row');
        return;
    }
    if (lastRowIdx !== null && rowIndex === lastRowIdx) {
        bulkShowHideWarning('Cannot hide the last row');
        return;
    }
    // Can only hide rows between header and last
    if (rowIndex < headerRowIdx || (lastRowIdx !== null && rowIndex > lastRowIdx)) {
        bulkShowHideWarning('Can only hide rows between header and last row');
        return;
    }

    // Toggle hidden state
    if (bulkState.hiddenRows.has(rowIndex)) {
        bulkState.hiddenRows.delete(rowIndex);
        console.log(`[BulkSearch] Unhid row ${rowIndex + 1}`);
    } else {
        bulkState.hiddenRows.add(rowIndex);
        console.log(`[BulkSearch] Hid row ${rowIndex + 1}`);
    }

    // Re-render (don't clear mode - allow multiple selections)
    bulkRenderSpreadsheetPreview();
}

function bulkHandleColumnClick(colIndex) {
    if (!bulkState.selectionMode) return;

    // Handle hide column mode
    if (bulkState.selectionMode === 'hideCol') {
        bulkHandleHideColumnClick(colIndex);
        return;
    }

    if (
        bulkState.selectionMode !== 'mpnCol' &&
        bulkState.selectionMode !== 'qtyCol' &&
        bulkState.selectionMode !== 'priceCol' &&
        bulkState.selectionMode !== 'vpnCol' &&
        bulkState.selectionMode !== 'msrpCol'
    ) return;

    const currentMode = bulkState.selectionMode; // Save before clearing
    const MODE_TO_SELECT = {
        mpnCol: 'bulkColumnSelect',
        qtyCol: 'bulkQtyColumnSelect',
        vpnCol: 'bulkVpnColumnSelect',
        msrpCol: 'bulkMsrpColumnSelect',
        priceCol: 'bulkResellerPriceColumnSelect'
    };
    const selectId = MODE_TO_SELECT[currentMode];
    const select = document.getElementById(selectId);

    // Toggle: if clicking the already-mapped column, unset it
    if (select.value === String(colIndex)) {
        select.value = '';
        select.classList.add('selection-flash');
        setTimeout(() => select.classList.remove('selection-flash'), 500);
        bulkClearSelectionMode();
        bulkOnMappingChange();
        console.log(`[BulkSearch] Unset ${currentMode} (was column ${colIndex})`);
        return;
    }

    // Guard: VPN column cannot be the same as MPN column
    if (currentMode === 'vpnCol') {
        const mpnCol = document.getElementById('bulkColumnSelect').value;
        if (mpnCol !== '' && String(colIndex) === String(mpnCol)) {
            bulkShowHideWarning('VPN column cannot be the same as MPN column');
            bulkClearSelectionMode();
            return;
        }
    }

    // Guard: MPN column cannot be the same as VPN column
    if (currentMode === 'mpnCol') {
        const vpnCol = document.getElementById('bulkVpnColumnSelect').value;
        if (vpnCol !== '' && String(colIndex) === String(vpnCol)) {
            bulkShowHideWarning('MPN column cannot be the same as VPN column');
            bulkClearSelectionMode();
            return;
        }
    }

    // Set the value
    select.value = colIndex;

    // Flash the select to show it changed
    select.classList.add('selection-flash');
    setTimeout(() => select.classList.remove('selection-flash'), 500);

    // Clear mode and re-render
    bulkClearSelectionMode();
    bulkOnMappingChange();

    console.log(`[BulkSearch] Set ${currentMode} to column ${colIndex}`);
}

function bulkHandleHideColumnClick(colIndex) {
    // Check if this is a mapped column
    const guards = [
        ['bulkColumnSelect', 'MPN'],
        ['bulkQtyColumnSelect', 'QTY'],
        ['bulkResellerPriceColumnSelect', 'Price'],
        ['bulkVpnColumnSelect', 'VPN'],
        ['bulkMsrpColumnSelect', 'MSRP']
    ];
    for (const [id, label] of guards) {
        const val = document.getElementById(id).value;
        if (val !== '' && parseInt(val) === colIndex) {
            bulkShowHideWarning('Cannot hide ' + label + ' column');
            return;
        }
    }

    // Toggle hidden state
    if (bulkState.hiddenColumns.has(colIndex)) {
        bulkState.hiddenColumns.delete(colIndex);
        console.log(`[BulkSearch] Unhid column ${colIndex}`);
    } else {
        bulkState.hiddenColumns.add(colIndex);
        console.log(`[BulkSearch] Hid column ${colIndex}`);
    }

    // Re-render (don't clear mode - allow multiple selections)
    bulkRenderSpreadsheetPreview();
}

function bulkUnhideColumn(colIndex) {
    bulkState.hiddenColumns.delete(colIndex);
    bulkRenderSpreadsheetPreview();
    console.log(`[BulkSearch] Unhid column ${colIndex}`);
}

function bulkUnhideRow(rowIndex) {
    bulkState.hiddenRows.delete(rowIndex);
    bulkCloseHiddenRowsDropdown();
    bulkRenderSpreadsheetPreview();
    console.log(`[BulkSearch] Unhid row ${rowIndex + 1}`);
}

function bulkUnhideAllRows() {
    bulkState.hiddenRows.clear();
    bulkCloseHiddenRowsDropdown();
    bulkRenderSpreadsheetPreview();
    console.log('[BulkSearch] Unhid all rows');
}

function bulkToggleHiddenRowsDropdown(event, hiddenRowIndices) {
    event.stopPropagation();

    // Close existing dropdown if any
    if (bulkState.activeHiddenRowsDropdown) {
        bulkCloseHiddenRowsDropdown();
        return;
    }

    // Create dropdown
    const dropdown = document.createElement('div');
    dropdown.className = 'hidden-rows-dropdown';

    // Add individual row items
    hiddenRowIndices.forEach(rowIdx => {
        const item = document.createElement('div');
        item.className = 'hidden-row-item';
        item.innerHTML = `
            <span class="row-label">Row ${rowIdx + 1}</span>
            <button class="unhide-row-btn" onclick="event.stopPropagation(); bulkUnhideRow(${rowIdx})">Unhide</button>
        `;
        dropdown.appendChild(item);
    });

    // Add "Unhide All" button
    const unhideAllBtn = document.createElement('button');
    unhideAllBtn.className = 'unhide-all-btn';
    unhideAllBtn.textContent = `Unhide All (${hiddenRowIndices.length})`;
    unhideAllBtn.onclick = (e) => {
        e.stopPropagation();
        bulkUnhideAllRows();
    };
    dropdown.appendChild(unhideAllBtn);

    // Position dropdown relative to clicked cell
    const cell = event.currentTarget;
    const rect = cell.getBoundingClientRect();

    dropdown.style.position = 'fixed';
    dropdown.style.top = `${rect.bottom + 4}px`;
    dropdown.style.left = `${rect.left + rect.width / 2}px`;
    dropdown.style.transform = 'translateX(-50%)';

    document.body.appendChild(dropdown);
    bulkState.activeHiddenRowsDropdown = dropdown;

    // Close on outside click (delayed to avoid immediate close)
    setTimeout(() => {
        document.addEventListener('click', bulkHandleDropdownOutsideClick);
    }, 0);
}

function bulkCloseHiddenRowsDropdown() {
    if (bulkState.activeHiddenRowsDropdown) {
        bulkState.activeHiddenRowsDropdown.remove();
        bulkState.activeHiddenRowsDropdown = null;
    }
    document.removeEventListener('click', bulkHandleDropdownOutsideClick);
}

function bulkHandleDropdownOutsideClick(event) {
    if (bulkState.activeHiddenRowsDropdown && !bulkState.activeHiddenRowsDropdown.contains(event.target)) {
        bulkCloseHiddenRowsDropdown();
    }
}

// =====================================================
// BULK SEARCH — Phase 3c: Mapping Change Handlers
// =====================================================

function bulkOnRowInputChange() {
    // Reset userHasResized when header/last row changes (re-enable auto-fit)
    bulkState.userHasResized = false;

    if (bulkState.fileRows && bulkState.fileRows.length > 0) {
        bulkRenderSpreadsheetPreview();
    }
}

function bulkOnMappingChange() {
    if (bulkState.fileRows && bulkState.fileRows.length > 0) {
        bulkRenderSpreadsheetPreview();
    }
    bulkUpdateParsedPreview();
}

function bulkResetColumnMappings() {
    // Reset header/last row inputs
    document.getElementById('bulkHeaderRowInput').value = '1';
    document.getElementById('bulkLastRowInput').value = '';

    // Reset all column dropdowns
    bulkResetColumnDropdowns();

    // Clear any active selection mode
    bulkClearSelectionMode();

    // Clear hidden columns and rows
    bulkState.hiddenColumns.clear();
    bulkState.hiddenRows.clear();

    // Re-run column auto-detect if file is loaded
    if (bulkState.fileRows && bulkState.fileRows.length > 0) {
        bulkUpdateColumnSelectionDropdown(0);
    }

    // Re-render preview with fresh mappings
    bulkRenderSpreadsheetPreview();
    bulkUpdateParsedPreview();

    console.log('[BulkSearch] Reset all column mappings');
}

// =====================================================
// BULK SEARCH — Phase 3c: Apply Column Selection & Parsed Preview
// =====================================================

function bulkApplyColumnSelection() {
    const columnSelect = document.getElementById('bulkColumnSelect');
    const headerRowInput = document.getElementById('bulkHeaderRowInput');
    const lastRowInput = document.getElementById('bulkLastRowInput');
    const qtyColumnSelect = document.getElementById('bulkQtyColumnSelect');
    const resellerPriceColumnSelect = document.getElementById('bulkResellerPriceColumnSelect');
    const vpnColumnSelect = document.getElementById('bulkVpnColumnSelect');
    const msrpColumnSelect = document.getElementById('bulkMsrpColumnSelect');

    const selectedColumn = parseInt(columnSelect.value);
    const headerRow = parseInt(headerRowInput.value) - 1 || 0;
    const lastRow = lastRowInput.value ? parseInt(lastRowInput.value) : null;
    const qtyColumn = qtyColumnSelect.value !== '' ? parseInt(qtyColumnSelect.value) : null;
    const resellerPriceColumn = resellerPriceColumnSelect.value !== '' ? parseInt(resellerPriceColumnSelect.value) : null;
    const vpnColumn = vpnColumnSelect.value !== '' ? parseInt(vpnColumnSelect.value) : null;
    const msrpColumn = msrpColumnSelect.value !== '' ? parseInt(msrpColumnSelect.value) : null;

    if (isNaN(selectedColumn) || !bulkState.fileRows) {
        alert('Please select an MPN column');
        return;
    }

    // Determine end row (exclusive)
    const startRow = headerRow + 1;
    const endRow = lastRow
        ? Math.min(lastRow, bulkState.fileRows.length)
        : bulkState.fileRows.length;

    // Extract data from selected columns, starting after header row up to last row
    const dataRows = bulkState.fileRows.slice(startRow, endRow);

    // Build parsed data with MPN, qty, and reseller price
    const parsedData = [];
    const seenMpns = new Set();

    dataRows.forEach((row, rowIndex) => {
        // Skip hidden rows
        const absoluteRowIndex = startRow + rowIndex;
        if (bulkState.hiddenRows.has(absoluteRowIndex)) return;

        const mpnRaw = row[selectedColumn];
        if (!mpnRaw || !String(mpnRaw).trim()) return; // Skip empty rows

        const mpn = String(bulkConvertSpacesToHash(String(mpnRaw))).toUpperCase();
        if (seenMpns.has(mpn)) return; // Skip duplicates
        seenMpns.add(mpn);

        // Get QTY from column if selected
        let qty = 1;
        if (qtyColumn !== null && row[qtyColumn]) {
            const parsedQty = parseInt(row[qtyColumn]);
            if (!isNaN(parsedQty) && parsedQty >= 1 && parsedQty <= 9999) {
                qty = parsedQty;
            }
        }

        // Get Reseller Price from column if selected
        let resellerPrice = null;
        if (resellerPriceColumn !== null && row[resellerPriceColumn]) {
            const priceStr = String(row[resellerPriceColumn]).replace(/[$,]/g, '');
            const parsedPrice = parseFloat(priceStr);
            if (!isNaN(parsedPrice) && parsedPrice >= 0) {
                resellerPrice = parsedPrice;
            }
        }

        // Extract VPN from VPN column if set
        let vpn = null;
        if (vpnColumn !== null && row[vpnColumn] !== undefined && row[vpnColumn] !== null) {
            const rawVpn = String(row[vpnColumn]).trim();
            if (rawVpn) vpn = rawVpn;
        }

        // Extract MSRP from MSRP column if set
        let msrp = null;
        if (msrpColumn !== null && row[msrpColumn]) {
            const msrpStr = String(row[msrpColumn]).replace(/[$,]/g, '');
            const parsedMsrp = parseFloat(msrpStr);
            if (!isNaN(parsedMsrp) && parsedMsrp >= 0) {
                msrp = parsedMsrp;
            }
        }

        parsedData.push({ mpn, vpn, qty, resellerPrice, msrp });
    });

    if (parsedData.length === 0) {
        alert('No MPNs found in selected column');
        return;
    }

    // Store parsed data with metadata for product generation
    bulkState.parsedFileData = parsedData;

    // Update parsedSkus for display (just the MPNs) — merge with paste SKUs, deduplicated
    const newMpns = parsedData.map(d => d.mpn);
    bulkState.parsedSkus = [...new Set([...bulkState.parsedSkus, ...newMpns])];
    bulkUpdateParsedPreview();
    updateFooterStats();

    // Show parsed row
    const parsedRow = document.getElementById('bulkParsedRow');
    if (parsedRow) parsedRow.style.display = '';
    scrollToPanel('bulkParsedRow');

    // Count hidden rows in range for logging
    const hiddenInRange = [...bulkState.hiddenRows].filter(r => r >= startRow && r < endRow).length;
    console.log(
        `[BulkSearch] Parsed ${parsedData.length} MPNs from rows ${startRow + 1} to ${endRow}` +
        (hiddenInRange > 0 ? ` (${hiddenInRange} hidden rows excluded)` : '') +
        (vpnColumn !== null ? ', with VPN column' : '') +
        (msrpColumn !== null ? ', with MSRP column' : '') +
        (qtyColumn !== null ? ', with QTY column' : '') +
        (resellerPriceColumn !== null ? ', with Reseller Price column' : '')
    );

    // Show action bar when we have SKUs
    const actionBar = document.getElementById('bulkActionBar');
    if (actionBar && bulkState.parsedSkus.length > 0) actionBar.style.display = '';

    // Fire-and-forget: save column mappings if new keywords detected
    bulkSaveColumnMappingsIfNeeded();
}

function bulkSaveColumnMappingsIfNeeded() {
    var distNames = { ingram: 'Ingram Micro', tdsynnex: 'TD Synnex', adi: 'ADI Global' };
    var distributor = state.currentDistributor;
    if (!distributor) {
        console.log('[BulkSave] No distributor selected, skipping save');
        return;
    }
    var displayName = distNames[distributor] || distributor;

    // 1. Gather current selections — read header labels from the header row
    var headerRowInput = document.getElementById('bulkHeaderRowInput');
    var headerRow = parseInt(headerRowInput.value) - 1 || 0;
    if (!bulkState.fileRows || !bulkState.fileRows[headerRow]) {
        console.log('[BulkSave] No header row data available, skipping save');
        return;
    }
    var headerRowData = bulkState.fileRows[headerRow];

    // Map dropdown IDs to field names
    var dropdownMap = {
        mpn: 'bulkColumnSelect',
        qty: 'bulkQtyColumnSelect',
        price: 'bulkResellerPriceColumnSelect',
        vpn: 'bulkVpnColumnSelect',
        msrp: 'bulkMsrpColumnSelect'
    };

    // Collect user-selected header labels for each field
    var userSelections = {};
    var hasAnySelection = false;
    var fields = ['mpn', 'qty', 'price', 'vpn', 'msrp'];
    for (var i = 0; i < fields.length; i++) {
        var field = fields[i];
        var el = document.getElementById(dropdownMap[field]);
        if (!el || el.value === '' || el.value === 'none') continue;
        var colIdx = parseInt(el.value);
        if (isNaN(colIdx)) continue;
        var label = headerRowData[colIdx];
        if (!label || !String(label).trim()) continue;
        userSelections[field] = String(label).trim().toLowerCase();
        hasAnySelection = true;
    }

    if (!hasAnySelection) {
        console.log('[BulkSave] No column selections to save');
        return;
    }

    console.log('[BulkSave] User selections:', userSelections);

    // Map internal distributor ID to database column value
    var dbDistributorName = distributor === 'adi' ? 'adiglobal' : distributor;

    // 2. Fetch current Supabase row for this distributor
    var fetchUrl = SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?distributor=eq.' +
        encodeURIComponent(dbDistributorName) + '&select=distributor,mpn,qty,price,vpn,msrp';

    fetch(fetchUrl, {
        headers: {
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + SUPABASE_ANON_KEY
        }
    })
    .then(function(res) { return res.json(); })
    .then(function(rows) {
        var existingRow = (rows && rows.length > 0) ? rows[0] : null;
        if (!existingRow) {
            console.log('[BulkSave] No existing row for distributor:', distributor);
            return;
        }

        // 3. Compare — check if ALL mapped labels already exist
        var newKeywords = {}; // field -> new keyword to add
        var allExist = true;
        var selectedFields = Object.keys(userSelections);
        for (var i = 0; i < selectedFields.length; i++) {
            var field = selectedFields[i];
            var userLabel = userSelections[field];
            var existingStr = existingRow[field] || '';
            var existingKeywords = existingStr.split(',').map(function(k) { return k.trim().toLowerCase(); }).filter(Boolean);
            if (existingKeywords.indexOf(userLabel) === -1) {
                allExist = false;
                newKeywords[field] = userLabel;
            }
        }

        if (allExist) {
            console.log('[BulkSave] All mappings already saved, no update needed');
            return;
        }

        console.log('[BulkSave] New keywords to save:', newKeywords);

        // 4. Prompt user
        if (!confirm('Save mappings for future ' + displayName + ' quotes?')) {
            console.log('[BulkSave] User declined to save mappings');
            return;
        }

        // 5. Build PATCH body — only fields that changed
        var patchBody = { updated_at: new Date().toISOString() };
        var changedFields = Object.keys(newKeywords);
        for (var i = 0; i < changedFields.length; i++) {
            var field = changedFields[i];
            var existingStr = existingRow[field] || '';
            var existingKeywords = existingStr.split(',').map(function(k) { return k.trim(); }).filter(Boolean);
            existingKeywords.push(newKeywords[field]);
            patchBody[field] = existingKeywords.join(', ');
        }

        console.log('[BulkSave] Saving mappings:', patchBody);

        var patchUrl = SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?distributor=eq.' +
            encodeURIComponent(dbDistributorName);

        return fetch(patchUrl, {
            method: 'PATCH',
            headers: {
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': 'Bearer ' + SUPABASE_ANON_KEY,
                'Content-Type': 'application/json',
                'Prefer': 'return=minimal'
            },
            body: JSON.stringify(patchBody)
        });
    })
    .then(function(res) {
        if (res && !res.ok) {
            console.error('[BulkSave] Supabase PATCH failed with status:', res.status);
            return;
        }
        if (res) {
            console.log('[BulkSave] Mappings saved successfully');
            showStatus('Mappings successfully saved. Auto Map will now use saved settings for future ' + displayName + ' quotes.', 'success');
        }
    })
    .catch(function(err) {
        console.error('[BulkSave] Error saving mappings:', err);
    });
}

function bulkUpdateParsedPreview() {
    const editableEl = document.getElementById('bulkParsedSkusEditable');
    const countEl = document.getElementById('bulkParsedCount');

    if (!editableEl || !countEl) return;

    countEl.textContent = `${bulkState.parsedSkus.length} SKUs`;

    // Display as comma-separated values in editable textarea
    if (bulkState.parsedSkus.length === 0) {
        editableEl.value = '';
        editableEl.placeholder = 'No MPNs parsed yet - values will appear here comma-separated';
    } else {
        editableEl.value = bulkState.parsedSkus.join(', ');
    }

    // Show parsed row FIRST so element is visible for scrollHeight measurement
    if (bulkState.parsedSkus.length > 0) {
        const parsedRow = document.getElementById('bulkParsedRow');
        if (parsedRow) parsedRow.style.display = '';
    }

    const actionBar = document.getElementById('bulkActionBar');
    if (actionBar) actionBar.style.display = bulkState.parsedSkus.length > 0 ? '' : 'none';

    // Auto-expand textarea AFTER parsedRow is visible — use rAF to ensure layout is complete
    requestAnimationFrame(function() {
        var el = document.getElementById('bulkParsedSkusEditable');
        if (!el) return;
        el.style.height = 'auto';
        el.style.height = Math.max(48, el.scrollHeight + 4) + 'px';
    });
}

function bulkUpdateParsedFromEdit() {
    const editableEl = document.getElementById('bulkParsedSkusEditable');
    if (!editableEl) return;

    const text = editableEl.value.trim();

    if (!text) {
        bulkState.parsedSkus = [];
        bulkState.parsedFileData = null; // Clear file data when manually editing
    } else {
        // Parse comma-separated values, dedupe and clean
        const splitPattern = /[,\s\t\n]+/;
        bulkState.parsedSkus = [
            ...new Set(
                text
                    .split(splitPattern)
                    .map(s => s.trim().toUpperCase())
                    .filter(s => s.length > 0)
            )
        ];
        // Manual edits break the link to file data (qty/price will default)
        // Only clear if user actually changed the content
        if (bulkState.parsedFileData) {
            const fileDataMpns = new Set(bulkState.parsedFileData.map(d => d.mpn));
            // Check if sets are different
            if (
                bulkState.parsedSkus.length !== bulkState.parsedFileData.length ||
                !bulkState.parsedSkus.every(mpn => fileDataMpns.has(mpn))
            ) {
                bulkState.parsedFileData = null;
                console.log('[BulkSearch] Manual edit detected, file data cleared - qty/price will default');
            }
        }
    }

    // Update count only (don't rewrite the textarea while editing)
    const countEl = document.getElementById('bulkParsedCount');
    if (countEl) countEl.textContent = `${bulkState.parsedSkus.length} SKUs`;
}

// =====================================================
// BULK SEARCH — Phase 4: RPC Search & Product Loading
// =====================================================

function bulkGetBatchSize() {
    const input = document.getElementById('bulkBatchSizeInput');
    return input ? Math.min(Math.max(parseInt(input.value) || 50, 1), 500) : 50;
}

async function bulkFetchRpcBatch(fnName, bodyPayload) {
    const resp = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${fnName}`, {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
        },
        body: JSON.stringify(bodyPayload)
    });
    if (!resp.ok) {
        const errText = await resp.text();
        throw new Error(`RPC ${fnName} failed (${resp.status}): ${errText}`);
    }
    const data = await resp.json();
    return Array.isArray(data) ? data : [];
}

function bulkFetchMpnBatch(mpns) {
    const rpcMap = {
        ingram: 'bulk_mpn_lookup_ingram',
        tdsynnex: 'bulk_mpn_lookup_tdsynnex',
        sonypro: 'bulk_mpn_lookup_sonypro',
        sonyconsumer: 'bulk_mpn_lookup_sonyconsumer',
        adi: 'bulk_mpn_lookup_adi',
    };
    // Teledynamics has no manufacturer part number column: its SKUs are the
    // model number with a brand prefix (YEA-BT50 = Yealink BT50, MAXX- =
    // MAXHUB). So look up each term as typed and with each prefix, through
    // the punctuation-insensitive part_lookup_exact RPC (also used by
    // Engineering Quotes). A new brand prefix only needs adding here.
    if (state.currentDistributor === 'teledynamics') {
        const terms = [];
        mpns.forEach(m => TELEDYNAMICS_SKU_PREFIXES.forEach(prefix => terms.push(prefix + m)));
        return bulkFetchRpcBatch('part_lookup_exact', { p_distributor: 'teledynamics', p_terms: terms, p_limit: 5000 });
    }
    // Vendor Direct, Almo and D&H have no bulk_mpn_lookup_* RPC; use the
    // punctuation-insensitive part_lookup_exact RPC that Engineering Quotes
    // already uses. It matches each table's part number columns:
    // Vendor Direct manufacturer_part_number / secondary_code, Almo almo_sku
    // (its mpn column is empty), D&H mpn / dandh_item_number.
    if (BULK_PART_LOOKUP_DISTRIBUTORS.includes(state.currentDistributor)) {
        return bulkFetchRpcBatch('part_lookup_exact', { p_distributor: state.currentDistributor, p_terms: mpns, p_limit: 5000 });
    }
    const fnName = rpcMap[state.currentDistributor];
    if (!fnName) {
        const distName = DISTRIBUTORS[state.currentDistributor]?.name || state.currentDistributor;
        throw new Error(`Bulk lookup is not available for ${distName} yet. Choose another distributor.`);
    }
    return bulkFetchRpcBatch(fnName, { mpns });
}

// Distributors bulk-searched through part_lookup_exact (see bulkFetchMpnBatch)
const BULK_PART_LOOKUP_DISTRIBUTORS = ['vendordirect', 'almo', 'dandh'];

// '' = the term as typed (a full Teledynamics SKU like YEA-BT50)
const TELEDYNAMICS_SKU_PREFIXES = ['', 'YEA-', 'MAXX-'];

// Model number from a Teledynamics SKU: YEA-BT50 -> BT50
function teledynamicsModelFromSku(sku) {
    const s = String(sku || '');
    const prefix = TELEDYNAMICS_SKU_PREFIXES.find(pre => pre && s.toUpperCase().startsWith(pre));
    return prefix ? s.slice(prefix.length) : s;
}

function bulkFetchVpnBatch(vpns) {
    return bulkFetchRpcBatch('bulk_ingram_vpn_lookup', { vpns });
}

function bulkMapRpcRowToProduct(row, distributor) {
    switch (distributor) {
        case 'ingram':
            return {
                mpn: row.vendor_part_number || '',
                vpn: row.ingram_part_number || '',
                manufacturer: row.manufacturer || row.vendor_name || '',
                description: row.description_line_1 || '',
                msrp: parseFloat(row.retail_price) || 0,
                resellerPrice: parseFloat(row.customer_price) || 0,
                category: row.category || '',
                _source: 'ingram',
            };
        case 'tdsynnex':
        case 'sonypro':
        case 'sonyconsumer':
            return {
                mpn: row.manufacturer_part_number || '',
                vpn: row.synnex_sku || row.td_synnex_sku || '',
                manufacturer: row.manufacturer_name || '',
                description: row.part_description || row.long_description_1 || '',
                msrp: parseFloat(row.msrp) || 0,
                resellerPrice: parseFloat(row.contract_price) || 0,
                category: row.category_description || '',
                _source: distributor,
            };
        case 'adi':
            return {
                mpn: row.product_code_mpn || row.vendor_part_code || '',
                vpn: row.item || '',
                manufacturer: row.manufacturer || '',
                description: row.item_desc || '',
                msrp: parseFloat(row.msrp) || 0,
                resellerPrice: parseFloat(row.current_price) || 0,
                category: row.category_1 || '',
                _source: 'adi',
            };
        case 'almo':
            // Almo's mpn column is empty: the Almo SKU is the part number
            return {
                mpn: row.mpn || row.almo_sku || '',
                vpn: row.almo_sku || '',
                manufacturer: row.manufacturer || '',
                description: row.product_name || row.description || '',
                msrp: parseFloat(row.unit_price) || 0,
                resellerPrice: parseFloat(row.unit_cost) || 0,
                category: row.category_1 || '',
                _source: 'almo',
            };
        case 'teledynamics':
            return {
                mpn: teledynamicsModelFromSku(row.teledynamics_pn),
                vpn: row.teledynamics_pn || '',
                teledynamicsPn: row.teledynamics_pn || '',
                manufacturer: row.manufacturer || '',
                description: row.product_name || row.description || '',
                msrp: parseFloat(row.unit_price) || 0,
                resellerPrice: parseFloat(row.unit_cost) || 0,
                category: row.category_1 || '',
                _source: 'teledynamics',
            };
        case 'dandh':
            return {
                mpn: row.mpn || row.dandh_item_number || '',
                vpn: row.dandh_item_number || '',
                manufacturer: row.manufacturer || '',
                description: row.product_name || row.description || '',
                msrp: parseFloat(row.unit_price) || 0,
                resellerPrice: parseFloat(row.unit_cost) || 0,
                category: row.category_1 || '',
                _source: 'dandh',
            };
        case 'vendordirect':
            // The MPN is the only part number Vendor Direct has
            return {
                mpn: row.manufacturer_part_number || '',
                vpn: row.manufacturer_part_number || '',
                manufacturer: row.manufacturer || '',
                description: row.part_description || vendorDirectProductName(row) || '',
                msrp: parseFloat(row.msrp) || 0,
                resellerPrice: parseFloat(row.dealer_price) || 0,
                category: row.category || '',
                _source: 'vendordirect',
            };
        default:
            return { mpn: '', manufacturer: '', description: '', msrp: 0, resellerPrice: 0, _source: 'ingram' };
    }
}

// Key for matching database rows back to the uploaded list. The bulk lookups
// fall back to a punctuation-insensitive match ("SMTL" finds "SM-T-L"), so
// compare letters and digits only, ignoring case.
function bulkMatchKey(value) {
    return String(value || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

async function bulkLoadProducts() {
    if (bulkState.isLoading) return;
    if (bulkState.parsedSkus.length === 0) {
        alert('No MPNs to search. Please upload a file or paste MPNs first.');
        return;
    }

    bulkState.isLoading = true;

    // Deduplicate MPNs
    const uniqueMpns = [...new Set(bulkState.parsedSkus.map(m => m.trim().toUpperCase()))].filter(Boolean);

    // Determine if VPN lookup is available (ingram + file data + VPN values present)
    const useVpnLookup = (
        state.currentDistributor === 'ingram' &&
        bulkState.parsedFileData &&
        bulkState.parsedFileData.length > 0 &&
        bulkState.parsedFileData.some(d => d.vpn)
    );

    // Disable Load button
    const loadBtn = document.getElementById('bulkLoadProductsBtn');
    const originalBtnHTML = loadBtn ? loadBtn.innerHTML : '';
    if (loadBtn) {
        loadBtn.disabled = true;
        loadBtn.innerHTML = 'Loading\u2026';
    }

    // Show progress bar
    const progressEl = document.getElementById('bulkProgress');
    const progressFill = document.getElementById('bulkProgressFill');
    const progressText = document.getElementById('bulkProgressText');
    if (progressEl) progressEl.classList.add('visible');
    if (progressFill) progressFill.style.width = '0%';
    if (progressText) progressText.textContent = 'Starting...';

    // Clear previous results
    bulkState.products = [];
    bulkState.unmatchedMpns = [];
    bulkState.rawRpcRows.clear();
    bulkClearUnmatchedDisplay();

    try {
        const batchSize = bulkGetBatchSize();
        const allRows = [];
        const totalBatches = Math.ceil(uniqueMpns.length / batchSize);

        // Chunk MPNs per batch size (sequential to avoid overwhelming the API)
        for (let i = 0; i < uniqueMpns.length; i += batchSize) {
            const batchNum = Math.floor(i / batchSize) + 1;
            const chunk = uniqueMpns.slice(i, i + batchSize);

            // Update progress
            const pct = Math.round((batchNum / totalBatches) * 100);
            if (progressFill) progressFill.style.width = `${pct}%`;
            if (progressText) progressText.textContent = `Batch ${batchNum}/${totalBatches}`;

            let rows;

            if (useVpnLookup) {
                // Guard: VPN and MPN columns must not be the same
                const vpnColIdx = document.getElementById('bulkVpnColumnSelect')?.value;
                const mpnColIdx = document.getElementById('bulkColumnSelect')?.value;
                if (vpnColIdx && mpnColIdx && vpnColIdx === mpnColIdx) {
                    throw new Error('VPN and MPN columns are set to the same column. Please re-select your columns.');
                }

                // Build VPN array parallel to this MPN chunk
                const mpnToVpn = new Map(
                    bulkState.parsedFileData
                        .filter(d => d.vpn)
                        .map(d => [d.mpn.trim().toUpperCase(), d.vpn])
                );
                const vpnChunk = chunk
                    .map(mpn => mpnToVpn.get(mpn))
                    .filter(Boolean);

                if (vpnChunk.length > 0) {
                    rows = await bulkFetchVpnBatch(vpnChunk);
                    if (rows.length === 0) {
                        throw new Error(
                            'VPN lookup returned no results. Please verify:\n' +
                            '1. The VPN column is set to the Ingram Part Number column (not MPN)\n' +
                            '2. The uploaded file is an Ingram Micro distributor quote\n' +
                            '3. The products exist in the Ingram catalog\n\n' +
                            'First 3 VPN values sent: ' + vpnChunk.slice(0, 3).join(', ')
                        );
                    }
                } else {
                    rows = await bulkFetchMpnBatch(chunk);
                }
            } else {
                rows = await bulkFetchMpnBatch(chunk);
            }

            allRows.push(...rows);

            // Store raw RPC rows for product details lookup
            rows.forEach(row => {
                let mpnKey = '';
                if (state.currentDistributor === 'ingram') {
                    mpnKey = (row.vendor_part_number || '').toUpperCase();
                } else if (state.currentDistributor === 'teledynamics') {
                    // Keyed by both the SKU and its model number, since
                    // either may end up as the row's MPN (see below)
                    const sku = (row.teledynamics_pn || '').toUpperCase();
                    if (sku) bulkState.rawRpcRows.set(teledynamicsModelFromSku(sku), row);
                    mpnKey = sku;
                } else if (state.currentDistributor === 'adi') {
                    mpnKey = (row.product_code_mpn || '').toUpperCase();
                } else if (state.currentDistributor === 'almo') {
                    mpnKey = (row.mpn || row.almo_sku || '').toUpperCase();
                } else if (state.currentDistributor === 'dandh') {
                    // Keyed by both, since either may end up as the row's MPN (see below)
                    const item = (row.dandh_item_number || '').toUpperCase();
                    if (item) bulkState.rawRpcRows.set(item, row);
                    mpnKey = (row.mpn || item).toUpperCase();
                } else {
                    mpnKey = (row.manufacturer_part_number || '').toUpperCase();
                }
                if (mpnKey) bulkState.rawRpcRows.set(mpnKey, row);
            });
        }

        // Map RPC rows to product format
        if (BULK_PART_LOOKUP_DISTRIBUTORS.includes(state.currentDistributor)) {
            // part_lookup_exact can return the same row for two uploaded
            // spellings: keep one per row id
            const seenId = new Set();
            const dedupedVd = allRows.filter(r => {
                if (r.id == null) return true;
                if (seenId.has(r.id)) return false;
                seenId.add(r.id);
                return true;
            });
            allRows.length = 0;
            allRows.push(...dedupedVd);
        }
        if (state.currentDistributor === 'teledynamics') {
            // A SKU can come back for more than one uploaded spelling
            // ("BT50" and "YEA-BT50"): keep one row per SKU
            const seenSku = new Set();
            const deduped = allRows.filter(r => {
                const k = String(r.teledynamics_pn || '').toUpperCase();
                if (!k || seenSku.has(k)) return false;
                seenSku.add(k);
                return true;
            });
            allRows.length = 0;
            allRows.push(...deduped);
        }
        bulkState.products = allRows.map(row => bulkMapRpcRowToProduct(row, state.currentDistributor));

        // Teledynamics: the MPN shown is the model number (BT50), unless the
        // list had the full SKU (YEA-BT50) - then use that, so the row lines
        // up with the uploaded list (ordering, unmatched list, file prices).
        // D&H the same way: a quote may list the D&H item number, not the MPN.
        if (state.currentDistributor === 'teledynamics' || state.currentDistributor === 'dandh') {
            const uploadedKeys = new Set(uniqueMpns.map(bulkMatchKey));
            bulkState.products.forEach(p => {
                if (!uploadedKeys.has(bulkMatchKey(p.mpn)) && uploadedKeys.has(bulkMatchKey(p.vpn))) {
                    p.mpn = p.vpn;
                }
            });
        }

        // Lazy verification — fire-and-forget, non-blocking
        if (state.currentDistributor === 'ingram') {
            verifyIngramManufacturers(bulkState.products);
        }

        // Merge in qty, resellerPrice, and msrp from file data if available
        if (bulkState.parsedFileData && bulkState.parsedFileData.length > 0) {
            const fileDataMap = new Map(bulkState.parsedFileData.map(d => [bulkMatchKey(d.mpn), d]));
            bulkState.products.forEach(p => {
                const fd = fileDataMap.get(bulkMatchKey(p.mpn));
                if (fd) {
                    if (fd.qty) p.qty = fd.qty;
                    if (fd.resellerPrice) {
                        p.resellerPrice = fd.resellerPrice;
                        p._fileResellerPrice = true;   // live Teledynamics prices leave it alone
                    }
                    if (fd.msrp !== null && fd.msrp !== undefined) {
                        p._dbMsrp = p.msrp;      // Save database MSRP
                        p._fileMsrp = fd.msrp;    // Save spreadsheet MSRP
                        p.msrp = fd.msrp;         // Overlay (will be corrected by comparison UI if needed)
                    }
                    if (fd.vpn) p._fileVpn = fd.vpn;
                }
            });
        }

        // Teledynamics: replace the nightly prices with today's live ones
        // (before the MSRP comparison, so "current" means live)
        if (state.currentDistributor === 'teledynamics' && bulkState.products.length > 0) {
            if (progressText) progressText.textContent = 'Getting live Teledynamics prices...';
            const tdLive = await applyTeledynamicsLivePrices(bulkState.products);
            console.log(`[BulkSearch] Teledynamics live prices: ${tdLive.updated} updated, ${tdLive.missing} not returned${tdLive.failed ? ' (proxy unavailable - nightly prices kept)' : ''}`);
        }

        // Phase 7b: Detect MSRP mismatches
        bulkState.msrpMismatches = [];
        bulkState.msrpChoices = new Map();
        bulkState.products.forEach(p => {
            if (p._dbMsrp != null && p._dbMsrp !== 0 && p._fileMsrp != null && p._fileMsrp !== 0 && p._dbMsrp !== p._fileMsrp) {
                bulkState.msrpMismatches.push({
                    mpn: p.mpn,
                    description: p.description,
                    fileMsrp: p._fileMsrp,
                    dbMsrp: p._dbMsrp,
                    difference: p._dbMsrp - p._fileMsrp
                });
                // Smart default: pre-select the LOWER price (higher margin)
                bulkState.msrpChoices.set(p.mpn.toUpperCase(), p._dbMsrp <= p._fileMsrp ? 'current' : 'quote');
            }
        });

        // Restore original spreadsheet order (RPC results may arrive in any order)
        if (bulkState.parsedFileData && bulkState.parsedFileData.length > 0) {
            const orderMap = new Map();
            bulkState.parsedFileData.forEach((item, index) => {
                orderMap.set(bulkMatchKey(item.mpn), index);
            });
            bulkState.products.sort((a, b) => {
                const orderA = orderMap.get(bulkMatchKey(a.mpn));
                const orderB = orderMap.get(bulkMatchKey(b.mpn));
                return (orderA !== undefined ? orderA : 999999) - (orderB !== undefined ? orderB : 999999);
            });
        }

        // Identify unmatched MPNs
        const matchedMpns = new Set(bulkState.products.map(p => bulkMatchKey(p.mpn)));
        bulkState.unmatchedMpns = uniqueMpns.filter(m => !matchedMpns.has(bulkMatchKey(m)));

        // Show unmatched MPNs if any
        if (bulkState.unmatchedMpns.length > 0) {
            bulkShowUnmatchedDisplay(bulkState.unmatchedMpns);
        }

        console.log(`[BulkSearch] Loaded ${bulkState.products.length} products, ${bulkState.unmatchedMpns.length} unmatched`);
        updateFooterStats();

        // Reset pagination for new search results
        bulkState.resultsPage = 1;

        // Phase 5/7b: Render results (pause for MSRP comparison if mismatches exist)
        if (bulkState.msrpMismatches.length > 0) {
            // Default results toggle to MSRP when mismatches exist and any default chose 'current' (DB price)
            const hasCurrentDefaults = Array.from(bulkState.msrpChoices.values()).some(v => v === 'current');
            bulkState.resultsPricingMode = hasCurrentDefaults ? 'msrp' : 'reseller';
            bulkShowMsrpComparisonPanel();
        } else {
            bulkState.resultsPricingMode = 'reseller';
            bulkDisplayResults();
            scrollToPanel('bulkResultsPanel');
        }

    } catch (err) {
        console.error('[BulkSearch] RPC error:', err);
        // Show error using unmatched display slot
        bulkClearUnmatchedDisplay();
        const container = document.getElementById('bulkParsedRow');
        if (container) {
            const div = document.createElement('div');
            div.className = 'bulk-unmatched';
            div.style.cssText = 'margin-top:6px;padding:6px 8px;background:rgba(239,68,68,0.12);border:1px solid rgba(239,68,68,0.5);border-radius:4px;font-size:var(--font-size-xs);color:var(--color-error)';
            div.innerHTML = `<strong>Error loading products:</strong> ${err.message || 'Unknown error contacting Supabase'}`;
            container.appendChild(div);
        }
    } finally {
        // Hide progress bar
        if (progressEl) progressEl.classList.remove('visible');

        // Restore button
        if (loadBtn) {
            loadBtn.disabled = false;
            loadBtn.innerHTML = originalBtnHTML;
        }

        bulkState.isLoading = false;
    }
}

function bulkShowUnmatchedDisplay(list) {
    bulkClearUnmatchedDisplay();
    const container = document.getElementById('bulkParsedRow');
    if (!container) return;

    const div = document.createElement('div');
    div.className = 'bulk-unmatched';
    div.style.cssText = [
        'margin-top: 6px',
        'padding: 6px 8px',
        'background: rgba(239,68,68,0.08)',
        'border: 1px solid rgba(239,68,68,0.3)',
        'border-radius: 4px',
        'font-size: var(--font-size-xs)',
        'color: var(--color-error)',
        'line-height: 1.5',
    ].join('; ');

    div.innerHTML = `<strong>${list.length} MPN${list.length > 1 ? 's' : ''} not found:</strong> ${list.join(', ')}`;
    container.appendChild(div);
}

function bulkClearUnmatchedDisplay() {
    const els = document.querySelectorAll('.bulk-unmatched');
    els.forEach(el => el.remove());
}

function bulkClearSearch() {
    // Reset bulkState to initial values
    bulkState.products = [];
    bulkState.unmatchedMpns = [];
    bulkState.isLoading = false;
    bulkState.parsedSkus = [];
    bulkState.fileRows = [];
    bulkState.workbook = null;
    bulkState.parsedFileData = null;
    bulkState.fileName = null;
    bulkState.selectionMode = null;
    bulkState.hiddenColumns = new Set();
    bulkState.hiddenRows = new Set();
    bulkState.previewZoom = 55;
    bulkState.userManuallyZoomed = false;
    bulkState.userHasResized = false;
    bulkState.activeHiddenRowsDropdown = null;
    bulkState.selectedProductIndices.clear();
    bulkState.collapsedGroups.clear();
    bulkState.rawRpcRows.clear();
    bulkState.msrpMismatches = [];
    bulkState.msrpChoices = new Map();
    bulkState.resultsPricingMode = 'reseller';
    bulkState.resultsPage = 1;
    bulkState.detectedDistributor = null;
    bulkState.detectionSucceeded = false;
    state.currentDistributor = null;
    updateBulkDistributorBadges();
    document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
    var tabsContainer = document.querySelector('.distributor-tabs');
    if (tabsContainer) tabsContainer.classList.remove('pulse-attention');

    // Reset collapsible sections to expanded
    if (!bulkState.collapsedSections) bulkState.collapsedSections = new Set();
    bulkState.collapsedSections.forEach(function(sectionId) {
        var header = document.querySelector('.bulk-collapsible-header[data-section="' + sectionId + '"]');
        var content = document.getElementById(sectionId);
        if (header) header.classList.remove('bulk-section-collapsed');
        if (content) content.classList.remove('bulk-section-hidden');
    });
    bulkState.collapsedSections.clear();

    // Hide MSRP comparison panel and re-edit button
    bulkHideMsrpComparisonPanel();
    const reEditBtn = document.getElementById('bulkMsrpReEditBtn');
    if (reEditBtn) reEditBtn.style.display = 'none';

    // Hide results panel
    const resultsPanel = document.getElementById('bulkResultsPanel');
    if (resultsPanel) resultsPanel.style.display = 'none';

    // Clear paste area
    const pasteArea = document.getElementById('bulkPasteArea');
    if (pasteArea) pasteArea.value = '';

    // Reset file input
    const fileInput = document.getElementById('bulkFileInput');
    if (fileInput) fileInput.value = '';

    // Hide spreadsheet preview
    bulkHideSpreadsheetPreview();

    // Hide parsed row
    const parsedRow = document.getElementById('bulkParsedRow');
    if (parsedRow) parsedRow.style.display = 'none';

    // Hide action bar
    const actionBar = document.getElementById('bulkActionBar');
    if (actionBar) actionBar.style.display = 'none';

    // Hide progress bar
    const progressEl = document.getElementById('bulkProgress');
    if (progressEl) progressEl.classList.remove('visible');

    // Clear unmatched display
    bulkClearUnmatchedDisplay();

    // Reset drop zone
    const dropZone = document.getElementById('bulkDropZone');
    if (dropZone) dropZone.classList.remove('has-file');
    const dropClearBtn = document.getElementById('bulkDropZoneClearBtn');
    if (dropClearBtn) dropClearBtn.classList.remove('visible');
    const dropStatus = document.getElementById('bulkDropZoneStatus');
    if (dropStatus) {
        dropStatus.textContent = '';
        dropStatus.style.color = '';
    }

    // Reset sheet selector
    const sheetSelect = document.getElementById('bulkSheetSelect');
    if (sheetSelect) {
        sheetSelect.innerHTML = '';
        sheetSelect.classList.remove('visible');
    }
    const sheetLabel = document.getElementById('bulkSheetSelectLabel');
    if (sheetLabel) sheetLabel.classList.remove('visible');

    // Disable mappings panel
    const mappingsPanel = document.getElementById('bulkMappingsPanel');
    if (mappingsPanel) mappingsPanel.classList.add('disabled');

    // Reset column dropdowns and row inputs
    bulkResetColumnDropdowns();
    const headerRowInput = document.getElementById('bulkHeaderRowInput');
    if (headerRowInput) headerRowInput.value = '1';
    const lastRowInput = document.getElementById('bulkLastRowInput');
    if (lastRowInput) lastRowInput.value = '';

    // Update parsed preview (will show empty state)
    bulkUpdateParsedPreview();

    bulkUpdateLoadButtonState();
    updateFooterStats();

    console.log('[BulkSearch] Cleared all bulk search state');
}

// =====================================================
// BULK SEARCH — Phase 5: Results Rendering
// =====================================================

function bulkDisplayResults() {
    const tbody = document.getElementById('bulkProductsBody');
    const countEl = document.getElementById('bulkResultsCount');
    const badgesEl = document.getElementById('bulkMfrBadges');
    const emptyState = document.getElementById('bulkEmptyState');
    const resultsPanel = document.getElementById('bulkResultsPanel');

    // Sync results pricing toggle active state
    const resultsToggle = document.getElementById('bulkResultsPricingToggle');
    if (resultsToggle) {
        resultsToggle.querySelectorAll('.pricing-toggle-btn').forEach(btn => {
            btn.classList.toggle('active', btn.getAttribute('data-price') === bulkState.resultsPricingMode);
        });
    }

    // Show/hide re-edit MSRP button
    const reEditBtn = document.getElementById('bulkMsrpReEditBtn');
    if (reEditBtn) {
        reEditBtn.style.display = bulkState.msrpMismatches.length > 0 ? '' : 'none';
    }

    if (bulkState.products.length === 0) {
        tbody.innerHTML = '';
        countEl.textContent = '0 products';
        badgesEl.innerHTML = '';
        emptyState.style.display = 'flex';
        resultsPanel.style.display = 'none';
        if (reEditBtn) reEditBtn.style.display = 'none';
        const pagination = document.getElementById('bulkPagination');
        if (pagination) pagination.style.display = 'none';
        return;
    }

    emptyState.style.display = 'none';
    resultsPanel.style.display = '';
    const foundCount = bulkState.products.filter(p => !p.not_found).length;
    countEl.textContent = `${foundCount} product${foundCount !== 1 ? 's' : ''}`;

    // Group by manufacturer (exclude not-found products)
    const grouped = {};
    bulkState.products.forEach((p) => {
        if (p.not_found) return;
        const mfr = p.manufacturer || 'Unknown';
        if (!grouped[mfr]) grouped[mfr] = [];
        grouped[mfr].push(p);
    });

    // Render manufacturer badges (ordered by first appearance in spreadsheet)
    const mfrList = Object.keys(grouped);
    badgesEl.innerHTML = mfrList
        .map(mfr => `<span class="bulk-mfr-badge">${mfr}</span>`)
        .join('');

    // Pagination: compute page range
    const startIdx = (bulkState.resultsPage - 1) * bulkState.resultsPerPage;
    const endIdx = startIdx + bulkState.resultsPerPage;

    // Build a flat list of global indices for found products (preserving group order)
    let globalCounter = 0;

    // Render table with collapsible groups
    let html = '';
    mfrList.forEach(mfr => {
        const products = grouped[mfr];
        const isCollapsed = bulkState.collapsedGroups.has(mfr);

        // Determine which products in this group fall on the current page
        const pageProducts = [];
        products.forEach(p => {
            if (p.not_found) return;
            if (globalCounter >= startIdx && globalCounter < endIdx) {
                pageProducts.push(p);
            }
            globalCounter++;
        });

        // Only render this manufacturer group if it has products on this page
        if (pageProducts.length === 0) return;

        // Manufacturer group divider — show TOTAL count for the group, not just page slice
        html += `<tr><td class="bulk-mfr-group-divider ${isCollapsed ? 'bulk-collapsed' : ''}" data-mfr="${mfr}" onclick="bulkToggleGroup('${mfr.replace(/'/g, "\\'")}')">` +
            `<svg class="bulk-collapse-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 9l6 6 6-6"/></svg>` +
            `${mfr} <span class="bulk-mfr-group-count">${products.length} product${products.length !== 1 ? 's' : ''}</span>` +
            `</td></tr>`;

        // Product rows — only the page slice
        pageProducts.forEach(p => {
            const globalIdx = bulkState.products.indexOf(p);
            const isSelected = bulkState.selectedProductIndices.has(globalIdx);
            const hiddenClass = isCollapsed ? 'bulk-hidden' : '';
            const escapedMfr = mfr.replace(/"/g, '&quot;');

            const price = bulkState.resultsPricingMode === 'reseller' && p.resellerPrice != null ? p.resellerPrice : p.msrp;
            const msrpIndicator = p._msrpAdjusted
                ? (bulkState.resultsPricingMode === 'msrp'
                    ? `<span class="bulk-msrp-indicator bulk-msrp-${p._msrpDirection}">${p._msrpDirection === 'down' ? '▼' : '▲'}</span>`
                    : `<span class="bulk-msrp-dot bulk-msrp-${p._msrpDirection}">●</span>`)
                : '';
            html += `<tr class="bulk-product-row ${isSelected ? 'bulk-selected' : ''} ${hiddenClass}" data-index="${globalIdx}" data-mfr="${escapedMfr}">` +
                `<td class="bulk-col-checkbox"><input type="checkbox" ${isSelected ? 'checked' : ''} onchange="bulkToggleProductSelection(${globalIdx})"></td>` +
                `<td class="bulk-col-part">${(p.mpn || '')}</td>` +
                `<td class="bulk-col-desc" title="${(p.description || '').replace(/"/g, '&quot;')}">${p.description || ''}</td>` +
                `<td class="bulk-col-price">${bulkFormatPrice(price)}</td>` +
                `<td class="bulk-col-indicator">${msrpIndicator}</td>` +
                `<td class="bulk-col-action"><button class="bulk-info-btn" onclick="bulkShowProductInfo(${globalIdx})">i</button></td></tr>`;
        });
    });

    tbody.innerHTML = html;
    bulkUpdateResultsSelectionUI();
    bulkUpdatePagination();

    // Auto-expand results panel to fit content (up to 50 rows worth of height)
    // Remove any previously set max-height so panel expands naturally
    resultsPanel.style.maxHeight = 'none';
    resultsPanel.style.overflow = 'visible';

    if (!bulkState.msrpMismatches || bulkState.msrpMismatches.length === 0) {
        document.getElementById('bulkResultsPanel').scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
}

function bulkToggleGroup(mfr) {
    if (bulkState.collapsedGroups.has(mfr)) {
        bulkState.collapsedGroups.delete(mfr);
    } else {
        bulkState.collapsedGroups.add(mfr);
    }

    const divider = document.querySelector(`.bulk-mfr-group-divider[data-mfr="${mfr}"]`);
    const rows = document.querySelectorAll(`.bulk-product-row[data-mfr="${mfr}"]`);

    if (bulkState.collapsedGroups.has(mfr)) {
        if (divider) divider.classList.add('bulk-collapsed');
        rows.forEach(row => row.classList.add('bulk-hidden'));
    } else {
        if (divider) divider.classList.remove('bulk-collapsed');
        rows.forEach(row => row.classList.remove('bulk-hidden'));
    }
}

function bulkToggleProductSelection(index) {
    if (bulkState.selectedProductIndices.has(index)) {
        bulkState.selectedProductIndices.delete(index);
    } else {
        bulkState.selectedProductIndices.add(index);
    }

    const row = document.querySelector(`.bulk-product-row[data-index="${index}"]`);
    if (row) {
        row.classList.toggle('bulk-selected', bulkState.selectedProductIndices.has(index));
    }

    bulkUpdateResultsSelectionUI();
    updateFooterStats();
}

function bulkToggleSelectAll() {
    const checkbox = document.getElementById('bulkSelectAll');

    if (checkbox.checked) {
        bulkState.products.forEach((p, i) => {
            if (!p.not_found) bulkState.selectedProductIndices.add(i);
        });
    } else {
        bulkState.selectedProductIndices.clear();
    }

    bulkDisplayResults();
    updateFooterStats();
}

function bulkUpdateResultsSelectionUI() {
    const addBtn = document.getElementById('bulkAddToQueueBtn');
    const selectAllCheckbox = document.getElementById('bulkSelectAll');
    const selectableCount = bulkState.products.filter(p => !p.not_found).length;

    if (addBtn) addBtn.disabled = bulkState.selectedProductIndices.size === 0;
    if (selectAllCheckbox) {
        selectAllCheckbox.checked = bulkState.selectedProductIndices.size === selectableCount && selectableCount > 0;
        selectAllCheckbox.indeterminate = bulkState.selectedProductIndices.size > 0 && bulkState.selectedProductIndices.size < selectableCount;
    }
}

function bulkAddSelectedToQueue() {
    const selected = [...bulkState.selectedProductIndices].sort((a, b) => a - b).map(i => bulkState.products[i]).filter(Boolean);

    let added = 0;
    let skipped = 0;
    selected.forEach(p => {
        if (!bulkState.queuedProducts.find(q => q.mpn === p.mpn || q.vendorPartNumber === p.mpn)) {
            const mpnKey = (p.mpn || '').toUpperCase();
            const rawRow = bulkState.rawRpcRows.get(mpnKey);
            bulkState.queuedProducts.push({ ...p, vendorPartNumber: p.mpn, _rawRpcRow: rawRow || null, customerDiscount: 0 });
            added++;
        } else {
            skipped++;
        }
    });

    bulkState.selectedProductIndices.clear();
    bulkDisplayResults();
    updateQueueUI();
    updateFooterStats();
    document.querySelector('.queue-panel').scrollIntoView({ behavior: 'smooth', block: 'start' });

    if (skipped > 0 && added === 0) {
        bulkShowToast('bulkQueueToast', 'All items already in queue', 'bulkResultsPanel');
    } else if (skipped > 0) {
        bulkShowToast('bulkQueueToast', `Added ${added} item${added !== 1 ? 's' : ''}, ${skipped} duplicate${skipped !== 1 ? 's' : ''} skipped`, 'bulkResultsPanel');
    } else if (added > 0) {
        bulkShowToast('bulkQueueToast', `Added ${added} item${added !== 1 ? 's' : ''} to queue`, 'bulkResultsPanel');
    }

    console.log(`[BulkSearch] Added ${added} to queue, ${skipped} duplicates skipped`);
}

function bulkShowProductInfo(index) {
    const product = bulkState.products[index];
    if (!product || product.not_found) return;

    // Look up the raw RPC row using the product's MPN
    const mpnKey = (product.mpn || '').toUpperCase();
    const rawRow = bulkState.rawRpcRows.get(mpnKey);

    let mapped;
    switch (state.currentDistributor) {
        case 'tdsynnex':
        case 'sonypro':
        case 'sonyconsumer':
            if (rawRow) {
                mapped = mapTDSynnexProduct(rawRow, state.currentDistributor);
            } else {
                mapped = { ...product, vendorPartNumber: product.mpn, _source: state.currentDistributor };
            }
            break;
        case 'adi':
            if (rawRow) {
                mapped = mapADIGlobalProduct(rawRow);
            } else {
                mapped = { ...product, vendorPartNumber: product.mpn, adiSku: product.vpn, _source: 'adi' };
            }
            break;
        case 'almo':
            mapped = rawRow
                ? mapAlmoProduct(rawRow)
                : product._source === 'almo'
                    ? product
                    : { ...product, vendorPartNumber: product.mpn, almoSku: product.vpn, distributorPartNumber: product.vpn, _source: 'almo' };
            break;
        case 'teledynamics':
            mapped = rawRow
                ? mapTeledynamicsProduct(rawRow)
                : product._source === 'teledynamics'
                    ? product
                    : { ...product, vendorPartNumber: product.mpn, teledynamicsPn: product.vpn, distributorPartNumber: product.vpn, _source: 'teledynamics' };
            break;
        case 'dandh':
            mapped = rawRow
                ? mapDandhProduct(rawRow)
                : product._source === 'dandh'
                    ? product
                    : { ...product, vendorPartNumber: product.mpn, dandhItemNumber: product.vpn, distributorPartNumber: product.vpn, _source: 'dandh' };
            break;
        case 'vendordirect':
            mapped = rawRow
                ? mapVendorDirectProduct(rawRow)
                : product._source === 'vendordirect'
                    ? product
                    : { ...product, vendorPartNumber: product.mpn, distributorPartNumber: product.mpn, _source: 'vendordirect' };
            break;
        case 'ingram':
        default:
            if (rawRow) {
                // Map Ingram RPC row to the format showProductDetails expects
                // Product info from DB, pricing from API (fetched by showProductDetails)
                mapped = {
                    ingramPartNumber: rawRow.ingram_part_number || product._fileVpn || product.mpn || '',
                    vendorPartNumber: rawRow.vendor_part_number || '',
                    vendorName: rawRow.manufacturer || rawRow.vendor_name || '',
                    description: rawRow.description_line_1 || rawRow.description || '',
                    extraDescription: [rawRow.description_line_1, rawRow.description_line_2].filter(Boolean).join(' '),
                    category: rawRow.level_1_name || rawRow.category || '',
                    subCategory: rawRow.level_2_name || '',
                    productType: rawRow.media_type || '',
                    replacementSku: rawRow.substitute_part_number || '',
                    upcCode: rawRow.upc_code || '',
                    retailPrice: rawRow.retail_price,
                    customerPrice: rawRow.customer_price,
                    pricingData: null,
                    _source: 'ingram'
                };
            } else {
                mapped = { ...product, vendorPartNumber: product.mpn, ingramPartNumber: product._fileVpn || product.vpn || product.mpn, _source: 'ingram' };
            }
            break;
    }

    // Temporarily place the fully mapped product into state.currentProducts so showProductDetails can find it
    const tempIndex = state.currentProducts.length;
    state.currentProducts.push(mapped);
    showProductDetails(tempIndex);
}

function bulkFormatPrice(value) {
    if (value === null || value === undefined || value === '') return '\u2014';
    const num = parseFloat(value);
    if (isNaN(num)) return '\u2014';
    return '$' + num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

// =====================================================
// BULK SEARCH — Results Pricing Toggle
// =====================================================

function bulkSetResultsPricingMode(mode) {
    bulkState.resultsPricingMode = mode;

    // Update only the results toggle button states (not the queue toggle)
    const toggle = document.getElementById('bulkResultsPricingToggle');
    if (toggle) {
        toggle.querySelectorAll('.pricing-toggle-btn').forEach(btn => {
            btn.classList.toggle('active', btn.getAttribute('data-price') === mode);
        });
    }

    // Re-render results with new pricing mode
    bulkDisplayResults();
}

// =====================================================
// Phase 7b Step 3: MSRP Comparison Panel
// =====================================================

/**
 * Populates and shows the MSRP comparison panel.
 * Called from bulkLoadProducts() when mismatches are detected.
 */
function bulkShowMsrpComparisonPanel() {
    const panel = document.getElementById('bulkMsrpComparisonPanel');
    const tbody = document.getElementById('bulkMsrpComparisonBody');
    if (!panel || !tbody) return;

    tbody.innerHTML = '';

    bulkState.msrpMismatches.forEach(item => {
        const mpnKey = item.mpn.toUpperCase();
        const choice = bulkState.msrpChoices.get(mpnKey) || 'quote';
        const diff = item.difference; // dbMsrp - fileMsrp
        const isDecrease = diff < 0; // current DB price is lower
        const absDiff = Math.abs(diff);

        const changeArrow = isDecrease ? '\u25BC' : '\u25B2';
        const changeClass = isDecrease ? 'bulk-msrp-change-down' : 'bulk-msrp-change-up';
        const rowClass = choice === 'current' ? 'bulk-msrp-row-selected-current' : 'bulk-msrp-row-selected-quote';

        // Truncate description
        const desc = (item.description || '').length > 50
            ? item.description.substring(0, 47) + '...'
            : (item.description || '');

        const tr = document.createElement('tr');
        tr.id = 'bulkMsrpRow_' + mpnKey;
        tr.className = rowClass;
        tr.innerHTML = `
            <td title="${item.mpn}">${item.mpn}</td>
            <td title="${item.description || ''}">${desc}</td>
            <td>${bulkFormatPrice(item.fileMsrp)}</td>
            <td>${bulkFormatPrice(item.dbMsrp)}</td>
            <td class="${changeClass}">${bulkFormatPrice(absDiff).replace('$', '$\u200B')} ${changeArrow}</td>
            <td>
                <div class="bulk-msrp-radio-group">
                    <label><input type="radio" name="bulkMsrpChoice_${mpnKey}" value="quote"
                        ${choice === 'quote' ? 'checked' : ''}
                        onchange="bulkMsrpToggleChoice('${mpnKey}', 'quote')">Q</label>
                    <label><input type="radio" name="bulkMsrpChoice_${mpnKey}" value="current"
                        ${choice === 'current' ? 'checked' : ''}
                        onchange="bulkMsrpToggleChoice('${mpnKey}', 'current')">C</label>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });

    // Hide results panel while comparison is active
    const resultsPanel = document.getElementById('bulkResultsPanel');
    if (resultsPanel) resultsPanel.style.display = 'none';

    panel.style.display = 'flex';
    document.getElementById('bulkMsrpComparisonPanel').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

/**
 * Sets all MSRP choices to 'quote' or 'current'.
 */
function bulkMsrpChooseAll(choice) {
    bulkState.msrpMismatches.forEach(item => {
        const mpnKey = item.mpn.toUpperCase();
        bulkState.msrpChoices.set(mpnKey, choice);

        // Update radio button
        const radio = document.querySelector(`input[name="bulkMsrpChoice_${mpnKey}"][value="${choice}"]`);
        if (radio) radio.checked = true;

        // Update row styling
        const row = document.getElementById('bulkMsrpRow_' + mpnKey);
        if (row) {
            row.className = choice === 'current' ? 'bulk-msrp-row-selected-current' : 'bulk-msrp-row-selected-quote';
        }
    });
}

/**
 * Handles individual radio button change.
 */
function bulkMsrpToggleChoice(mpnKey, choice) {
    bulkState.msrpChoices.set(mpnKey, choice);

    const row = document.getElementById('bulkMsrpRow_' + mpnKey);
    if (row) {
        row.className = choice === 'current' ? 'bulk-msrp-row-selected-current' : 'bulk-msrp-row-selected-quote';
    }
}

/**
 * Applies MSRP choices to bulkState.products and proceeds to results.
 */
function bulkApplyMsrpChoices() {
    bulkState.products.forEach(p => {
        if (p._dbMsrp != null && p._fileMsrp != null && p._dbMsrp !== p._fileMsrp) {
            const mpnKey = p.mpn.toUpperCase();
            const choice = bulkState.msrpChoices.get(mpnKey) || 'quote';

            if (choice === 'current') {
                p.msrp = p._dbMsrp;
                p._msrpAdjusted = true;
                p._msrpDirection = (p._dbMsrp < p._fileMsrp) ? 'down' : 'up';
            } else {
                p.msrp = p._fileMsrp;
                p._msrpAdjusted = false;
            }
        }
    });

    // Set results pricing toggle default based on choices
    const hasCurrentChoice = Array.from(bulkState.msrpChoices.values()).some(v => v === 'current');
    bulkState.resultsPricingMode = hasCurrentChoice ? 'msrp' : 'reseller';

    bulkHideMsrpComparisonPanel();
    bulkDisplayResults();
    scrollToPanel('bulkResultsPanel');

    // Show re-edit button if mismatches exist
    const reEditBtn = document.getElementById('bulkMsrpReEditBtn');
    if (reEditBtn) {
        reEditBtn.style.display = bulkState.msrpMismatches.length > 0 ? '' : 'none';
    }
}

/**
 * Hides the MSRP comparison panel.
 */
function bulkHideMsrpComparisonPanel() {
    const panel = document.getElementById('bulkMsrpComparisonPanel');
    if (panel) panel.style.display = 'none';
}

// Bulk spreadsheet preview vertical resize
function initBulkPreviewResize() {
    const handle = document.getElementById('bulkPreviewResizeHandle');
    const target = document.getElementById('bulkSpreadsheetPreview');

    if (!handle || !target) return;

    let isResizingPreview = false;
    let previewResizeStartY = 0;
    let previewResizeStartHeight = 0;

    handle.addEventListener('mousedown', (e) => {
        isResizingPreview = true;
        previewResizeStartY = e.clientY;
        previewResizeStartHeight = target.offsetHeight;
        document.body.style.cursor = 'ns-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isResizingPreview) return;

        const deltaY = e.clientY - previewResizeStartY;
        const newHeight = Math.max(80, Math.min(800, previewResizeStartHeight + deltaY));
        target.style.height = newHeight + 'px';
        bulkState.userHasResized = true;
    });

    document.addEventListener('mouseup', () => {
        if (isResizingPreview) {
            isResizingPreview = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });
}

// Bulk results panel vertical resize
function initBulkResultsResize() {
    const handle = document.getElementById('bulkResultsResizeHandle');
    const target = document.getElementById('bulkResultsPanel');

    if (!handle || !target) return;

    let isResizingResults = false;
    let resultsResizeStartY = 0;
    let resultsResizeStartHeight = 0;

    handle.addEventListener('mousedown', (e) => {
        isResizingResults = true;
        resultsResizeStartY = e.clientY;
        resultsResizeStartHeight = target.offsetHeight;
        document.body.style.cursor = 'ns-resize';
        document.body.style.userSelect = 'none';
        e.preventDefault();
    });

    document.addEventListener('mousemove', (e) => {
        if (!isResizingResults) return;

        const deltaY = e.clientY - resultsResizeStartY;
        const newHeight = Math.max(100, Math.min(2000, resultsResizeStartHeight + deltaY));
        target.style.maxHeight = newHeight + 'px';
        target.style.overflow = 'hidden';
    });

    document.addEventListener('mouseup', () => {
        if (isResizingResults) {
            isResizingResults = false;
            document.body.style.cursor = '';
            document.body.style.userSelect = '';
        }
    });
}

// =====================================================
// BULK SEARCH — Phase 8: Pagination
// =====================================================

function bulkChangePage(delta) {
    const totalProducts = bulkState.products.filter(p => !p.not_found).length;
    const totalPages = Math.ceil(totalProducts / bulkState.resultsPerPage);
    const newPage = bulkState.resultsPage + delta;
    if (newPage < 1 || newPage > totalPages) return;
    bulkState.resultsPage = newPage;
    bulkDisplayResults();
}

function bulkUpdatePagination() {
    const pagination = document.getElementById('bulkPagination');
    const totalProducts = bulkState.products.filter(p => !p.not_found).length;
    const totalPages = Math.ceil(totalProducts / bulkState.resultsPerPage);

    if (totalPages <= 1) {
        if (pagination) pagination.style.display = 'none';
        return;
    }

    if (pagination) {
        pagination.style.display = 'flex';
        document.getElementById('bulkPageInfo').textContent = 'Page ' + bulkState.resultsPage + ' of ' + totalPages;
        document.getElementById('bulkPrevPage').disabled = bulkState.resultsPage <= 1;
        document.getElementById('bulkNextPage').disabled = bulkState.resultsPage >= totalPages;
    }
}

// =====================================================
// BULK SEARCH — Phase 8.6: Collapsible Section Headers
// =====================================================

// Track collapsed state
bulkState.collapsedSections = new Set(['engQuoteContent']);

function bulkToggleSection(sectionId) {
    var header = document.querySelector('.bulk-collapsible-header[data-section="' + sectionId + '"]');
    var content = document.getElementById(sectionId);
    if (!header || !content) return;

    if (bulkState.collapsedSections.has(sectionId)) {
        bulkState.collapsedSections.delete(sectionId);
        header.classList.remove('bulk-section-collapsed');
        content.classList.remove('bulk-section-hidden');

        // Re-expand textarea after section becomes visible
        if (sectionId === 'bulkParsedContent') {
            requestAnimationFrame(function() {
                var el = document.getElementById('bulkParsedSkusEditable');
                if (!el || !el.value) return;
                el.style.height = 'auto';
                el.style.height = Math.max(48, el.scrollHeight + 4) + 'px';
            });
        }
    } else {
        bulkState.collapsedSections.add(sectionId);
        header.classList.add('bulk-section-collapsed');
        content.classList.add('bulk-section-hidden');
    }
}

// =====================================================
// ENGINEERING QUOTES (BOM upload, per-item distributor choice)
// =====================================================
// Upload a bill of materials (Part Number / Manufacturer / Qty). Every part is
// looked up in all six price sheets; each row gets a dropdown of the
// distributors that carry it (defaulting to the lowest cost) and the chosen
// items go to the Product Queue with their quantities. Queue items keep their
// own _source, so one queue can mix distributors (as Universal Search does).

const ENG_QUOTE_DISTRIBUTORS = ['ingram', 'tdsynnex', 'sonypro', 'sonyconsumer', 'adi', 'almo', 'teledynamics', 'dandh', 'vendordirect']
    .filter(isDistributorVisible);

// Columns holding the manufacturer part number in each price sheet table
const ENG_QUOTE_MPN_COLUMNS = {
    ingram: ['vendor_part_number'],
    tdsynnex: ['manufacturer_part_number'],
    sonypro: ['manufacturer_part_number'],
    sonyconsumer: ['manufacturer_part_number'],
    adi: ['product_code_mpn', 'vendor_part_code'],
    almo: ['mpn', 'almo_sku'],
    teledynamics: ['mpn', 'teledynamics_pn'],
    dandh: ['mpn', 'dandh_item_number'],
    vendordirect: ['manufacturer_part_number', 'secondary_code']
};

// Small tables are searched case-insensitively (ilike) on these columns, since
// they hold mixed-case model names. Large tables stay on exact in.() matches,
// which use the part number indexes (ilike there exceeds the 3 s timeout).
const ENG_QUOTE_ILIKE_COLUMNS = {
    vendordirect: ['secondary_code']
};

const ENG_QUOTE_BATCH_SIZE = 15;
const engQuoteState = { items: [], fileName: '', rows: null, failedDistributors: [] };

function engQuoteNormalizeMpn(value) {
    return String(value || '').trim().toUpperCase();
}

function engQuoteNormalizeMfr(value) {
    return String(value || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}

// Loose manufacturer match: first word of one appears at the start of the other
// ("Axis" ~ "AXIS COMMUNICATIONS", "Barco" ~ "BARCO INC.")
function engQuoteMfrMatches(sheetMfr, rowMfr) {
    const a = engQuoteNormalizeMfr(sheetMfr);
    const b = engQuoteNormalizeMfr(rowMfr);
    if (!a || !b) return false;
    const aFirst = a.split(' ')[0];
    const bFirst = b.split(' ')[0];
    return b.startsWith(aFirst) || a.startsWith(bFirst);
}

/**
 * Find the header row and the Part Number / Manufacturer / Qty columns.
 * Returns { headerRow, partCol, mfrCol, qtyCol, descCol } or null.
 */
function engQuoteDetectColumns(rows) {
    const partRe = /part\s*(number|no\.?|num|#)|\bmpn\b|mfg\.?\s*part|mfr\.?\s*part|manufacturer\s*part|\bmodel\b|\bsku\b/i;
    const mfrRe = /manufacturer|\bmfr\b|\bmfg\b|\bbrand\b|\bmake\b/i;
    const qtyRe = /\bqty\b|quantity/i;
    const descRe = /description|\bdesc\b/i;

    const scanLimit = Math.min(rows.length, 25);
    for (let r = 0; r < scanLimit; r++) {
        const row = rows[r] || [];
        let partCol = -1, mfrCol = -1, qtyCol = -1, descCol = -1;
        row.forEach((cell, c) => {
            const text = String(cell || '').trim();
            if (!text) return;
            if (partCol === -1 && partRe.test(text)) partCol = c;
            else if (mfrCol === -1 && mfrRe.test(text) && !partRe.test(text)) mfrCol = c;
            else if (qtyCol === -1 && qtyRe.test(text)) qtyCol = c;
            else if (descCol === -1 && descRe.test(text)) descCol = c;
        });
        if (partCol !== -1) return { headerRow: r, partCol, mfrCol, qtyCol, descCol };
    }
    return null;
}

function engQuoteHandleFile(event) {
    const file = event.target.files ? event.target.files[0] : null;
    event.target.value = ''; // allow re-uploading the same file
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            // raw: keep CSV cells as typed, so part numbers like "02134-001"
            // aren't turned into dates (only affects CSV/text files)
            const workbook = XLSX.read(new Uint8Array(e.target.result), { type: 'array', raw: true });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
            engQuoteLoadRows(rows, file.name);
        } catch (err) {
            console.error('[EngQuote] Parse error:', err);
            showStatus(`Couldn't read ${file.name}: ${err.message}`, 'error');
        }
    };
    reader.onerror = function() { showStatus('Error reading file', 'error'); };
    reader.readAsArrayBuffer(file);
}

async function engQuoteLoadRows(rows, fileName) {
    const cols = engQuoteDetectColumns(rows);
    if (!cols) {
        showStatus('No Part Number column found. Use the template headers: Part Number, Manufacturer, Qty', 'error');
        return;
    }

    // Build items, merging repeated part numbers (quantities are added together)
    const byMpn = new Map();
    for (let r = cols.headerRow + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const mpn = engQuoteNormalizeMpn(row[cols.partCol]);
        if (!mpn) continue;
        const parsedQty = cols.qtyCol !== -1 ? parseInt(String(row[cols.qtyCol]).replace(/,/g, ''), 10) : NaN;
        const qty = !isNaN(parsedQty) && parsedQty >= 1 ? Math.min(parsedQty, 9999) : 1;
        const existing = byMpn.get(mpn);
        if (existing) {
            existing.qty = Math.min(existing.qty + qty, 9999);
            existing.merged = true;
            continue;
        }
        byMpn.set(mpn, {
            mpn,
            rawPart: String(row[cols.partCol]).trim(),
            manufacturer: cols.mfrCol !== -1 ? String(row[cols.mfrCol] || '').trim() : '',
            sheetDescription: cols.descCol !== -1 ? String(row[cols.descCol] || '').trim() : '',
            qty,
            matches: {},      // option key -> mapped product (one per matching row)
            selected: null,   // chosen option key
            include: false,
            merged: false
        });
    }

    if (byMpn.size === 0) {
        showStatus('No part numbers found under the Part Number column', 'error');
        return;
    }

    engQuoteState.items = [...byMpn.values()];
    engQuoteState.fileName = fileName;
    engQuoteState.rows = rows; // kept for Retry
    document.getElementById('engQuoteFileName').textContent = `${fileName} \u2014 looking up ${engQuoteState.items.length} parts\u2026`;
    document.getElementById('engQuoteClearBtn').style.display = '';
    const summaryEl = document.getElementById('engQuoteSummary');
    summaryEl.style.display = '';
    summaryEl.textContent = 'Checking every distributor price sheet\u2026';

    await engQuoteLookupAll();

    // Default each item to the lowest-cost distributor that carries it
    engQuoteState.items.forEach(item => {
        const options = engQuoteSortedOptions(item);
        item.selected = options.length ? options[0].key : null;
        item.include = !!item.selected;
    });

    document.getElementById('engQuoteFileName').textContent = fileName;
    engQuoteRender();
}

// Normalized key used to match BOM parts to price sheet rows: uppercase,
// letters and digits only ("FW-85BZ40L" and "FW85BZ40L" both -> "FW85BZ40L")
function engQuoteMatchKey(value) {
    return String(value || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

/**
 * Spellings to look up for one BOM part. Sheets differ on dashes and spaces,
 * and BOMs sometimes list two codes in one cell ("M4250-26G4F-POE+ (GSM4230P)").
 */
function engQuoteMpnVariants(raw) {
    const text = String(raw || '').trim();
    const tokens = new Set([text]);
    text.split(/[()\[\];,]|\s\/\s/).map(t => t.trim()).filter(t => t.length >= 3).forEach(t => tokens.add(t));
    const variants = new Set();
    tokens.forEach(t => {
        const upper = t.toUpperCase();
        variants.add(t);
        variants.add(upper);
        variants.add(upper.replace(/\s+/g, ''));
        variants.add(upper.replace(/\s+/g, '-'));
        variants.add(upper.replace(/[^A-Z0-9]/g, ''));
    });
    return [...variants].filter(v => v.length >= 3);
}

async function engQuoteLookupAll() {
    const items = engQuoteState.items;
    engQuoteState.failedDistributors = [];

    // Every spelling of every part points back to its BOM item
    const itemsByKey = new Map();
    items.forEach(item => {
        item.variants = engQuoteMpnVariants(item.rawPart || item.mpn);
        item.variants.forEach(v => {
            const key = engQuoteMatchKey(v);
            if (key && !itemsByKey.has(key)) itemsByKey.set(key, item);
        });
    });

    await Promise.all(ENG_QUOTE_DISTRIBUTORS.map(async dist => {
        for (let i = 0; i < items.length; i += ENG_QUOTE_BATCH_SIZE) {
            const chunk = items.slice(i, i + ENG_QUOTE_BATCH_SIZE);
            const values = [...new Set(chunk.flatMap(item => item.variants))];
            const rows = await engQuoteFetchRows(dist, values);
            if (rows === null) {
                if (!engQuoteState.failedDistributors.includes(dist)) engQuoteState.failedDistributors.push(dist);
                continue;
            }
            rows.forEach(row => {
                const product = mapUniversalRow(dist, row);
                const rowId = product.distributorPartNumber || product.vendorPartNumber || product.ingramPartNumber || '';
                ENG_QUOTE_MPN_COLUMNS[dist].forEach(col => {
                    const rowPart = row[col];
                    const item = itemsByKey.get(engQuoteMatchKey(rowPart));
                    if (!item) return;
                    const key = `${dist}::${rowId}`;
                    if (item.matches[key]) return;
                    item.matches[key] = product;
                    // Note when the part number sent to Zoho differs from the BOM
                    // (e.g. FW-85BZ40L -> FW85BZ40L, TLP Pro 725T -> 60-1562-12)
                    item.matchedAs = item.matchedAs || {};
                    const sheetPart = product.vendorPartNumber || String(rowPart);
                    item.matchedAs[key] = engQuoteNormalizeMpn(sheetPart) !== item.mpn ? sheetPart : null;
                });
            });
        }
    }));

    items.forEach(item => {
        if (!item.manufacturer) return;
        ENG_QUOTE_DISTRIBUTORS.forEach(dist => {
            const keys = Object.keys(item.matches).filter(k => k.startsWith(`${dist}::`));
            const matching = keys.filter(k => engQuoteMfrMatches(item.manufacturer, item.matches[k].vendorName));
            if (matching.length && matching.length < keys.length) {
                keys.filter(k => !matching.includes(k)).forEach(k => delete item.matches[k]);
            }
        });
    });
}

/**
 * Exact-match lookup (in.(...)) so Postgres can use the part number indexes.
 * An ilike scan of the larger tables runs past the 3 s anon statement timeout.
 * Returns the rows, or null when the request failed.
 */
async function engQuoteFetchRows(dist, values) {
    const table = SKU_LOOKUP_TABLES[dist]?.table;
    if (!table || !values.length) return [];
    // Exact match ignoring punctuation and case, so a BOM's "FW85BZ40L" also
    // finds a sheet's "FW-85BZ40L" (the spelling variants below can't add dashes)
    const rpcRows = await callPartSearchRpc('part_lookup_exact', { p_distributor: dist, p_terms: values, p_limit: 1000 });
    if (rpcRows) return rpcRows;
    const quote = v => '"' + v.replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
    const likeQuote = v => quote(v.replace(/[%_\\]/g, '\\$&'));
    const list = `(${values.map(quote).join(',')})`;
    const ilikeCols = ENG_QUOTE_ILIKE_COLUMNS[dist] || [];
    const clauses = [];
    ENG_QUOTE_MPN_COLUMNS[dist].forEach(col => {
        if (ilikeCols.includes(col)) {
            // ilike is case-insensitive, so one spelling per case-folded value
            const folded = [...new Set(values.map(v => v.toUpperCase()))];
            folded.forEach(v => clauses.push(`${col}.ilike.${likeQuote(v)}`));
        } else {
            clauses.push(`${col}.in.${list}`);
        }
    });
    const filter = clauses.length === 1 && !ilikeCols.length
        ? `${ENG_QUOTE_MPN_COLUMNS[dist][0]}=in.${encodeURIComponent(list)}`
        : `or=(${encodeURIComponent(clauses.join(','))})`;
    const url = `${SUPABASE_URL}/rest/v1/${table}?select=*&${filter}&limit=1000`;
    try {
        const res = await fetch(url, {
            headers: {
                'apikey': SUPABASE_ANON_KEY,
                'Authorization': `Bearer ${SUPABASE_ANON_KEY}`
            }
        });
        if (!res.ok) {
            console.error(`[EngQuote] ${dist} lookup failed: ${res.status}`, await res.text().catch(() => ''));
            return null;
        }
        return await res.json();
    } catch (err) {
        console.error(`[EngQuote] ${dist} lookup error:`, err);
        return null;
    }
}

function engQuoteCost(product) {
    const v = product?.resellerPrice ?? product?.pricingData?.pricing?.customerPrice;
    return v === null || v === undefined || isNaN(v) ? null : Number(v);
}

function engQuoteMsrp(product) {
    const v = product?.pricingData?.pricing?.retailPrice ?? product?.retailPrice;
    return v === null || v === undefined || isNaN(v) ? null : Number(v);
}

// Distributors carrying the item, cheapest first (no cost sorts last)
function engQuoteSortedOptions(item) {
    const keys = Object.keys(item.matches);
    const perDist = {};
    keys.forEach(k => { const d = k.split('::')[0]; perDist[d] = (perDist[d] || 0) + 1; });
    return keys
        .map(key => {
            const dist = key.split('::')[0];
            const product = item.matches[key];
            return { key, dist, product, cost: engQuoteCost(product), partId: key.slice(dist.length + 2), multiple: perDist[dist] > 1 };
        })
        .sort((a, b) => (a.cost ?? Infinity) - (b.cost ?? Infinity) ||
            ENG_QUOTE_DISTRIBUTORS.indexOf(a.dist) - ENG_QUOTE_DISTRIBUTORS.indexOf(b.dist));
}

function engQuoteFormatMoney(v) {
    return v === null || v === undefined
        ? '-'
        : `$${Number(v).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function engQuoteRender() {
    const body = document.getElementById('engQuoteBody');
    if (!body) return;
    const items = engQuoteState.items;

    body.innerHTML = items.map((item, index) => {
        const options = engQuoteSortedOptions(item);
        const product = item.selected ? item.matches[item.selected] : null;
        const found = options.length > 0;
        const select = found
            ? `<select class="eng-quote-source" onchange="engQuoteSelectSource(${index}, this.value)">
                   ${options.map((o, i) => `<option value="${escapeHtml(o.key)}"${o.key === item.selected ? ' selected' : ''} title="${escapeHtml(o.product.description || '')}">${escapeHtml(DISTRIBUTORS[o.dist]?.name || o.dist)}${o.multiple ? ` \u00b7 ${escapeHtml(o.partId)}` : ''} \u00b7 ${engQuoteFormatMoney(o.cost)}${i === 0 && options.length > 1 ? ' (lowest)' : ''}</option>`).join('')}
               </select>`
            : '<span class="eng-quote-not-found">Not found</span>';
        const matchedAs = item.selected && item.matchedAs?.[item.selected];
        const matchedNote = matchedAs
            ? `<div class="eng-quote-matched-as" title="The price sheet lists this part as ${escapeHtml(matchedAs)}">matched as ${escapeHtml(matchedAs)}</div>`
            : '';
        // Some sheets (e.g. Almo) store the part number as the product name
        const productDesc = product?.description && engQuoteNormalizeMpn(product.description) !== item.mpn
            ? product.description
            : product?.extraDescription;
        const description = productDesc || item.sheetDescription || '';
        return `
            <tr class="${found ? '' : 'eng-quote-row-missing'}">
                <td class="eng-col-check"><input type="checkbox" ${item.include ? 'checked' : ''} ${found ? '' : 'disabled'} onchange="engQuoteToggleItem(${index}, this.checked)"></td>
                <td class="eng-col-part">${escapeHtml(item.mpn)}</td>
                <td>${escapeHtml(item.manufacturer || product?.vendorName || '-')}</td>
                <td class="eng-col-qty"><input type="number" class="eng-quote-qty" value="${item.qty}" min="1" max="9999" onchange="engQuoteSetQty(${index}, this.value)">${item.merged ? '<span class="eng-quote-merged" title="This part appeared more than once in the sheet; quantities were added together">merged</span>' : ''}</td>
                <td class="eng-col-source">${select}${matchedNote}</td>
                <td class="eng-col-desc" title="${escapeHtml(description)}">${escapeHtml(description || '-')}</td>
                <td class="eng-col-price">${engQuoteFormatMoney(engQuoteCost(product))}</td>
                <td class="eng-col-price">${engQuoteFormatMoney(engQuoteMsrp(product))}</td>
            </tr>`;
    }).join('');

    const foundCount = items.filter(i => engQuoteSortedOptions(i).length).length;
    const missing = items.length - foundCount;
    const summaryEl = document.getElementById('engQuoteSummary');
    summaryEl.style.display = '';
    summaryEl.innerHTML = `<strong>${items.length}</strong> parts \u00b7 <span class="eng-quote-found">${foundCount} found</span>` +
        (missing ? ` \u00b7 <span class="eng-quote-missing">${missing} not found</span>` : '') +
        ' \u00b7 costs are from price sheets';
    const failed = engQuoteState.failedDistributors || [];
    if (failed.length) {
        const names = failed.map(d => DISTRIBUTORS[d]?.name || d).join(', ');
        summaryEl.innerHTML += `<div class="eng-quote-warning">Couldn't reach ${escapeHtml(names)}, so results may be incomplete. <a href="#" onclick="event.preventDefault(); engQuoteRetry();">Retry</a></div>`;
    }

    document.getElementById('engQuoteTableWrap').style.display = '';
    document.getElementById('engQuoteActions').style.display = '';
    engQuoteInitColumns();
    engQuoteUpdateSelection();
}

// ---- Column sizing: drag a header's right edge; double-click resets it ----
const ENG_QUOTE_COL_DEFAULTS = { check: 32, part: 115, mfr: 105, qty: 70, source: 165, desc: 110, cost: 80, msrp: 80 };
const ENG_QUOTE_COL_MIN = 50;
const ENG_QUOTE_COL_STORAGE_KEY = 'cv.engQuoteColWidths';
let engQuoteColWidths = null;
let engQuoteColumnsReady = false;

function engQuoteLoadColWidths() {
    let saved = {};
    try { saved = JSON.parse(localStorage.getItem(ENG_QUOTE_COL_STORAGE_KEY) || '{}') || {}; } catch (e) { saved = {}; }
    engQuoteColWidths = { ...ENG_QUOTE_COL_DEFAULTS };
    Object.keys(saved).forEach(k => {
        if (k in engQuoteColWidths && Number(saved[k]) >= ENG_QUOTE_COL_MIN) engQuoteColWidths[k] = Number(saved[k]);
    });
    engQuoteColWidths._descAuto = !('desc' in saved);
}

function engQuoteSaveColWidths() {
    const toSave = {};
    Object.keys(ENG_QUOTE_COL_DEFAULTS).forEach(k => {
        if (k === 'desc' && engQuoteColWidths._descAuto) return;
        if (engQuoteColWidths[k] !== ENG_QUOTE_COL_DEFAULTS[k] || k === 'desc') toSave[k] = engQuoteColWidths[k];
    });
    try { localStorage.setItem(ENG_QUOTE_COL_STORAGE_KEY, JSON.stringify(toSave)); } catch (e) { /* storage unavailable */ }
}

// Apply widths; until the user sizes Description it absorbs the spare width
function engQuoteApplyColWidths() {
    const table = document.getElementById('engQuoteTable');
    const wrap = document.getElementById('engQuoteTableWrap');
    if (!table || !wrap || !engQuoteColWidths) return;
    const widths = { ...engQuoteColWidths };
    const others = Object.keys(ENG_QUOTE_COL_DEFAULTS).filter(k => k !== 'desc').reduce((sum, k) => sum + widths[k], 0);
    if (widths._descAuto) {
        const available = wrap.clientWidth - others - 2;
        widths.desc = Math.max(ENG_QUOTE_COL_DEFAULTS.desc, available);
    }
    table.querySelectorAll('colgroup col').forEach(col => {
        col.style.width = `${widths[col.dataset.col]}px`;
    });
    table.style.width = `${others + widths.desc}px`;
}

function engQuoteInitColumns() {
    if (!engQuoteColWidths) engQuoteLoadColWidths();
    engQuoteApplyColWidths();
    if (engQuoteColumnsReady) return;
    engQuoteColumnsReady = true;

    document.querySelectorAll('#engQuoteTable th[data-col] .eng-col-resizer').forEach(handle => {
        const key = handle.parentElement.dataset.col;
        handle.addEventListener('mousedown', e => {
            e.preventDefault();
            e.stopPropagation();
            const startX = e.clientX;
            const col = document.querySelector(`#engQuoteColgroup col[data-col="${key}"]`);
            const startWidth = col ? col.getBoundingClientRect().width : engQuoteColWidths[key];
            if (key === 'desc') engQuoteColWidths._descAuto = false;
            document.body.classList.add('eng-col-resizing');
            const onMove = ev => {
                engQuoteColWidths[key] = Math.max(ENG_QUOTE_COL_MIN, Math.round(startWidth + ev.clientX - startX));
                engQuoteApplyColWidths();
            };
            const onUp = () => {
                document.removeEventListener('mousemove', onMove);
                document.removeEventListener('mouseup', onUp);
                document.body.classList.remove('eng-col-resizing');
                engQuoteSaveColWidths();
            };
            document.addEventListener('mousemove', onMove);
            document.addEventListener('mouseup', onUp);
        });
        handle.addEventListener('dblclick', e => {
            e.stopPropagation();
            engQuoteColWidths[key] = ENG_QUOTE_COL_DEFAULTS[key];
            if (key === 'desc') engQuoteColWidths._descAuto = true;
            engQuoteApplyColWidths();
            engQuoteSaveColWidths();
        });
    });
    window.addEventListener('resize', engQuoteApplyColWidths);
}

function engQuoteRetry() {
    if (engQuoteState.rows) engQuoteLoadRows(engQuoteState.rows, engQuoteState.fileName);
}

function engQuoteUpdateSelection() {
    const items = engQuoteState.items;
    const selectable = items.filter(i => i.selected);
    const chosen = selectable.filter(i => i.include);
    const total = chosen.reduce((sum, i) => sum + (engQuoteCost(i.matches[i.selected]) || 0) * i.qty, 0);

    const selectAll = document.getElementById('engQuoteSelectAll');
    if (selectAll) {
        selectAll.checked = chosen.length > 0 && chosen.length === selectable.length;
        selectAll.indeterminate = chosen.length > 0 && chosen.length < selectable.length;
    }
    const totalEl = document.getElementById('engQuoteSelectedTotal');
    if (totalEl) totalEl.textContent = `${chosen.length} selected \u00b7 ${engQuoteFormatMoney(total)} total cost`;
    const addBtn = document.getElementById('engQuoteAddBtn');
    if (addBtn) addBtn.disabled = chosen.length === 0;
}

function engQuoteSelectSource(index, key) {
    const item = engQuoteState.items[index];
    if (!item || !item.matches[key]) return;
    item.selected = key;
    engQuoteRender();
}

function engQuoteToggleItem(index, checked) {
    const item = engQuoteState.items[index];
    if (!item) return;
    item.include = checked && !!item.selected;
    engQuoteUpdateSelection();
}

function engQuoteToggleAll(checked) {
    engQuoteState.items.forEach(item => { item.include = checked && !!item.selected; });
    engQuoteRender();
}

function engQuoteSetQty(index, value) {
    const item = engQuoteState.items[index];
    if (!item) return;
    const qty = parseInt(value, 10);
    item.qty = !isNaN(qty) && qty >= 1 ? Math.min(qty, 9999) : 1;
    engQuoteUpdateSelection();
}

async function engQuoteAddToQueue() {
    const chosen = engQuoteState.items.filter(i => i.include && i.selected);
    if (!chosen.length) {
        showStatus('No items selected', 'error');
        return;
    }

    const products = chosen.map(item => {
        const matched = item.matches[item.selected];
        return {
            ...matched,
            // Fall back to the BOM's manufacturer if the price sheet row has none
            vendorName: matched.vendorName || item.manufacturer || '',
            qty: item.qty,
            customerDiscount: 0,
            _fullyMapped: true
        };
    });

    const noMfr = products.filter(p => !p.vendorName);
    if (noMfr.length) {
        showStatus(`Add a manufacturer in the BOM for: ${noMfr.map(p => p.vendorPartNumber).join(', ')}`, 'error');
        return;
    }

    // Map each distributor's manufacturer name to a Zoho manufacturer now, so
    // unmapped names are resolved here instead of blocking Add to Quote later.
    // Saved mappings are reused when the queue is submitted.
    const addBtn = document.getElementById('engQuoteAddBtn');
    if (addBtn) addBtn.disabled = true;
    try {
        const unique = new Map();
        products.forEach(p => {
            const key = `${p._source}::${p.vendorName}`;
            if (!unique.has(key)) unique.set(key, { name: p.vendorName, distributor: p._source });
        });
        showStatus('Checking manufacturer mappings...', 'loading');
        let results = null;
        try {
            results = await checkManufacturerMappingsBatch([...unique.values()]);
        } catch (err) {
            // Don't block on a failed check - submission checks again
            console.error('[EngQuote] Manufacturer check failed:', err);
            showStatus('Couldn\'t check manufacturer mappings now; they\'ll be checked when the quote is submitted', 'info');
        }
        const unresolved = (results || [])
            .filter(r => !r.found)
            .map(r => ({ distributorName: r.distributor_name, distributor: r.distributor_source }));
        if (unresolved.length) {
            try {
                await showMfrResolutionPanel(unresolved);
            } catch (cancelled) {
                showStatus('Add to Queue cancelled: manufacturers were not mapped', 'info');
                return;
            }
        }

        const queue = getActiveQueue();
        let added = 0, skipped = 0;
        products.forEach(product => {
            const key = getProductKey(product);
            if (queue.some(p => getProductKey(p) === key)) {
                skipped++;
                return;
            }
            queue.push(product);
            added++;
        });
        setActiveQueue(queue);

        updateQueueUI();
        updateFooterStats();
        document.querySelector('.queue-panel')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        showStatus(
            `Added ${added} item${added !== 1 ? 's' : ''} to queue` + (skipped ? `, ${skipped} already queued` : ''),
            added ? 'success' : 'info'
        );
    } finally {
        engQuoteUpdateSelection();
    }
}

function engQuoteClear() {
    engQuoteState.items = [];
    engQuoteState.fileName = '';
    engQuoteState.rows = null;
    engQuoteState.failedDistributors = [];
    document.getElementById('engQuoteBody').innerHTML = '';
    document.getElementById('engQuoteFileName').textContent = 'Sheet needs Part Number, Manufacturer and Qty columns';
    ['engQuoteSummary', 'engQuoteTableWrap', 'engQuoteActions', 'engQuoteClearBtn'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.style.display = 'none';
    });
}

function engQuoteDownloadTemplate() {
    const csv = [
        'Part Number,Manufacturer,Qty,Description',
        '02134-001,Axis,4,M2036-LE Bullet Camera',
        '02621-001,Axis,1,D8208-R Industrial PoE++ Switch',
        'R8787713K,Barco,2,ClickShare Bar Front Cover',
        'AVC-EW-E92,Avocor,1,Extended Warranty'
    ].join('\r\n') + '\r\n';
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'engineering-quote-template.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// =====================================================
// BULK SEARCH — Phase 8.7: Cmd/Ctrl + Scroll Wheel Zoom on Spreadsheet Preview
// =====================================================
// When user holds Cmd (Mac) or Ctrl (Windows/Linux) and scrolls the mouse wheel
// over the spreadsheet preview area, zoom in/out. Without modifier key, normal
// scrolling behavior is preserved. Reuses existing bulkZoomPreview() which handles
// min/max clamping (25%-150%) and sets userManuallyZoomed = true.

function initBulkScrollWheelZoom() {
    const previewContainer = document.getElementById('bulkPreviewContainer');
    if (!previewContainer) return;

    previewContainer.addEventListener('wheel', function(e) {
        // Only intercept when Cmd (Mac) or Ctrl (Windows/Linux) is held
        if (e.ctrlKey || e.metaKey) {
            e.preventDefault();
            // Scroll up (negative deltaY) = zoom in (+1), scroll down = zoom out (-1)
            const direction = e.deltaY < 0 ? 1 : -1;
            bulkZoomPreview(direction);
        }
    }, { passive: false });
}

// ========== BULK DISTRIBUTOR AUTO-DETECTION (Phase 9.2 Step 2) ==========

/**
 * Scan the first ~20 rows of bulkState.fileRows for distributor keywords
 * and auto-select the matching distributor tab if found.
 * Returns the detected distributor string ('ingram', 'tdsynnex') or null.
 */
function bulkDetectDistributor() {
    console.log('[BulkDetect] bulkDetectDistributor() called');

    if (!bulkState.fileRows || bulkState.fileRows.length === 0) {
        console.log('[BulkDetect] No fileRows available, returning null');
        return null;
    }

    console.log('[BulkDetect] Starting distributor detection, fileRows:', bulkState.fileRows.length, 'rows');

    // Scan ALL rows, return immediately on first match
    for (let r = 0; r < bulkState.fileRows.length; r++) {
        const row = bulkState.fileRows[r];
        if (!row) continue;

        // Concatenate all cells in this row into a single lowercase string
        let rowText = '';
        for (let c = 0; c < row.length; c++) {
            const cellVal = String(row[c] || '').trim().toLowerCase();
            if (cellVal) {
                rowText += ' ' + cellVal;
            }
        }

        if (!rowText) continue;

        console.log('[BulkDetect] Row', r, ':', rowText.substring(0, 100));

        // Check for distributor keywords — email domains first (most specific), then word-boundary terms
        let detected = null;

        if (/tdsynnex\.com/.test(rowText) || /td\s*synnex/.test(rowText) || /\bsynnex\b/.test(rowText)) {
            detected = 'tdsynnex';
        } else if (/ingrammicro\.com/.test(rowText) || /\bingram\b/.test(rowText)) {
            detected = 'ingram';
        } else if (/adiglobal\.com/.test(rowText) || /\badi\s*global\b/.test(rowText) || /\badi\b/.test(rowText)) {
            detected = 'adi';
        } else if (/teledynamics\.com/.test(rowText) || /\btele\s*dynamics\b/.test(rowText)) {
            detected = 'teledynamics';
        }

        if (detected) {
            const displayName = DISTRIBUTORS[detected] ? DISTRIBUTORS[detected].name : detected;
            console.log('[BulkDetect] MATCH FOUND:', detected, 'in row', r, '- selecting distributor:', displayName);
            bulkState.detectedDistributor = detected;
            bulkState.detectionSucceeded = true;
            selectDistributor(detected);
            bulkUpdateLoadButtonState();
            showStatus('Auto-detected distributor: ' + displayName, 'success');
            return detected;
        }
    }

    console.log('[BulkDetect] No distributor detected after scanning all', bulkState.fileRows.length, 'rows');
    bulkState.detectedDistributor = null;
    bulkState.detectionSucceeded = false;
    bulkUpdateLoadButtonState();
    return null;
}

// ========== BULK AUTO-DETECT HEADER ROW (Phase 9.2 Step 3) ==========

function bulkAutoDetectHeaderRow() {
    // Returns a Promise that resolves to the 0-based header row index

    var detected = state.currentDistributor; // already set by bulkDetectDistributor()

    console.log('[BulkAutoMap] Starting header row detection for distributor:', detected);

    // Step 1: Query Supabase for stored header_row
    return fetch(SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?distributor=eq.' + encodeURIComponent(detected) + '&select=header_row', {
        headers: {
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + SUPABASE_ANON_KEY
        }
    })
    .then(function(res) { return res.json(); })
    .then(function(data) {
        var storedRow = (data && data[0] && data[0].header_row != null) ? data[0].header_row : null;
        console.log('[BulkAutoMap] Supabase stored header_row for', detected, ':', storedRow);

        if (storedRow !== null && storedRow >= 1) {
            // Validate: check if that row has header-like content
            var rowIndex = storedRow - 1; // convert to 0-based
            if (rowIndex < bulkState.fileRows.length && bulkIsHeaderRow(rowIndex)) {
                console.log('[BulkAutoMap] Stored header row', storedRow, 'validated successfully');
                return rowIndex;
            }
            console.log('[BulkAutoMap] Stored header row', storedRow, 'failed validation, falling back to heuristic');
        }

        // Step 2: Heuristic scan
        return bulkHeuristicHeaderRowScan();
    })
    .catch(function(err) {
        console.warn('[BulkAutoMap] Supabase query failed, using heuristic:', err);
        return bulkHeuristicHeaderRowScan();
    });
}

function bulkIsHeaderRow(rowIndex) {
    var row = bulkState.fileRows[rowIndex];
    if (!row) return false;
    var score = bulkScoreHeaderRow(row);
    return score >= 2; // at least 2 keyword matches
}

function bulkScoreHeaderRow(row) {
    // All known header keywords (lowercase)
    var keywords = [
        // MPN
        'item number', 'mpn', 'part number', 'mfg part', 'manufacturer part', 'sku', 'part #', 'part no', 'mfr. part',
        // QTY
        'qty', 'quantity',
        // Price
        'price', 'reseller', 'cost', 'dealer price', 'our price', 'unit price', 'unit cost', 'customer price', 'contract price',
        // VPN
        'vpn', 'vendor part', 'ingram part', 'vendor name',
        // MSRP
        'msrp', 'list price', 'retail price', 'suggested retail',
        // Other common headers
        'description', 'availability', 'rebate', 'quote line', 'spa ref'
    ];

    var score = 0;
    var matched = [];
    for (var c = 0; c < row.length; c++) {
        var cellVal = String(row[c] || '').trim().toLowerCase();
        if (!cellVal) continue;
        for (var k = 0; k < keywords.length; k++) {
            if (cellVal.indexOf(keywords[k]) !== -1) {
                score++;
                matched.push(cellVal);
                break; // one match per cell is enough
            }
        }
    }
    console.log('[BulkAutoMap] Row scored', score, 'matches:', matched.join(', '));
    return score;
}

function bulkAutoDetectLastRow(headerRowIndex) {
    // Detect the last data row using column-consistency analysis.
    // Real data rows populate roughly the same columns. Summary/totals rows
    // leave significant gaps where data rows have values.
    var rows = bulkState.fileRows;
    if (!rows || rows.length === 0) return headerRowIndex;

    var mpnColSelect = document.getElementById('bulkColumnSelect');
    var mpnColIdx = (mpnColSelect && mpnColSelect.value !== '') ? parseInt(mpnColSelect.value) : -1;

    // Step 1: Build reference pattern from first 3 data rows after header.
    // Collect which column indices are populated across those rows (union).
    var referencePopulated = {};  // column index -> true
    var refRowCount = 0;
    var scanEnd = Math.min(headerRowIndex + 4, rows.length - 1);
    for (var r = headerRowIndex + 1; r <= scanEnd; r++) {
        var row = rows[r];
        if (!row) continue;
        var popCount = 0;
        for (var c = 0; c < row.length; c++) {
            if (String(row[c] || '').trim() !== '') popCount++;
        }
        if (popCount >= 5) {
            for (var c2 = 0; c2 < row.length; c2++) {
                if (String(row[c2] || '').trim() !== '') {
                    referencePopulated[c2] = true;
                }
            }
            refRowCount++;
        }
        if (refRowCount >= 3) break;
    }

    // Count reference columns
    var refCols = Object.keys(referencePopulated);
    var refSize = refCols.length;

    // Fallback if no reference rows found (very sparse file)
    if (refRowCount === 0) {
        for (var r2 = rows.length - 1; r2 > headerRowIndex; r2--) {
            var row2 = rows[r2];
            if (!row2) continue;
            var cnt = 0;
            for (var c3 = 0; c3 < row2.length; c3++) {
                if (String(row2[c3] || '').trim() !== '') cnt++;
            }
            if (cnt >= 3) return r2;
        }
        return headerRowIndex;
    }

    // Step 2: Scan backwards from bottom, test each candidate row
    var minThreshold = Math.max(3, Math.floor(refSize * 0.4));

    for (var r3 = rows.length - 1; r3 > headerRowIndex; r3--) {
        var row3 = rows[r3];
        if (!row3) continue;

        // Count populated cells in this row
        var populated = 0;
        for (var c4 = 0; c4 < row3.length; c4++) {
            if (String(row3[c4] || '').trim() !== '') populated++;
        }

        // Quick skip: too few cells populated
        if (populated < minThreshold) continue;

        // Column consistency: how many reference columns does this row leave blank?
        var blanksInRefCols = 0;
        for (var c5 = 0; c5 < refCols.length; c5++) {
            var colIdx = parseInt(refCols[c5]);
            var cellVal = (row3.length > colIdx) ? String(row3[colIdx] || '').trim() : '';
            if (cellVal === '') blanksInRefCols++;
        }

        var blankRatio = blanksInRefCols / refSize;

        // If row is missing >40% of columns that data rows populate → summary row, skip
        if (blankRatio > 0.40) {
            console.log('[BulkAutoMap] Skipping row ' + (r3 + 1) + ' as summary (blank ratio: ' + Math.round(blankRatio * 100) + '%, ' + blanksInRefCols + '/' + refSize + ' ref cols blank)');
            continue;
        }

        // MPN column gate: if MPN mapped and this row has no MPN, skip
        if (mpnColIdx >= 0) {
            var mpnVal = (row3.length > mpnColIdx) ? String(row3[mpnColIdx] || '').trim() : '';
            if (mpnVal === '') {
                console.log('[BulkAutoMap] Skipping row ' + (r3 + 1) + ' — no MPN value');
                continue;
            }
        }

        console.log('[BulkAutoMap] Last data row detected: ' + (r3 + 1) + ' (blank ratio: ' + Math.round(blankRatio * 100) + '%)');
        return r3;
    }

    // No data rows found
    return headerRowIndex;
}

// ========== BULK COLUMN MAPPING RULES FETCH (Phase 9.2 Step 4) ==========

function bulkFetchMappingRules() {
    // Fetch both distributor-specific and universal rules from Supabase
    // Returns a Promise resolving to { mpn: [...], qty: [...], price: [...], vpn: [...], msrp: [...] }
    var distributor = state.currentDistributor;
    var dbDistributorName = distributor === 'adi' ? 'adiglobal' : distributor;

    console.log('[BulkAutoMap] Fetching mapping rules for distributor:', dbDistributorName);

    // Query both the distributor row and universal row in one request
    var url = SUPABASE_URL + '/rest/v1/bulk_column_mapping_rules?distributor=in.(' +
        encodeURIComponent(dbDistributorName) + ',universal)&select=distributor,mpn,qty,price,vpn,msrp';

    return fetch(url, {
        headers: {
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + SUPABASE_ANON_KEY
        }
    })
    .then(function(res) { return res.json(); })
    .then(function(rows) {
        // Separate distributor-specific and universal rows
        var distRow = null;
        var univRow = null;
        for (var i = 0; i < rows.length; i++) {
            if (rows[i].distributor === dbDistributorName) distRow = rows[i];
            if (rows[i].distributor === 'universal') univRow = rows[i];
        }

        // Per-field fallback: use distributor keywords if present, otherwise universal (never merge both)
        var fields = ['mpn', 'qty', 'price', 'vpn', 'msrp'];
        var merged = {};
        for (var f = 0; f < fields.length; f++) {
            var field = fields[f];
            var keywords = [];
            if (distRow && distRow[field]) {
                // Distributor has keywords for this field — use ONLY those
                keywords = distRow[field].split(',').map(function(k) { return k.trim().toLowerCase(); }).filter(Boolean);
            } else if (univRow && univRow[field]) {
                // Distributor field empty — fall back to universal keywords
                keywords = univRow[field].split(',').map(function(k) { return k.trim().toLowerCase(); }).filter(Boolean);
            }
            console.log('[BulkAutoMap] Using ' + (distRow && distRow[field] ? 'distributor' : 'universal') + ' keywords for ' + field + ':', keywords);
            merged[field] = keywords;
        }

        console.log('[BulkAutoMap] Merged mapping rules:', merged);
        return merged;
    })
    .catch(function(err) {
        console.warn('[BulkAutoMap] Failed to fetch mapping rules, using hardcoded defaults:', err);
        // Return hardcoded defaults as fallback
        return {
            mpn: ['item number', 'mpn', 'part number', 'mfg part', 'manufacturer part', 'mfr part', 'mfr.', 'sku', 'part #', 'part no'],
            qty: ['qty', 'quantity'],
            price: ['reseller price', 'reseller', 'dealer price', 'our price', 'unit price', 'unit cost', 'customer price', 'contract price', 'wholesale price', 'net price'],
            vpn: ['vpn', 'vendor part', 'ingram part'],
            msrp: ['msrp', 'list price', 'list', 'retail price', 'suggested retail']
        };
    });
}

function bulkHeuristicHeaderRowScan() {
    console.log('[BulkAutoMap] Running heuristic header row scan');
    var bestRow = 0; // default to first row (0-based)
    var bestScore = 0;
    var maxScan = Math.min(30, bulkState.fileRows.length);

    for (var r = 0; r < maxScan; r++) {
        var row = bulkState.fileRows[r];
        if (!row) continue;
        var score = bulkScoreHeaderRow(row);
        if (score > bestScore) {
            bestScore = score;
            bestRow = r;
        }
    }

    if (bestScore >= 2) {
        console.log('[BulkAutoMap] Heuristic found header at row', bestRow + 1, '(0-based:', bestRow, ') with score', bestScore);
        return bestRow;
    }

    console.log('[BulkAutoMap] Heuristic found no strong header match, defaulting to row 1');
    return 0; // default to first row
}

// =====================================================
// DISTRIBUTOR DROPDOWN (header, 2026-11-30)
// Universal Search is a plain button; every other distributor is a .tab-btn
// inside #distDropdownMenu. selectDistributor() and the rest of the code still
// toggle .active on those buttons; this only opens/closes the menu and mirrors
// the active distributor onto the dropdown's label.
// =====================================================
function toggleDistMenu(event) {
    if (event) event.stopPropagation();
    const dd = document.getElementById('distDropdown');
    if (!dd) return;
    const open = !dd.classList.contains('open');
    dd.classList.toggle('open', open);
    const toggle = document.getElementById('distDropdownToggle');
    if (toggle) toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
}

function closeDistMenu() {
    const dd = document.getElementById('distDropdown');
    if (!dd || !dd.classList.contains('open')) return;
    dd.classList.remove('open');
    const toggle = document.getElementById('distDropdownToggle');
    if (toggle) toggle.setAttribute('aria-expanded', 'false');
}

function updateDistDropdownLabel() {
    const menu = document.getElementById('distDropdownMenu');
    const label = document.getElementById('distDropdownLabel');
    const toggle = document.getElementById('distDropdownToggle');
    if (!menu || !label || !toggle) return;
    const active = menu.querySelector('.tab-btn.active');
    if (active) {
        label.innerHTML = active.innerHTML;
        toggle.classList.add('active');
    } else {
        label.textContent = 'Distributors';
        toggle.classList.remove('active');
    }
}

(function initDistDropdown() {
    const setup = () => {
        const menu = document.getElementById('distDropdownMenu');
        if (!menu) return;
        // Picking a distributor closes the menu
        menu.addEventListener('click', (e) => {
            if (e.target.closest('.tab-btn')) closeDistMenu();
        });
        // Click anywhere else / Escape closes it
        document.addEventListener('click', (e) => {
            if (!e.target.closest('#distDropdown')) closeDistMenu();
        });
        document.addEventListener('keydown', (e) => {
            if (e.key === 'Escape') closeDistMenu();
        });
        // Keep the label in sync whenever any code changes the active tab
        new MutationObserver(updateDistDropdownLabel)
            .observe(menu, { subtree: true, attributes: true, attributeFilter: ['class'] });
        updateDistDropdownLabel();
    };
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', setup);
    } else {
        setup();
    }
})();
