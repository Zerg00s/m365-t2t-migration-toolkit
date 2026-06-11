(function() {
    'use strict';

    // =============================================================================
    // CONFIGURATION
    // =============================================================================

    var CONFIG = {
        csvFileName: 'migration-data.csv',
        csvLibrary: 'SiteAssets',
        bannerId: 'sp-migration-banner',
        dropletId: 'sp-migration-droplet',
        bannerTitle: 'IMPORTANT: Content Migration Notice',
        bannerSubtitle: 'Some or all content from this site has been moved to SharePoint Online. Please update your bookmarks.',
        dropletTooltip: 'Migration information available',

        // Expiration date - banner will stop showing after this date
        // Default is 2099 (essentially no expiration)
        expirationYear: 2099,   // e.g., 2025
        expirationMonth: 12,    // 1-12 (January = 1, December = 12)
        expirationDay: 31       // 1-31
    };

    // =============================================================================
    // EXPIRATION CHECK
    // =============================================================================

    function isBannerExpired() {
        // If all values are 0, banner never expires
        if (CONFIG.expirationYear === 0 && CONFIG.expirationMonth === 0 && CONFIG.expirationDay === 0) {
            return false;
        }

        var now = new Date();
        var expiration = new Date(CONFIG.expirationYear, CONFIG.expirationMonth - 1, CONFIG.expirationDay, 23, 59, 59);

        return now > expiration;
    }

    // Exit early if banner has expired
    if (isBannerExpired()) {
        console.log('Migration Banner: Expired, not showing');
        return;
    }

    // =============================================================================
    // EARLY EXIT CHECKS
    // =============================================================================

    // Check if we should show the banner at all
    function shouldShowBanner() {
        var url = window.location.href.toLowerCase();
        var pathname = window.location.pathname.toLowerCase();

        // Skip dialog pages (?IsDlg=1)
        if (url.indexOf('isdlg=1') !== -1) {
            console.log('Migration Banner: Skipping dialog page');
            return false;
        }

        // Skip system pages
        var systemPaths = ['/_layouts/', '/_catalogs/', '/_vti_bin/', '/_api/'];
        for (var i = 0; i < systemPaths.length; i++) {
            if (pathname.indexOf(systemPaths[i]) !== -1) {
                console.log('Migration Banner: Skipping system page');
                return false;
            }
        }

        return true;
    }

    // Exit early if on system page
    if (!shouldShowBanner()) {
        return;
    }

    // =============================================================================
    // SHAREPOINT CONTEXT
    // =============================================================================

    // Get site info from _spPageContextInfo (available on all SP pages)
    function getSiteContext() {
        if (typeof _spPageContextInfo === 'undefined') {
            console.warn('Migration Banner: _spPageContextInfo not available');
            return null;
        }

        return {
            webAbsoluteUrl: _spPageContextInfo.webAbsoluteUrl,
            webServerRelativeUrl: _spPageContextInfo.webServerRelativeUrl,
            siteAbsoluteUrl: _spPageContextInfo.siteAbsoluteUrl || _spPageContextInfo.webAbsoluteUrl,
            webTitle: _spPageContextInfo.webTitle || 'This site'
        };
    }

    // =============================================================================
    // LOCAL STORAGE (Per-Site, not per-page)
    // =============================================================================

    function getStorageKey(siteContext) {
        // Use the web server relative URL as the key - this is per-subsite, not per-page
        var siteKey = siteContext.webServerRelativeUrl.replace(/\//g, '_');
        return 'sp-migration-banner-' + siteKey;
    }

    function getStoredState(storageKey) {
        try {
            var stored = localStorage.getItem(storageKey);
            return stored ? JSON.parse(stored) : { isMinimized: false };
        } catch (e) {
            return { isMinimized: false };
        }
    }

    function setStoredState(storageKey, state) {
        try {
            localStorage.setItem(storageKey, JSON.stringify(state));
        } catch (e) {
            console.warn('Migration Banner: Could not save state to localStorage');
        }
    }

    // =============================================================================
    // CSV PARSING (Handles quoted fields properly)
    // =============================================================================

    function parseCSV(csvText) {
        var lines = csvText.trim().split('\n');
        if (lines.length < 2) {
            return [];
        }

        var headers = parseCSVLine(lines[0]);
        var data = [];

        for (var i = 1; i < lines.length; i++) {
            var line = lines[i].trim();
            if (line === '') continue;

            var values = parseCSVLine(line);
            var row = {};

            for (var j = 0; j < headers.length; j++) {
                row[headers[j]] = values[j] || '';
            }

            data.push(row);
        }

        return data;
    }

    function parseCSVLine(line) {
        var result = [];
        var current = '';
        var inQuotes = false;

        for (var i = 0; i < line.length; i++) {
            var char = line[i];
            var nextChar = line[i + 1];

            if (inQuotes) {
                if (char === '"' && nextChar === '"') {
                    // Escaped quote
                    current += '"';
                    i++;
                } else if (char === '"') {
                    // End of quoted field
                    inQuotes = false;
                } else {
                    current += char;
                }
            } else {
                if (char === '"') {
                    // Start of quoted field
                    inQuotes = true;
                } else if (char === ',') {
                    // End of field
                    result.push(current.trim());
                    current = '';
                } else {
                    current += char;
                }
            }
        }

        // Don't forget the last field
        result.push(current.trim());

        return result;
    }

    // =============================================================================
    // DATA FETCHING
    // =============================================================================

    function fetchCSVData(siteContext) {
        var csvUrl = siteContext.webAbsoluteUrl + '/' + CONFIG.csvLibrary + '/' + CONFIG.csvFileName;

        return fetch(csvUrl, {
            headers: { 'Accept': 'text/csv,text/plain,*/*' },
            credentials: 'same-origin'
        })
        .then(function(response) {
            if (!response.ok) {
                throw new Error('Failed to fetch CSV: ' + response.status);
            }
            return response.text();
        })
        .then(function(csvText) {
            return parseCSV(csvText);
        });
    }

    // =============================================================================
    // URL HELPERS
    // =============================================================================

    function decodeDisplayUrl(url) {
        // Decode URL-encoded characters for display
        try {
            return decodeURIComponent(url);
        } catch (e) {
            return url.replace(/%20/g, ' ');
        }
    }

    function encodeUrlForHref(url) {
        // Ensure the URL is properly encoded for href
        // First decode it (in case it's already encoded), then encode spaces
        try {
            var decoded = decodeURIComponent(url);
            // Re-encode only the path part, preserving the structure
            return decoded.replace(/ /g, '%20');
        } catch (e) {
            // If decoding fails, just ensure spaces are encoded
            return url.replace(/ /g, '%20');
        }
    }

    // =============================================================================
    // TABLE GENERATION
    // =============================================================================

    function createTableHTML(data) {
        var html = '<table class="migration-table">' +
            '<thead><tr>' +
            '<th>Current Location</th>' +
            '<th>New Location</th>' +
            '</tr></thead><tbody>';

        for (var i = 0; i < data.length; i++) {
            var row = data[i];

            // Source: use SourceList display name, link to SourceListURL
            var sourceDisplay = row.SourceList || 'Unknown';
            var sourceUrl = encodeUrlForHref(row.SourceListURL || '#');

            // Destination: use DestList display name
            // If DestPath exists, append it to the URL and show it in display
            var destDisplay = row.DestList || 'Unknown';
            var destBaseUrl = row.DestListURL || '#';
            var destPath = row.DestPath ? row.DestPath.trim() : '';

            // Build full destination URL including subfolder
            var destUrl = destBaseUrl;
            if (destPath !== '') {
                // Ensure no double slashes
                if (!destBaseUrl.endsWith('/')) {
                    destUrl = destBaseUrl + '/' + destPath;
                } else {
                    destUrl = destBaseUrl + destPath;
                }
            }
            destUrl = encodeUrlForHref(destUrl);

            // Build destination display text
            var destDisplayFull = destDisplay;
            if (destPath !== '') {
                destDisplayFull += ' <span class="dest-subfolder">/ ' + destPath + '</span>';
            }

            html += '<tr>' +
                '<td><a href="' + sourceUrl + '" class="source-link" title="' + decodeDisplayUrl(sourceUrl) + '">' +
                    '<span>' + escapeHtml(sourceDisplay) + '</span></a></td>' +
                '<td><a href="' + destUrl + '" class="target-link" target="_blank" title="' + decodeDisplayUrl(destUrl) + '">' +
                    '<span>' + destDisplayFull + '</span></a></td>' +
                '</tr>';
        }

        html += '</tbody></table>';
        return html;
    }

    function escapeHtml(text) {
        var div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }

    // =============================================================================
    // STYLES
    // =============================================================================

    var STYLES = '\
        #sp-migration-banner {\
            position: fixed;\
            top: 0;\
            left: 0;\
            right: 0;\
            background: linear-gradient(135deg, #3A72A8 0%, #2D5A85 100%);\
            border-bottom: 3px solid #245070;\
            box-shadow: 0 4px 20px rgba(58, 114, 168, 0.3);\
            z-index: 9999;\
            font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;\
            animation: bannerSlideDown 0.5s ease-out;\
            max-height: 80vh;\
            overflow: hidden;\
        }\
        #sp-migration-banner.hidden { display: none; }\
        #sp-migration-banner.minimizing {\
            animation: bannerMinimize 0.5s ease-in forwards;\
        }\
        @keyframes bannerSlideDown {\
            from { transform: translateY(-100%); }\
            to { transform: translateY(0); }\
        }\
        @keyframes bannerMinimize {\
            0% { transform: scale(1); opacity: 1; }\
            100% { transform: scale(0.1) translateX(100%) translateY(-50%); opacity: 0; }\
        }\
        .banner-container {\
            padding: 15px 20px 25px 20px;\
            position: relative;\
            display: flex;\
            justify-content: center;\
        }\
        .banner-content-wrapper {\
            width: 100%;\
            max-width: 900px;\
        }\
        .banner-header {\
            display: flex;\
            justify-content: space-between;\
            align-items: flex-start;\
            margin-bottom: 15px;\
            color: white;\
        }\
        .alert-icon-wrapper {\
            display: flex;\
            align-items: flex-start;\
            gap: 15px;\
        }\
        .alert-icon {\
            background: rgba(255, 255, 255, 0.2);\
            border-radius: 50%;\
            width: 40px;\
            height: 40px;\
            min-width: 40px;\
            display: flex;\
            align-items: center;\
            justify-content: center;\
            animation: iconPulse 2s infinite;\
            position: relative;\
        }\
        .alert-icon::before {\
            content: "\\26A0";\
            font-size: 24px;\
            color: #fff;\
            position: relative;\
            top: -3px;\
        }\
        @keyframes iconPulse {\
            0%, 100% { box-shadow: 0 0 0 0 rgba(255,255,255,0.4); }\
            50% { box-shadow: 0 0 0 10px rgba(255,255,255,0); }\
        }\
        .banner-content { flex: 1; }\
        .banner-title {\
            font-size: 18px;\
            font-weight: 700;\
            text-transform: uppercase;\
            letter-spacing: 0.5px;\
            margin-bottom: 5px;\
        }\
        .banner-subtitle {\
            font-size: 14px;\
            opacity: 0.95;\
            line-height: 1.4;\
        }\
        .close-button {\
            background: rgba(255,255,255,0.2);\
            border: 2px solid rgba(255,255,255,0.5);\
            color: white;\
            border-radius: 50%;\
            width: 32px;\
            height: 32px;\
            min-width: 32px;\
            min-height: 32px;\
            cursor: pointer;\
            font-size: 16px;\
            display: flex;\
            align-items: center;\
            justify-content: center;\
            transition: background 0.2s ease;\
            margin-left: 15px;\
            padding: 0;\
            line-height: 1;\
        }\
        .close-button:hover {\
            background: rgba(255,255,255,0.4);\
        }\
        .table-wrapper {\
            background: white;\
            border-radius: 8px;\
            overflow: hidden;\
            box-shadow: inset 0 2px 10px rgba(0,0,0,0.1);\
            max-height: 400px;\
            overflow-y: auto;\
            border: 2px solid rgba(58,114,168,0.2);\
        }\
        .migration-table {\
            width: 100%;\
            border-collapse: collapse;\
        }\
        .migration-table thead {\
            background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);\
            position: sticky;\
            top: 0;\
            z-index: 10;\
        }\
        .migration-table th {\
            padding: 10px 20px 10px 12px;\
            text-align: left;\
            font-weight: 700;\
            color: #212529;\
            font-size: 13px;\
            text-transform: uppercase;\
            border-bottom: 2px solid #3A72A8;\
            white-space: nowrap;\
        }\
        .migration-table td {\
            padding: 8px 20px 8px 12px;\
            border-bottom: 1px solid #f0f0f0;\
            font-size: 14px;\
            color: #333;\
            white-space: nowrap;\
        }\
        .migration-table tbody tr:hover { background-color: #f0f6fa; }\
        .migration-table tbody tr:last-child td { border-bottom: none; }\
        .source-link, .target-link {\
            color: #0078d4;\
            text-decoration: none !important;\
            display: inline-flex;\
            align-items: center;\
            gap: 5px;\
            font-weight: 500;\
        }\
        .source-link:hover, .target-link:hover {\
            color: #106ebe;\
            text-decoration: none !important;\
        }\
        .source-link *, .target-link * {\
            text-decoration: none !important;\
        }\
        .source-link::before { content: "\\1F4C1"; font-size: 16px; }\
        .target-link::before { content: "\\1F310"; font-size: 16px; }\
        .dest-subfolder {\
            color: #666;\
            font-style: italic;\
            font-size: 12px;\
        }\
        .loading-message {\
            color: white;\
            text-align: center;\
            padding: 20px;\
            font-size: 16px;\
        }\
        .error-message {\
            background: #245070;\
            color: white;\
            padding: 10px;\
            border-radius: 5px;\
            margin-top: 10px;\
        }\
        #sp-migration-droplet {\
            position: fixed;\
            bottom: 30px;\
            right: 30px;\
            width: 60px;\
            height: 60px;\
            background: linear-gradient(135deg, #3A72A8 0%, #2D5A85 100%);\
            border-radius: 50%;\
            box-shadow: 0 4px 15px rgba(58,114,168,0.4);\
            cursor: pointer;\
            z-index: 9998;\
            display: flex;\
            align-items: center;\
            justify-content: center;\
            transition: all 0.3s ease;\
            animation: dropletAppear 0.5s ease-out, dropletPulse 2s infinite;\
            border: 2px solid #fff;\
        }\
        @keyframes dropletAppear {\
            from { transform: scale(0); opacity: 0; }\
            to { transform: scale(1); opacity: 1; }\
        }\
        @keyframes dropletPulse {\
            0%, 100% { box-shadow: 0 4px 15px rgba(58,114,168,0.4); }\
            50% { box-shadow: 0 4px 25px rgba(58,114,168,0.8); }\
        }\
        #sp-migration-droplet:hover {\
            transform: scale(1.1);\
            box-shadow: 0 6px 20px rgba(58,114,168,0.6);\
        }\
        #sp-migration-droplet::before {\
            content: "\\26A0";\
            font-size: 26px;\
            color: white;\
            position: relative;\
            top: -2px;\
        }\
        #sp-migration-droplet::after {\
            content: attr(title);\
            position: absolute;\
            bottom: 100%;\
            right: 0;\
            background: rgba(0,0,0,0.9);\
            color: white;\
            padding: 8px 12px;\
            border-radius: 5px;\
            font-size: 12px;\
            white-space: nowrap;\
            opacity: 0;\
            pointer-events: none;\
            transition: opacity 0.3s ease;\
            margin-bottom: 10px;\
        }\
        #sp-migration-droplet:hover::after { opacity: 1; }\
        @media (max-width: 768px) {\
            .banner-title { font-size: 16px; }\
            .migration-table th, .migration-table td { padding: 8px 10px; font-size: 12px; }\
            #sp-migration-droplet { width: 50px; height: 50px; bottom: 20px; right: 20px; }\
            #sp-migration-droplet::before { font-size: 24px; }\
        }\
    ';

    function loadStyles() {
        if (document.getElementById('sp-migration-styles')) return;

        var style = document.createElement('style');
        style.id = 'sp-migration-styles';
        style.textContent = STYLES;
        document.head.appendChild(style);
    }

    // =============================================================================
    // BANNER & DROPLET UI
    // =============================================================================

    var globalContext = null;
    var globalStorageKey = null;
    var globalData = null;

    function createBanner(data) {
        var existing = document.getElementById(CONFIG.bannerId);
        if (existing) existing.remove();

        loadStyles();

        // Build subtitle with site info
        var siteInfo = globalContext ?
            '<strong>' + escapeHtml(globalContext.webTitle) + '</strong> (' + escapeHtml(globalContext.webAbsoluteUrl) + ')' :
            'this site';
        var subtitle = 'Some or all content from ' + siteInfo + ' has been moved to SharePoint Online. Please update your bookmarks.';

        var banner = document.createElement('div');
        banner.id = CONFIG.bannerId;
        banner.innerHTML = '\
            <div class="banner-container">\
                <div class="banner-content-wrapper">\
                    <div class="banner-header">\
                        <div class="alert-icon-wrapper">\
                            <div class="alert-icon"></div>\
                            <div class="banner-content">\
                                <div class="banner-title">' + CONFIG.bannerTitle + '</div>\
                                <div class="banner-subtitle">' + subtitle + '</div>\
                            </div>\
                        </div>\
                        <button class="close-button" title="Minimize">&#x2715;</button>\
                    </div>\
                    <div class="table-wrapper">' + createTableHTML(data) + '</div>\
                </div>\
            </div>';

        document.body.insertBefore(banner, document.body.firstChild);

        // Close button handler
        banner.querySelector('.close-button').addEventListener('click', function() {
            hideBanner();
        });
    }

    function createDroplet() {
        var existing = document.getElementById(CONFIG.dropletId);
        if (existing) existing.remove();

        loadStyles();

        var droplet = document.createElement('div');
        droplet.id = CONFIG.dropletId;
        droplet.title = CONFIG.dropletTooltip;
        document.body.appendChild(droplet);

        droplet.addEventListener('click', function() {
            showBanner();
        });
    }

    function hideBanner() {
        var banner = document.getElementById(CONFIG.bannerId);
        if (banner) {
            banner.classList.add('minimizing');
            setTimeout(function() {
                banner.classList.add('hidden');
                banner.classList.remove('minimizing');
                createDroplet();
                setStoredState(globalStorageKey, { isMinimized: true });
            }, 500);
        }
    }

    function showBanner() {
        var droplet = document.getElementById(CONFIG.dropletId);
        if (droplet) droplet.remove();

        setStoredState(globalStorageKey, { isMinimized: false });

        var existing = document.getElementById(CONFIG.bannerId);
        if (existing) {
            existing.classList.remove('hidden');
            existing.style.animation = 'bannerSlideDown 0.5s ease-out';
        } else if (globalData) {
            createBanner(globalData);
        }
    }

    // =============================================================================
    // INITIALIZATION
    // =============================================================================

    function initialize() {
        globalContext = getSiteContext();
        if (!globalContext) {
            console.warn('Migration Banner: Could not get site context');
            return;
        }

        globalStorageKey = getStorageKey(globalContext);
        console.log('Migration Banner: Initializing for site', globalContext.webServerRelativeUrl);

        // Fetch CSV data
        fetchCSVData(globalContext)
            .then(function(data) {
                if (!data || data.length === 0) {
                    console.log('Migration Banner: No mapping data found');
                    return;
                }

                globalData = data;
                console.log('Migration Banner: Loaded', data.length, 'mappings');

                // Check stored state
                var state = getStoredState(globalStorageKey);

                if (state.isMinimized) {
                    createDroplet();
                } else {
                    createBanner(data);
                }
            })
            .catch(function(error) {
                console.warn('Migration Banner: Could not load data -', error.message);
            });
    }

    // Wait for DOM and SP context
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initialize);
    } else {
        // Small delay to ensure _spPageContextInfo is available
        setTimeout(initialize, 100);
    }

})();
