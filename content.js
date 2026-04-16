(() => {
  // Parse site URL and list name from current page URL
  // e.g. https://tenant.sharepoint.com/sites/MySite/Lists/MyList/AllItems.aspx
//   const parseSharePointUrl = () => {
//     const match = window.location.pathname.match(/^(\/sites\/[^/]+)\/Lists\/([^/]+)/);
//     if (!match) return null;
//     return {
//       siteRelUrl: match[1],
//       listName: decodeURIComponent(match[2])
//     };
//   };


const createTooltip = () => {
  const tooltip = document.createElement('div');
  tooltip.className = 'sp-field-tooltip';
  tooltip.innerHTML = `
    <div class="label">Internal Name</div>
    <div class="tooltip-row">
      <div class="value"></div>
      <div class="copy-icon" title="Copy">⎘</div>
    </div>
  `;
  document.body.appendChild(tooltip);

  tooltip.querySelector('.copy-icon').addEventListener('click', () => {
    const internalName = tooltip.querySelector('.value').textContent;
    navigator.clipboard.writeText(internalName);
    tooltip.querySelector('.copy-icon').textContent = '✓';
    setTimeout(() => {
      tooltip.querySelector('.copy-icon').textContent = '⎘';
    }, 1000);
  });

  return tooltip;
};

    const parseSharePointUrl = () => {
    // Standard list: /sites/MySite/Lists/MyList/...
    const listMatch = window.location.pathname.match(/^(\/sites\/[^/]+)\/Lists\/([^/]+)/);
    if (listMatch) {
        return { siteRelUrl: listMatch[1], listName: decodeURIComponent(listMatch[2]) };
    }

    // SitePages: /sites/MySite/SitePages/...
    const sitePagesMatch = window.location.pathname.match(/^(\/sites\/[^/]+)\/SitePages/);
    console.log("Sitepages match", sitePagesMatch);
    if (sitePagesMatch) {
        return { siteRelUrl: sitePagesMatch[1], listName: 'Site Pages' };
    }

    return null;
    };

  // Fetch fields from SharePoint REST API using current session cookies
  const fetchFields = async (siteRelUrl, listName) => {
    const apiUrl = `${window.location.origin}${siteRelUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/fields?$select=Title,InternalName,Hidden&$filter=Hidden eq false`;
    const response = await fetch(apiUrl, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });
    if (!response.ok) throw new Error(`API error ${response.status}`);
    const data = await response.json();
    return data.value;
  };

  // Build a map of display name -> internal name
  const buildFieldMap = (fields) => {
    const map = {};
    fields.forEach(f => { map[f.Title] = f.InternalName; });
    return map;
  };

  // Create and inject tooltip styles
  const injectStyles = () => {
    if (document.getElementById('sp-field-inspector-styles')) return;
    const style = document.createElement('style');
    style.id = 'sp-field-inspector-styles';
    style.textContent = `
      .sp-field-tooltip {
        position: fixed;
        background: #1a1a2e;
        color: #e0e0ff;
        font-family: 'Consolas', 'Courier New', monospace;
        font-size: 12px;
        padding: 6px 10px;
        border-radius: 4px;
        border-left: 3px solid #7c6af7;
        pointer-events: none;
        z-index: 99999;
        white-space: nowrap;
        box-shadow: 0 4px 12px rgba(0,0,0,0.4);
        opacity: 0;
        transition: opacity 0.15s ease;
      }
      .sp-field-tooltip.visible {
        opacity: 1;
      }
      .sp-field-tooltip .label {
        color: #7c6af7;
        font-size: 10px;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-bottom: 2px;
      }
        .sp-field-tooltip .tooltip-row {
        display: flex;
        align-items: center;
        gap: 8px;
        }
        .sp-field-tooltip .copy-icon {
        cursor: pointer;
        color: #7c6af7;
        font-size: 14px;
        line-height: 1;
        pointer-events: all;
        }
        .sp-field-tooltip .copy-icon:hover {
        color: #fff;
}
    `;
    document.head.appendChild(style);
  };

  // Attach hover listeners to column headers
  const attachListeners = (fieldMap, tooltip) => {
    let hideTimeout;
    
    const updateHeaders = () => {
      const headers = document.querySelectorAll('div[role="columnheader"]');
      headers.forEach(header => {
        if (header.dataset.spInspectorAttached) return;
        header.dataset.spInspectorAttached = 'true';

        header.addEventListener('mouseenter', (e) => {

            clearTimeout(hideTimeout);

            header.dataset.originalTitle = header.getAttribute('title');
            header.removeAttribute('title');

          const displayName = header.textContent?.trim();
          const internalName = fieldMap[displayName];
          if (!internalName) return;

          tooltip.querySelector('.value').textContent = internalName;
          tooltip.classList.add('visible');
          positionTooltip(header, tooltip);


        });


    header.addEventListener('mouseleave', () => {
    hideTimeout = setTimeout(() => {
    tooltip.classList.remove('visible');
  }, 2500);
  if (header.dataset.originalTitle) {
    header.setAttribute('title', header.dataset.originalTitle);
  }
});
      });
    };

    // Run immediately and observe DOM changes (SharePoint renders dynamically)
    updateHeaders();
    const observer = new MutationObserver(updateHeaders);
    observer.observe(document.body, { childList: true, subtree: true });
    };

const positionTooltip = (header, tooltip) => {
  const rect = header.getBoundingClientRect();
  tooltip.style.left = `${rect.left}px`;
//   tooltip.style.top = `${rect.bottom - 26}px`;
  tooltip.style.top = `${rect.top - tooltip.offsetHeight - 6}px`;
};

  // Main init
  const init = async () => {
    console.log('extension init', 'INIT');
    const parsed = parseSharePointUrl();
    if (!parsed) return;

    try {
      injectStyles();
      const tooltip = createTooltip();
      const fields = await fetchFields(parsed.siteRelUrl, parsed.listName);
      const fieldMap = buildFieldMap(fields);
      attachListeners(fieldMap, tooltip);
      console.log('[SP Field Inspector] Loaded', Object.keys(fieldMap).length, 'fields for', parsed.listName);
    } catch (err) {
      console.warn('[SP Field Inspector] Failed to load fields:', err);
    }
  };

  init();
})();