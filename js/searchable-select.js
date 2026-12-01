/**
 * Zero-Dependency Searchable Dropdown (Combobox) Enhancer.
 *
 * Upgrades standard <select> elements (Jira Project, Fix Version, Program/Project, Application)
 * into searchable autocomplete dropdowns with highlighted suggestions, keyboard navigation,
 * and automatic syncing via MutationObserver whenever options or disabled state change.
 */

window.SearchableSelect = (function () {
  const TARGET_SELECT_IDS = [
    'jiraProjectSelect',
    'fixVersionSelect',
    'programProjectSelect',
    'applicationFilterSelect'
  ];

  const MAX_VISIBLE_ITEMS = 80;

  function escapeHtml(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function highlightMatch(label, tokens) {
    let safe = escapeHtml(label);
    if (!tokens.length) return safe;
    const pattern = tokens
      .map(t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
      .filter(Boolean)
      .join('|');
    if (!pattern) return safe;
    return safe.replace(new RegExp(`(${pattern})`, 'gi'), '<mark>$1</mark>');
  }

  function enhanceSelect(selectEl) {
    if (!selectEl || selectEl.dataset.searchableEnhanced === '1') return;
    selectEl.dataset.searchableEnhanced = '1';

    const wrapper = document.createElement('div');
    wrapper.className = 'ss-wrap';

    const inputRow = document.createElement('div');
    inputRow.className = 'ss-input-row';

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'ss-input';
    input.autocomplete = 'off';
    input.setAttribute('role', 'combobox');
    input.setAttribute('aria-expanded', 'false');

    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.className = 'ss-clear hidden';
    clearBtn.textContent = '✕';
    clearBtn.title = 'Clear selection';

    const caret = document.createElement('span');
    caret.className = 'ss-caret';
    caret.textContent = '▾';

    const menu = document.createElement('div');
    menu.className = 'ss-menu hidden';
    menu.setAttribute('role', 'listbox');

    inputRow.appendChild(input);
    inputRow.appendChild(clearBtn);
    inputRow.appendChild(caret);
    wrapper.appendChild(inputRow);
    wrapper.appendChild(menu);

    selectEl.parentNode.insertBefore(wrapper, selectEl.nextSibling);
    selectEl.classList.add('ss-native-hidden');

    let isOpen = false;
    let activeIdx = -1;
    let filteredOptions = [];

    function getOptions() {
      return Array.from(selectEl.options).map(opt => ({
        value: opt.value,
        label: opt.textContent.trim(),
        disabled: opt.disabled
      }));
    }

    function syncFromNative() {
      const selected = selectEl.selectedOptions[0];
      const opts = getOptions();
      const firstLabel = opts[0]?.label || 'Type to search...';

      input.disabled = selectEl.disabled;
      input.classList.toggle('invalid', selectEl.classList.contains('invalid'));
      input.placeholder = selectEl.disabled ? firstLabel : `Search (${opts.length}) — ${firstLabel}`;

      if (!isOpen) {
        input.value = selected && selected.value !== '' ? selected.label : '';
      }

      const hasDefaultEmpty = opts.some(o => o.value === '' || o.value === '-1');
      const canClear = !selectEl.disabled && selected && selected.value !== '' && selected.value !== '-1' && hasDefaultEmpty;
      clearBtn.classList.toggle('hidden', !canClear);
    }

    function closeMenu(restoreText = true) {
      isOpen = false;
      activeIdx = -1;
      menu.classList.add('hidden');
      input.setAttribute('aria-expanded', 'false');
      if (restoreText) syncFromNative();
    }

    function selectValue(val) {
      const changed = selectEl.value !== val;
      selectEl.value = val;
      closeMenu(true);
      if (changed) {
        selectEl.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }

    function renderMenu(query) {
      const allOpts = getOptions();
      const q = String(query || '').trim().toLowerCase();
      const tokens = q ? q.split(/\s+/).filter(Boolean) : [];

      filteredOptions = allOpts.filter(o => {
        if (!tokens.length) return true;
        const hay = o.label.toLowerCase();
        return tokens.every(t => hay.includes(t));
      });

      const slice = filteredOptions.slice(0, MAX_VISIBLE_ITEMS);
      const currentVal = selectEl.value;

      if (slice.length === 0) {
        menu.innerHTML = '<div class="ss-empty">No matching options found</div>';
        activeIdx = -1;
        return;
      }

      const rowsHtml = slice
        .map((opt, idx) => {
          const isSel = opt.value === currentVal;
          const isAct = idx === activeIdx;
          return `<div class="ss-item${isSel ? ' selected' : ''}${isAct ? ' active' : ''}" data-idx="${idx}" role="option">${highlightMatch(opt.label, tokens)}</div>`;
        })
        .join('');

      const extraNote =
        filteredOptions.length > MAX_VISIBLE_ITEMS
          ? `<div class="ss-more">Showing ${MAX_VISIBLE_ITEMS} of ${filteredOptions.length} matches — keep typing to narrow</div>`
          : '';

      menu.innerHTML = rowsHtml + extraNote;
    }

    function openMenu(initialQuery = '') {
      if (selectEl.disabled) return;
      isOpen = true;
      activeIdx = -1;
      input.setAttribute('aria-expanded', 'true');
      renderMenu(initialQuery);
      menu.classList.remove('hidden');
    }

    function highlightActiveItem() {
      const items = menu.querySelectorAll('.ss-item');
      items.forEach((el, idx) => {
        el.classList.toggle('active', idx === activeIdx);
        if (idx === activeIdx) el.scrollIntoView({ block: 'nearest' });
      });
    }

    input.addEventListener('focus', () => {
      input.select();
      openMenu('');
    });

    input.addEventListener('click', () => {
      if (!isOpen) openMenu('');
    });

    input.addEventListener('input', () => {
      if (!isOpen) openMenu(input.value);
      else {
        activeIdx = 0;
        renderMenu(input.value);
      }
    });

    input.addEventListener('keydown', e => {
      const maxIdx = Math.min(filteredOptions.length, MAX_VISIBLE_ITEMS) - 1;
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        if (!isOpen) { openMenu(input.value); return; }
        activeIdx = activeIdx < maxIdx ? activeIdx + 1 : 0;
        highlightActiveItem();
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        if (!isOpen) { openMenu(input.value); return; }
        activeIdx = activeIdx > 0 ? activeIdx - 1 : maxIdx;
        highlightActiveItem();
      } else if (e.key === 'Enter') {
        if (isOpen && maxIdx >= 0) {
          e.preventDefault();
          const chosen = filteredOptions[activeIdx >= 0 ? activeIdx : 0];
          if (chosen) selectValue(chosen.value);
        }
      } else if (e.key === 'Escape') {
        e.preventDefault();
        closeMenu(true);
      } else if (e.key === 'Tab') {
        closeMenu(true);
      }
    });

    menu.addEventListener('mousedown', e => {
      const item = e.target.closest('.ss-item');
      if (!item) return;
      e.preventDefault();
      const chosen = filteredOptions[Number(item.dataset.idx)];
      if (chosen) selectValue(chosen.value);
    });

    clearBtn.addEventListener('click', e => {
      e.stopPropagation();
      const opts = getOptions();
      const resetOpt = opts.find(o => o.value === '' || o.value === '-1');
      if (resetOpt) selectValue(resetOpt.value);
    });

    caret.addEventListener('click', () => {
      if (selectEl.disabled) return;
      if (isOpen) closeMenu(true);
      else {
        input.focus();
        openMenu('');
      }
    });

    document.addEventListener('click', e => {
      if (isOpen && !wrapper.contains(e.target)) closeMenu(true);
    });

    // Keep visible combobox synced whenever app.js populates options or toggles disabled/invalid
    const observer = new MutationObserver(() => syncFromNative());
    observer.observe(selectEl, { childList: true, attributes: true, attributeFilter: ['disabled', 'class'] });
    selectEl.addEventListener('change', () => syncFromNative());

    // Clicking the associated <label> focuses the visible searchable input
    const assocLabel = document.querySelector(`label[for="${selectEl.id}"]`);
    if (assocLabel) {
      assocLabel.addEventListener('click', e => {
        if (e.target.classList?.contains('tip-badge') || selectEl.disabled) return;
        e.preventDefault();
        input.focus();
      });
    }

    syncFromNative();
  }

  function initAll() {
    TARGET_SELECT_IDS.forEach(id => {
      const el = document.getElementById(id);
      if (el) enhanceSelect(el);
    });
  }

  document.addEventListener('DOMContentLoaded', initAll);

  return { enhanceSelect, initAll };
})();
