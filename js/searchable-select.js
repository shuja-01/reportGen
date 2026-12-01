/**
 * Zero-Dependency Searchable Dropdown (Single & Multi-Select Combobox) Enhancer.
 *
 * Automatically upgrades target <select> elements into searchable autocomplete dropdowns.
 * - Single-select: clicking a suggestion sets select.value and closes the menu.
 * - Multi-select (`<select multiple>`): toggling suggestions adds/removes chips and keeps
 *   the menu open for picking multiple values (e.g., Fix Versions & Applications).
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
    const safe = escapeHtml(label);
    if (!tokens.length) return safe;
    const pattern = tokens
      .map(t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
      .filter(Boolean)
      .join('|');
    return pattern ? safe.replace(new RegExp(`(${pattern})`, 'gi'), '<mark>$1</mark>') : safe;
  }

  function enhanceSelect(selectEl) {
    if (!selectEl || selectEl.dataset.searchableEnhanced === '1') return;
    selectEl.dataset.searchableEnhanced = '1';

    const isMulti = Boolean(selectEl.multiple);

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
    clearBtn.title = isMulti ? 'Clear all selections' : 'Clear selection';

    const caret = document.createElement('span');
    caret.className = 'ss-caret';
    caret.textContent = '▾';

    const menu = document.createElement('div');
    menu.className = 'ss-menu hidden';
    menu.setAttribute('role', 'listbox');

    const chipsBox = isMulti ? document.createElement('div') : null;
    if (chipsBox) chipsBox.className = 'ss-chips hidden';

    inputRow.appendChild(input);
    inputRow.appendChild(clearBtn);
    inputRow.appendChild(caret);
    wrapper.appendChild(inputRow);
    wrapper.appendChild(menu);
    if (chipsBox) wrapper.appendChild(chipsBox);

    selectEl.parentNode.insertBefore(wrapper, selectEl.nextSibling);
    selectEl.classList.add('ss-native-hidden');

    let isOpen = false;
    let activeIdx = -1;
    let filteredOptions = [];

    function getOptions() {
      return Array.from(selectEl.options).map(opt => ({
        value: opt.value,
        label: opt.textContent.trim(),
        selected: opt.selected,
        disabled: opt.disabled
      }));
    }

    function getSelectedValues() {
      return Array.from(selectEl.selectedOptions)
        .map(o => ({ value: o.value, label: o.textContent.trim() }))
        .filter(o => o.value !== '');
    }

    function renderChips() {
      if (!chipsBox) return;
      const selected = getSelectedValues();
      if (selected.length === 0) {
        chipsBox.innerHTML = '';
        chipsBox.classList.add('hidden');
        return;
      }
      chipsBox.classList.remove('hidden');
      chipsBox.innerHTML = selected
        .map(
          s =>
            `<span class="ss-chip"><span class="ss-chip-text" title="${escapeHtml(s.label)}">${escapeHtml(s.label)}</span>` +
            `<button type="button" class="ss-chip-rm" data-val="${escapeHtml(s.value)}" title="Remove">✕</button></span>`
        )
        .join('');
    }

    function syncFromNative() {
      const opts = getOptions();
      const selectableCount = opts.filter(o => o.value !== '').length;
      const defaultPlaceholder = selectEl.dataset.placeholder || opts[0]?.label || 'Type to search...';

      const isLoading = selectEl.dataset.loading === '1';
      input.disabled = selectEl.disabled;
      input.classList.toggle('invalid', selectEl.classList.contains('invalid'));

      if (isMulti) {
        const selected = getSelectedValues();
        input.placeholder = isLoading
          ? '⏳ Loading...'
          : selectEl.disabled
            ? defaultPlaceholder
            : selected.length > 0
              ? `${selected.length} selected — type to add more...`
              : `Search & select multiple (${selectableCount}) — ${defaultPlaceholder}`;
        if (!isOpen) input.value = '';
        clearBtn.classList.toggle('hidden', selectEl.disabled || selected.length === 0);
        renderChips();
      } else {
        const selected = selectEl.selectedOptions[0];
        input.placeholder = isLoading
          ? '⏳ Loading...'
          : selectEl.disabled
            ? defaultPlaceholder
            : `Search (${opts.length}) — ${defaultPlaceholder}`;
        if (!isOpen) input.value = selected && selected.value !== '' ? selected.label : '';
        const hasDefault = opts.some(o => o.value === '' || o.value === '-1');
        const canClear = !selectEl.disabled && selected && selected.value !== '' && selected.value !== '-1' && hasDefault;
        clearBtn.classList.toggle('hidden', !canClear);
      }
    }

    function closeMenu(restoreText = true) {
      isOpen = false;
      activeIdx = -1;
      menu.classList.add('hidden');
      input.setAttribute('aria-expanded', 'false');
      if (restoreText) syncFromNative();
    }

    function selectSingleValue(val) {
      const changed = selectEl.value !== val;
      selectEl.value = val;
      closeMenu(true);
      if (changed) selectEl.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function toggleMultiValue(val) {
      const opt = Array.from(selectEl.options).find(o => o.value === val);
      if (!opt) return;
      // If picking "-1" (Unscheduled/All), clear other selections; if picking a real version, unselect "-1"
      if (val === '-1') {
        Array.from(selectEl.options).forEach(o => { o.selected = o.value === '-1' ? !opt.selected : false; });
      } else {
        opt.selected = !opt.selected;
        const allOpt = Array.from(selectEl.options).find(o => o.value === '-1' || o.value === '');
        if (allOpt && opt.selected) allOpt.selected = false;
      }
      renderChips();
      renderMenu(input.value);
      syncFromNative();
      selectEl.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function renderMenu(query) {
      const allOpts = getOptions().filter(o => !(isMulti && o.value === ''));
      const q = String(query || '').trim().toLowerCase();
      const tokens = q ? q.split(/\s+/).filter(Boolean) : [];

      filteredOptions = allOpts.filter(o => {
        if (!tokens.length) return true;
        const hay = o.label.toLowerCase();
        return tokens.every(t => hay.includes(t));
      });

      const slice = filteredOptions.slice(0, MAX_VISIBLE_ITEMS);
      if (slice.length === 0) {
        menu.innerHTML = '<div class="ss-empty">No matching options found</div>';
        activeIdx = -1;
        return;
      }

      const selectedSet = new Set(Array.from(selectEl.selectedOptions).map(o => o.value));
      const rowsHtml = slice
        .map((opt, idx) => {
          const isSel = selectedSet.has(opt.value);
          const isAct = idx === activeIdx;
          const checkHtml = isMulti ? `<span class="ss-check">${isSel ? '✓' : ''}</span>` : '';
          return `<div class="ss-item${isSel ? ' selected' : ''}${isAct ? ' active' : ''}" data-idx="${idx}" role="option">${checkHtml}<span>${highlightMatch(opt.label, tokens)}</span></div>`;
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
      if (!isMulti) input.select();
      openMenu(isMulti ? input.value : '');
    });
    input.addEventListener('click', () => { if (!isOpen) openMenu(isMulti ? input.value : ''); });
    input.addEventListener('input', () => {
      if (!isOpen) openMenu(input.value);
      else { activeIdx = 0; renderMenu(input.value); }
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
      } else if (e.key === 'Enter' && isOpen && maxIdx >= 0) {
        e.preventDefault();
        const chosen = filteredOptions[activeIdx >= 0 ? activeIdx : 0];
        if (chosen) isMulti ? toggleMultiValue(chosen.value) : selectSingleValue(chosen.value);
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
      if (chosen) isMulti ? toggleMultiValue(chosen.value) : selectSingleValue(chosen.value);
    });

    if (chipsBox) {
      chipsBox.addEventListener('click', e => {
        const rm = e.target.closest('.ss-chip-rm');
        if (!rm || selectEl.disabled) return;
        toggleMultiValue(rm.dataset.val);
      });
    }

    clearBtn.addEventListener('click', e => {
      e.stopPropagation();
      if (isMulti) {
        Array.from(selectEl.options).forEach(o => { o.selected = false; });
        syncFromNative();
        if (isOpen) renderMenu(input.value);
        selectEl.dispatchEvent(new Event('change', { bubbles: true }));
      } else {
        const resetOpt = getOptions().find(o => o.value === '' || o.value === '-1');
        if (resetOpt) selectSingleValue(resetOpt.value);
      }
    });

    caret.addEventListener('click', () => {
      if (selectEl.disabled) return;
      if (isOpen) closeMenu(true);
      else { input.focus(); openMenu(isMulti ? input.value : ''); }
    });

    document.addEventListener('click', e => { if (isOpen && !wrapper.contains(e.target)) closeMenu(true); });

    const observer = new MutationObserver(() => syncFromNative());
    observer.observe(selectEl, {
      childList: true,
      attributes: true,
      attributeFilter: ['disabled', 'class', 'data-loading']
    });
    selectEl.addEventListener('change', () => syncFromNative());
    selectEl._ssSync = syncFromNative;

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

  function refresh(selectEl) {
    if (selectEl && typeof selectEl._ssSync === 'function') selectEl._ssSync();
  }

  document.addEventListener('DOMContentLoaded', initAll);
  return { enhanceSelect, initAll, refresh };
})();
