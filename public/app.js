(() => {
  const syncThemeToggles = () => {
    const isDark = document.documentElement.dataset.theme === 'dark';
    document.querySelectorAll('[data-theme-toggle]').forEach((button) => {
      button.setAttribute('aria-pressed', String(isDark));
      button.setAttribute('aria-label', `Activer le mode ${isDark ? 'clair' : 'sombre'}`);
      const label = button.querySelector('[data-theme-label]');
      if (label) label.textContent = `Mode ${isDark ? 'clair' : 'sombre'}`;
    });
    document.querySelector('meta[name="theme-color"]')?.setAttribute('content', isDark ? '#111318' : '#fafafa');
  };
  syncThemeToggles();
  const buildNativeExcelUrl = (container, preview) => {
    const baseUrl = container.dataset.excelUrl || '';
    const form = container.closest('form');
    const url = new URL(baseUrl, window.location.origin);
    if (form) {
      new URLSearchParams(new FormData(form)).forEach((value, key) => {
        url.searchParams.append(key, value);
      });
    }
    if (preview) url.searchParams.set('preview', '1');
    return url;
  };

  const captionFromExcelContainer = (container) => {
    const baseCaption = container.dataset.excelCaption || 'Classeur Excel · Dépenses maison';
    const form = container.closest('form');
    if (!form) return baseCaption;

    const options = [];
    const annualSummary = form.elements.namedItem('includeAnnualSummary');
    if (annualSummary instanceof HTMLInputElement) {
      options.push(annualSummary.checked ? 'Récapitulatif annuel inclus' : 'Récapitulatif annuel exclu');
    }
    const carryover = form.elements.namedItem('includeCarryover');
    if (carryover instanceof HTMLInputElement) {
      options.push(carryover.checked ? 'Report inclus dans le calcul' : 'Report exclu du calcul');
    }
    return options.length ? `${baseCaption}\n${options.join(' · ')}` : baseCaption;
  };

  document.addEventListener('click', async (event) => {
    if (!(event.target instanceof Element)) return;
    const previewButton = event.target.closest('[data-excel-preview]');
    const shareButton = event.target.closest('[data-excel-share]');
    if (!previewButton && !shareButton) return;
    const container = (previewButton || shareButton)?.closest('[data-excel-native-actions]');
    if (!container) return;

    const url = buildNativeExcelUrl(container, Boolean(previewButton));
    if (previewButton) {
      const previewUrl = new URL(url.toString());
      previewUrl.pathname = previewUrl.pathname.replace('/export/months', '/export/preview/months')
        .replace(/\/export\/month\/(\d+)\/(\d+)/, '/export/preview/month/$1/$2')
        .replace(/\/export\/(\d{4})$/, '/export/preview/$1');
      if (previewUrl.pathname === '/export/month') {
        const year = previewUrl.searchParams.get('year');
        const month = previewUrl.searchParams.get('month');
        if (/^\d{4}$/.test(year || '') && /^\d{1,2}$/.test(month || '')) {
          previewUrl.pathname = `/export/preview/month/${year}/${month}`;
        }
      }
      previewUrl.searchParams.delete('preview');
      try {
        const previewResponse = await fetch(previewUrl.toString(), { credentials: 'same-origin' });
        if (!previewResponse.ok) throw new Error('Aperçu Excel indisponible.');
        const html = await previewResponse.text();
        const doc = new DOMParser().parseFromString(html, 'text/html');
        const content = doc.querySelector('.page-content') || doc.querySelector('main');
        if (!content) throw new Error('Aperçu Excel indisponible.');
        openModal(content.cloneNode(true), previewButton);
      } catch (error) {
        alert(error?.message || 'Aperçu Excel indisponible.');
      }
      return;
    }

    const caption = captionFromExcelContainer(container);
    try {
      const response = await fetch(url.toString(), { credentials: 'same-origin' });
      if (!response.ok) throw new Error('Impossible de générer le fichier Excel.');
      const blob = await response.blob();
      const disposition = response.headers.get('Content-Disposition') || '';
      const fileNameMatch = disposition.match(/filename="?([^\";]+)"?/i);
      const fileName = fileNameMatch?.[1] || 'depenses-maison.xlsx';
      const file = new File([blob], fileName, {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      if (navigator.share && (!navigator.canShare || navigator.canShare({ files: [file] }))) {
        await navigator.share({
          files: [file],
          title: 'Dépenses maison',
          text: caption,
        });
        return;
      }
    } catch (error) {
      if (error?.name === 'AbortError') return;
    }

    const whatsAppUrl = `https://wa.me/?text=${encodeURIComponent(caption)}`;
    window.open(whatsAppUrl, '_blank', 'noopener');
  });

  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const toggle = event.target.closest('[data-theme-toggle]');
    if (!toggle) return;
    const nextTheme = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
    if (nextTheme === 'dark') document.documentElement.dataset.theme = 'dark';
    else delete document.documentElement.dataset.theme;
    localStorage.setItem('maison-theme', nextTheme);
    syncThemeToggles();
  });

  const loginForm = document.querySelector('.login-form');
  loginForm?.addEventListener('submit', () => {
    const button = loginForm.querySelector('.login-submit');
    const label = loginForm.querySelector('[data-login-label]');
    if (!button || !label) return;
    button.disabled = true;
    button.classList.add('is-loading');
    button.setAttribute('aria-busy', 'true');
    label.textContent = 'Connexion en cours…';
  });

  document.querySelector('[data-toggle-password]')?.addEventListener('click', (event) => {
    const button = event.currentTarget;
    const password = document.getElementById('login-password');
    if (!password) return;
    const visible = password.type === 'password';
    password.type = visible ? 'text' : 'password';
    button.textContent = visible ? 'Masquer' : 'Afficher';
    button.setAttribute('aria-label', visible ? 'Masquer le mot de passe' : 'Afficher le mot de passe');
    button.setAttribute('aria-pressed', String(visible));
  });

  const globalAlerts = document.querySelectorAll(
    '.login-notice, .login-error, .income-notice, .account-feedback',
  );
  if (globalAlerts.length) {
    const alertStack = document.createElement('div');
    alertStack.className = 'floating-alert-stack';
    alertStack.setAttribute('aria-label', 'Notifications');
    globalAlerts.forEach((alert) => {
      const isError = alert.classList.contains('login-error')
        || alert.classList.contains('account-feedback-error');
      alert.classList.add('floating-alert', isError ? 'floating-alert-error' : 'floating-alert-success');
      const closeButton = document.createElement('button');
      closeButton.type = 'button';
      closeButton.className = 'floating-alert-close';
      closeButton.setAttribute('aria-label', 'Fermer la notification');
      closeButton.textContent = '×';
      closeButton.addEventListener('click', () => alert.remove());
      alert.append(closeButton);
      alertStack.append(alert);
    });
    document.body.append(alertStack);
  }

  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const arrearsLink = event.target.closest('a.metric-arrears[href]');
    if (!arrearsLink || event.button !== 0
      || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    window.location.assign(arrearsLink.href);
  }, true);

  const isZeroNumber = (input) => /^[-+]?0(?:[.,]0*)?$/.test(input.value.trim());
  const clearZeroBeforeEntry = (input) => {
    if (input instanceof HTMLInputElement && input.type === 'number' && isZeroNumber(input)) {
      input.value = '';
    }
  };
  document.addEventListener('keydown', (event) => {
    const input = event.target;
    if (!(input instanceof HTMLInputElement) || input.type !== 'number' || event.ctrlKey || event.metaKey || event.altKey) return;
    if (/^[0-9.,+-]$/.test(event.key) || event.key === 'Backspace' || event.key === 'Delete') {
      clearZeroBeforeEntry(input);
    }
  });
  document.addEventListener('beforeinput', (event) => {
    const input = event.target;
    if (event.inputType.startsWith('insert')) clearZeroBeforeEntry(input);
  });
  document.addEventListener('paste', (event) => clearZeroBeforeEntry(event.target));

  window.addEventListener('pageshow', (event) => {
    if (event.persisted && document.body.dataset.privatePage === 'true') window.location.reload();
  });

  let lockedPageScrollY = 0;
  let savedBodyScrollStyles = null;
  const syncPageScrollLock = () => {
    const shouldLock = document.body.classList.contains('modal-open')
      || document.body.classList.contains('mobile-nav-open');
    if (shouldLock && !savedBodyScrollStyles) {
      lockedPageScrollY = window.scrollY;
      savedBodyScrollStyles = {
        position: document.body.style.position,
        top: document.body.style.top,
        left: document.body.style.left,
        right: document.body.style.right,
        width: document.body.style.width,
        overflow: document.body.style.overflow,
      };
      document.body.style.position = 'fixed';
      document.body.style.top = `-${lockedPageScrollY}px`;
      document.body.style.left = '0';
      document.body.style.right = '0';
      document.body.style.width = '100%';
      document.body.style.overflow = 'hidden';
    } else if (!shouldLock && savedBodyScrollStyles) {
      Object.assign(document.body.style, savedBodyScrollStyles);
      savedBodyScrollStyles = null;
      window.scrollTo(0, lockedPageScrollY);
    }
  };

  const sidebarDrawerQuery = window.matchMedia('(max-width: 1024px)');
  const mobileListLabel = (cell) => (cell.dataset.label || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
  const addListAction = (row, actionCell, label, urlOrTemplate, isLink = false) => {
    let targetCell = actionCell;
    if (!targetCell) {
      targetCell = row.insertCell(-1);
      targetCell.classList.add('mobile-list-generated-only');
      targetCell.dataset.label = 'Actions';
    }
    let actions = targetCell.matches('.table-actions')
      ? targetCell
      : targetCell.querySelector('.table-actions');
    if (!actions) {
      actions = document.createElement('div');
      actions.className = 'table-actions';
      targetCell.append(actions);
    }
    const action = document.createElement(isLink ? 'a' : 'button');
    action.className = 'table-action icon-action mobile-list-generated-action';
    action.setAttribute('aria-label', label);
    action.setAttribute('title', label);
    if (isLink) {
      action.href = urlOrTemplate;
    } else {
      action.type = 'button';
      action.dataset.modalTemplate = urlOrTemplate;
    }
    action.innerHTML = '<svg class="action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false"><path d="M2.5 12s3.5-6 9.5-6 9.5 6 9.5 6-3.5 6-9.5 6-9.5-6-9.5-6Z"/><circle cx="12" cy="12" r="2.5"/></svg>';
    actions.prepend(action);
    return targetCell;
  };
  const prepareMobileTableRow = (row) => {
    if (row.dataset.mobileDisclosurePrepared === 'true') return;
    const rowActions = row.querySelector('.table-actions, .table-action, [data-modal-template], [data-modal-confirm]');
    const templateId = row.dataset.modalTemplate || '';
    const detailTemplate = /(?:^|-)details?-/.test(templateId);
    const canOpenRow = Boolean(templateId || row.dataset.rowHref);
    if (!rowActions && !canOpenRow) return;

    let actionCell = Array.from(row.cells).find((cell) => (
      cell.matches('.table-actions')
      || cell.querySelector('.table-actions, .table-action, [data-modal-template], [data-modal-confirm]')
      || mobileListLabel(cell).includes('action')
    ));
    if (detailTemplate) {
      const alreadyHasView = Array.from(row.querySelectorAll('[data-modal-template]'))
        .some((button) => button.dataset.modalTemplate === templateId);
      if (!alreadyHasView) {
        const title = row.getAttribute('aria-label') || 'Afficher le détail';
        actionCell = addListAction(row, actionCell, title, templateId);
      }
    } else if (row.dataset.rowHref) {
      const alreadyHasView = row.querySelector('.mobile-list-generated-action');
      if (!alreadyHasView) {
        actionCell = addListAction(row, actionCell, row.getAttribute('aria-label') || 'Afficher le détail', row.dataset.rowHref, true);
      }
    }

    const cells = Array.from(row.cells);
    const contentCells = cells.filter((cell) => (
      cell !== actionCell
      && !cell.matches('.table-actions')
      && !cell.querySelector('input[type="checkbox"]')
    ));
    if (!contentCells.length) return;

    const primaryCell = contentCells.find((cell) => (
      /designation|operation|marchandise|locataire|compte|libelle|mois|logement|nom|categorie|fichier|sauvegarde/.test(mobileListLabel(cell))
    )) || contentCells[0];
    const amountCell = contentCells.find((cell) => (
      cell !== primaryCell
      && (cell.classList.contains('amount-cell')
        || /montant|restant|solde|loyer|total|attendu|paye/.test(mobileListLabel(cell)))
    ));
    const summaryText = primaryCell.textContent.trim().replace(/\s+/g, ' ') || 'cet élément';

    cells.forEach((cell) => {
      if (cell === primaryCell || cell === amountCell) {
        cell.classList.add('mobile-list-summary');
      } else {
        cell.classList.add('mobile-list-detail');
      }
    });
    primaryCell.classList.add('mobile-list-primary');
    amountCell?.classList.add('mobile-list-amount');
    if (actionCell) actionCell.classList.add('mobile-list-actions', 'mobile-list-detail');

    const toggle = document.createElement('button');
    toggle.type = 'button';
    toggle.className = 'mobile-list-toggle';
    toggle.dataset.mobileListToggle = '';
    toggle.setAttribute('aria-expanded', 'false');
    toggle.setAttribute('aria-label', `Afficher les détails de ${summaryText}`);
    toggle.dataset.mobileListLabel = summaryText;
    toggle.innerHTML = '<span class="sr-only">Afficher les détails</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>';
    primaryCell.append(toggle);
    row.classList.add('mobile-list-item');
    row.setAttribute('aria-expanded', 'false');
    row.dataset.mobileDisclosurePrepared = 'true';
  };
  const enhanceTables = (root = document) => {
    root.querySelectorAll('.transactions-table').forEach((table) => {
      const headers = Array.from(table.querySelectorAll('thead th'), (cell) => cell.textContent.trim());
      const rows = table.querySelectorAll('tbody tr');
      table.dataset.responsiveCards = 'true';
      rows.forEach((row) => {
        if (headers.length) {
          Array.from(row.cells).forEach((cell, index) => {
            if (cell.tagName !== 'TH' && cell.colSpan === 1 && headers[index]) {
              cell.dataset.label ||= headers[index];
            }
          });
        } else {
          const rowHeading = row.querySelector('th')?.textContent.trim();
          if (rowHeading) {
            Array.from(row.cells).forEach((cell) => {
              if (cell.tagName !== 'TH' && cell.colSpan === 1) cell.dataset.label ||= rowHeading;
            });
          }
        }
        prepareMobileTableRow(row);
      });
    });
  };
  const enhanceMobileDisclosureCards = (root = document) => {
    root.querySelectorAll('.income-entry-list .income-entry').forEach((entry) => {
      if (entry.dataset.mobileDisclosurePrepared === 'true') return;
      const copy = entry.querySelector('.income-entry-copy');
      if (!copy) return;
      copy.querySelectorAll('span, small').forEach((detail) => detail.classList.add('mobile-list-detail'));
      entry.querySelector('.income-entry-actions')?.classList.add('mobile-list-detail');
      const title = copy.querySelector('strong')?.textContent.trim() || 'ce revenu';
      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'mobile-list-toggle';
      toggle.dataset.mobileListToggle = '';
      toggle.setAttribute('aria-expanded', 'false');
      toggle.setAttribute('aria-label', `Afficher les détails de ${title}`);
      toggle.dataset.mobileListLabel = title;
      toggle.innerHTML = '<span class="sr-only">Afficher les détails</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>';
      copy.append(toggle);
      entry.classList.add('mobile-list-item');
      entry.setAttribute('aria-expanded', 'false');
      entry.dataset.mobileDisclosurePrepared = 'true';
    });
    root.querySelectorAll('.category-settings-list .category-settings-row').forEach((entry) => {
      if (entry.dataset.mobileDisclosurePrepared === 'true') return;
      const name = entry.querySelector('.category-settings-name');
      if (!name) return;
      entry.querySelector('.table-actions, .category-default-note')?.classList.add('mobile-list-detail');
      const title = name.textContent.trim();
      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'mobile-list-toggle';
      toggle.dataset.mobileListToggle = '';
      toggle.setAttribute('aria-expanded', 'false');
      toggle.setAttribute('aria-label', `Afficher les actions de ${title}`);
      toggle.dataset.mobileListLabel = title;
      toggle.innerHTML = '<span class="sr-only">Afficher les actions</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>';
      name.append(toggle);
      entry.classList.add('mobile-list-item');
      entry.setAttribute('aria-expanded', 'false');
      entry.dataset.mobileDisclosurePrepared = 'true';
    });
  };
  enhanceTables();
  enhanceMobileDisclosureCards();

  const sidebar = document.querySelector('.sidebar');
  const mobileMenu = sidebar;
  const mobileMenuTrigger = document.querySelector('[data-mobile-sidebar-toggle]');
  const mobileMenuOverlay = document.querySelector('.mobile-nav-overlay');
  let mobileMenuReturnFocus = null;

  const setMobileMenu = (open, restoreFocus = true) => {
    if (!sidebar || !mobileMenuTrigger || !mobileMenuOverlay || !sidebarDrawerQuery.matches) return;
    sidebar.classList.toggle('mobile-menu-open', open);
    mobileMenuTrigger.setAttribute('aria-expanded', String(open));
    mobileMenuTrigger.setAttribute('aria-label', open ? 'Fermer le menu' : 'Ouvrir le menu');
    mobileMenu.setAttribute('aria-hidden', String(!open));
    mobileMenu.inert = !open;
    mobileMenuOverlay.hidden = !open;
    document.body.classList.toggle('mobile-nav-open', open);
    syncPageScrollLock();
    if (open) {
      mobileMenuReturnFocus = mobileMenuTrigger;
      mobileMenu.querySelector('[data-mobile-sidebar-close]')?.focus();
    } else {
      if (restoreFocus && mobileMenuReturnFocus instanceof HTMLElement && mobileMenuReturnFocus.isConnected) {
        mobileMenuReturnFocus.focus();
      }
      mobileMenuReturnFocus = null;
    }
  };

  mobileMenuTrigger?.addEventListener('click', () => {
    setMobileMenu(!sidebar?.classList.contains('mobile-menu-open'));
  });
  mobileMenuOverlay?.addEventListener('click', () => setMobileMenu(false, false));
  document.addEventListener('click', (event) => {
    if (!sidebar?.classList.contains('mobile-menu-open')
      || !(event.target instanceof Node)
      || sidebar.contains(event.target)
      || mobileMenuTrigger?.contains(event.target)) return;
    setMobileMenu(false, false);
  });
  mobileMenu?.addEventListener('click', (event) => {
    if (event.target.closest('[data-mobile-sidebar-close], a, form button')) {
      setMobileMenu(false);
    }
  });
  const syncMobileSidebarMode = () => {
    if (!sidebar || !mobileMenuTrigger || !mobileMenuOverlay) return;
    if (sidebarDrawerQuery.matches) {
      const open = sidebar.classList.contains('mobile-menu-open');
      sidebar.setAttribute('aria-hidden', String(!open));
      sidebar.inert = !open;
      mobileMenuTrigger.setAttribute('aria-expanded', String(open));
      mobileMenuTrigger.setAttribute('aria-label', open ? 'Fermer le menu' : 'Ouvrir le menu');
      mobileMenuOverlay.hidden = !open;
    } else {
      sidebar.classList.remove('mobile-menu-open');
      sidebar.removeAttribute('aria-hidden');
      sidebar.inert = false;
      mobileMenuTrigger.setAttribute('aria-expanded', 'false');
      mobileMenuTrigger.setAttribute('aria-label', 'Ouvrir le menu');
      mobileMenuOverlay.hidden = true;
      document.body.classList.remove('mobile-nav-open');
    }
    syncPageScrollLock();
  };
  if (typeof sidebarDrawerQuery.addEventListener === 'function') {
    sidebarDrawerQuery.addEventListener('change', syncMobileSidebarMode);
  } else {
    sidebarDrawerQuery.addListener(syncMobileSidebarMode);
  }
  window.addEventListener('resize', syncMobileSidebarMode, { passive: true });
  syncMobileSidebarMode();

  const modal = document.getElementById('app-modal');
  const modalContent = document.getElementById('modal-content');
  const modalPanel = modal?.querySelector('.modal-panel');
  let modalReturnFocus = null;
  let unsavedDialog = null;
  let unsavedReturnFocus = null;

  const focusableElements = (container) => Array.from(container.querySelectorAll(
    'a[href], button:not([disabled]), input:not([disabled]):not([type="hidden"]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])',
  )).filter((element) => element.getClientRects().length > 0 && !element.closest('[inert]'));

  const dirtyForm = () => modalContent?.querySelector('form[data-modal-dirty="true"]');

  const configureGroceryEntry = (form) => {
    const unitPrice = form.querySelector('input[name="unit_price"]');
    const totalAmount = form.querySelector('input[name="total_amount"]');
    if (!unitPrice || !totalAmount) return;
    const updateRequiredFields = () => {
      unitPrice.required = totalAmount.value.trim() === '';
      totalAmount.required = unitPrice.value.trim() === '';
    };
    unitPrice.addEventListener('input', updateRequiredFields);
    totalAmount.addEventListener('input', updateRequiredFields);
    updateRequiredFields();
  };

  const closeUnsavedDialog = () => {
    unsavedDialog?.remove();
    unsavedDialog = null;
    const target = unsavedReturnFocus;
    unsavedReturnFocus = null;
    (target instanceof HTMLElement && target.isConnected
      ? target
      : modalContent?.querySelector('input:not([type="hidden"]), select, textarea, button'))?.focus();
  };

  const closeModal = (force = false) => {
    if (!modal || !modalContent) return;
    if (unsavedDialog) {
      if (force) {
        unsavedDialog.remove();
        unsavedDialog = null;
      } else {
        closeUnsavedDialog();
        return;
      }
    }
    if (!force && dirtyForm()) {
      const layer = document.createElement('div');
      layer.className = 'modal-unsaved-backdrop';
      const dialog = document.createElement('section');
      dialog.className = 'modal-unsaved-panel';
      dialog.setAttribute('role', 'alertdialog');
      dialog.setAttribute('aria-modal', 'true');
      dialog.setAttribute('aria-labelledby', 'modal-unsaved-title');
      dialog.innerHTML = '<h2 id="modal-unsaved-title">Modifications non enregistrées</h2><p>Vos changements seront perdus si vous fermez cette fenêtre.</p>';
      const actions = document.createElement('div');
      actions.className = 'modal-unsaved-actions';
      const keepEditing = document.createElement('button');
      keepEditing.type = 'button';
      keepEditing.textContent = 'Continuer la saisie';
      keepEditing.dataset.keepEditing = '';
      const discard = document.createElement('button');
      discard.type = 'button';
      discard.textContent = 'Fermer sans enregistrer';
      discard.dataset.discardChanges = '';
      actions.append(keepEditing, discard);
      dialog.append(actions);
      layer.append(dialog);
      unsavedReturnFocus = document.activeElement;
      modal.append(layer);
      unsavedDialog = layer;
      keepEditing.focus();
      return;
    }

    modal.classList.remove('open');
    modal.setAttribute('aria-hidden', 'true');
    document.body.classList.remove('modal-open');
    modalContent.replaceChildren();
    modalPanel?.removeAttribute('aria-labelledby');
    syncPageScrollLock();
    if (modalReturnFocus instanceof HTMLElement && modalReturnFocus.isConnected) modalReturnFocus.focus();
    modalReturnFocus = null;
  };

  const openModal = (content, returnFocus = modalReturnFocus || document.activeElement) => {
    if (!modal || !modalContent) return;
    unsavedDialog?.remove();
    unsavedDialog = null;
    unsavedReturnFocus = null;
    modalReturnFocus = returnFocus;
    modalContent.replaceChildren(content);
    const groceryForm = modalContent.querySelector('form[action="/groceries"]');
    if (groceryForm) configureGroceryEntry(groceryForm);
    const title = modalContent.querySelector('h1, h2');
    if (title) {
      title.id ||= 'modal-title';
      modalPanel?.setAttribute('aria-labelledby', title.id);
    }
    modal.classList.add('open');
    modal.setAttribute('aria-hidden', 'false');
    document.body.classList.add('modal-open');
    syncPageScrollLock();
    const initialFocus = modalContent.querySelector('[data-modal-initial-focus]')
      || modalContent.querySelector(
        'input:not([type="hidden"]):not([disabled]), select:not([disabled]), textarea:not([disabled]), button:not([disabled])',
      )
      || modal.querySelector('.close-modal');
    initialFocus?.focus();
  };

  const showError = (message) => {
    if (!modal || !modalContent) return;
    const error = document.createElement('div');
    error.className = 'modal-error';
    error.setAttribute('role', 'alert');
    error.tabIndex = -1;
    error.textContent = message;
    modalContent.querySelector('.modal-error')?.remove();
    modalContent.prepend(error);
    modal.classList.add('open');
    modal.setAttribute('aria-hidden', 'false');
    document.body.classList.add('modal-open');
    syncPageScrollLock();
    error.focus?.();
  };

  const configureIncomeEntry = (form) => {
    const type = form.querySelector('[data-income-type]')?.value || 'other';
    const previousType = form.dataset.configuredIncomeType;
    const otherFields = form.querySelector('[data-other-income-fields]');
    const isOther = type === 'other';
    form.action = isOther ? '/income' : '/income/monthly';
    if (otherFields) {
      otherFields.hidden = !isOther;
      otherFields.querySelectorAll('input, select').forEach((field) => {
        field.disabled = !isOther;
      });
    }

    const amount = form.elements.namedItem('amount');
    const date = form.elements.namedItem('income_date');
    if (amount) amount.min = isOther ? '1' : '0';
    if (date) date.required = isOther;
    if (!isOther && amount && previousType !== type) {
      const currentAmount = form.elements.namedItem(type === 'pape' ? 'pape_amount' : 'pension_amount');
      const currentValue = Number(currentAmount?.value || 0);
      amount.value = type === 'pension' && currentValue === 0
        ? form.dataset.defaultPension || '180000'
        : String(currentValue);
      const currentDate = form.elements.namedItem(type === 'pape' ? 'pape_received_date' : 'pension_received_date');
      date.value = currentDate?.value || '';
    }
    form.dataset.configuredIncomeType = type;
  };

  const prepareIncomeSubmission = (form) => {
    if (form.matches('[data-income-entry-form]')) {
      const type = form.querySelector('[data-income-type]')?.value || 'other';
      if (type !== 'other') {
        const amount = form.elements.namedItem('amount').value;
        const date = form.elements.namedItem('income_date').value;
        const amountField = form.elements.namedItem(type === 'pape' ? 'pape_amount' : 'pension_amount');
        const dateField = form.elements.namedItem(type === 'pape' ? 'pape_received_date' : 'pension_received_date');
        amountField.value = amount;
        dateField.value = date;
      }
    }

    if (form.matches('[data-income-monthly-form]')) {
      const source = form.elements.namedItem('income_source').value;
      const isPape = source === 'Pape';
      form.elements.namedItem(isPape ? 'pape_amount' : 'pension_amount').value =
        form.elements.namedItem('amount').value;
      form.elements.namedItem(isPape ? 'pape_received_date' : 'pension_received_date').value =
        form.elements.namedItem('received_date').value;
      form.elements.namedItem('comment').value = form.elements.namedItem('source_comment').value;
    }
  };

  const confirmModal = (trigger) => {
    const sourceForm = trigger.dataset.modalFormId
      ? document.getElementById(trigger.dataset.modalFormId)
      : null;
    const sourceData = sourceForm ? new FormData(sourceForm) : null;
    const selectionName = trigger.dataset.modalIncludeSelected;
    if (selectionName && (!sourceData || !sourceData.getAll(selectionName).length)) {
      showError('Sélectionnez au moins une dépense.');
      return;
    }
    if (trigger.dataset.modalFieldValue === 'duplicate') {
      const targetMonth = sourceForm?.elements.namedItem('target_month');
      if (!(targetMonth instanceof HTMLInputElement)
        || !/^\d{4}-(0[1-9]|1[0-2])$/.test(targetMonth.value)) {
        showError('Choisissez un mois de destination valide.');
        if (targetMonth instanceof HTMLInputElement) targetMonth.focus();
        return;
      }
    }

    const wrapper = document.createElement('div');
    wrapper.className = 'modal-confirmation';
    const heading = document.createElement('div');
    heading.className = 'modal-heading';
    const eyebrow = document.createElement('span');
    eyebrow.className = 'eyebrow';
    eyebrow.textContent = 'CONFIRMATION';
    const title = document.createElement('h2');
    title.textContent = trigger.dataset.modalTitle || 'Confirmer cette action';
    const message = document.createElement('p');
    message.textContent = trigger.dataset.modalMessage || 'Voulez-vous continuer ?';
    heading.append(eyebrow, title, message);

    const form = document.createElement('form');
    form.method = 'POST';
    form.setAttribute('action', trigger.dataset.modalConfirm);
    form.className = 'modal-confirm-form';
    sourceData?.forEach((value, name) => {
      const field = document.createElement('input');
      field.type = 'hidden';
      field.name = name;
      field.value = String(value);
      form.append(field);
    });
    if (trigger.dataset.modalReturn) {
      const returnTo = document.createElement('input');
      returnTo.type = 'hidden';
      returnTo.name = 'return_to';
      returnTo.value = trigger.dataset.modalReturn;
      form.append(returnTo);
    }
    if (trigger.dataset.modalFieldName && trigger.dataset.modalFieldValue !== undefined) {
      const field = document.createElement('input');
      field.type = 'hidden';
      field.name = trigger.dataset.modalFieldName;
      field.value = trigger.dataset.modalFieldValue;
      form.append(field);
    }
    const actions = document.createElement('div');
    actions.className = 'modal-actions';
    const cancel = document.createElement('button');
    cancel.type = 'button';
    cancel.className = 'secondary-btn';
    cancel.dataset.closeModal = '';
    cancel.textContent = 'Annuler';
    const confirm = document.createElement('button');
    confirm.type = 'submit';
    confirm.className = trigger.dataset.modalDanger === 'true' ? 'danger' : 'primary-btn';
    confirm.textContent = trigger.dataset.modalSubmit || 'Confirmer';
    actions.append(cancel, confirm);
    form.append(actions);
    wrapper.append(heading, form);
    openModal(wrapper, trigger);
  };

  const setFormBusy = (form, busy) => {
    form.querySelectorAll('button[type="submit"], input[type="submit"]').forEach((button) => {
      button.disabled = busy;
      button.setAttribute('aria-busy', String(busy));
      if (busy && !button.querySelector('.submit-spinner')) {
        const spinner = document.createElement('span');
        spinner.className = 'submit-spinner';
        spinner.setAttribute('aria-hidden', 'true');
        button.prepend(spinner);
      } else if (!busy) {
        button.querySelector('.submit-spinner')?.remove();
      }
    });
  };

  const submitModalForm = async (form) => {
    const method = form.method.toUpperCase();
    const formData = new FormData(form);
    const isMultipart = form.enctype === 'multipart/form-data';
    const body = isMultipart ? formData : new URLSearchParams(formData);
    setFormBusy(form, true);
    try {
      const response = await fetch(form.getAttribute('action') || window.location.href, {
        method,
        body,
        credentials: 'same-origin',
      });
      if (!response.ok) {
        const responseText = await response.text();
        const errorDocument = new DOMParser().parseFromString(responseText, 'text/html');
        const alertMessage = errorDocument.querySelector('.page-alert,[role="alert"]')?.textContent.trim();
        const bodyMessage = errorDocument.body.textContent.trim();
        const message = alertMessage || (bodyMessage.length <= 240 ? bodyMessage : '');
        throw new Error(message || `L’action a échoué (${response.status}).`);
      }

      if (response.redirected && new URL(response.url).pathname === '/login') {
        window.location.assign(response.url);
        return;
      }
      if (response.redirected && new URL(response.url).pathname !== window.location.pathname) {
        const html = await response.text();
        const doc = new DOMParser().parseFromString(html, 'text/html');
        const content = doc.querySelector('.page-content') || doc.querySelector('main');
        if (!content) throw new Error('La page demandée est indisponible.');
        openModal(content.cloneNode(true), modalReturnFocus);
        return;
      }
      if (response.redirected && new URL(response.url).href !== window.location.href) {
        window.location.assign(response.url);
        return;
      }

      closeModal(true);
      window.location.reload();
    } catch (error) {
      setFormBusy(form, false);
      showError(error instanceof Error ? error.message : 'Une erreur inattendue est survenue.');
    }
  };

  const toggleMobileListItem = (item) => {
    const expanded = !item.classList.contains('mobile-list-expanded');
    item.classList.toggle('mobile-list-expanded', expanded);
    item.setAttribute('aria-expanded', String(expanded));
    const toggle = item.querySelector('[data-mobile-list-toggle]');
    if (toggle) {
      toggle.setAttribute('aria-expanded', String(expanded));
      const label = toggle.dataset.mobileListLabel || 'cet élément';
      toggle.setAttribute(
        'aria-label',
        `${expanded ? 'Masquer' : 'Afficher'} ${item.matches('.category-settings-row') ? 'les actions' : 'les détails'} de ${label}`,
      );
    }
  };
  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const mobileListItem = event.target.closest('.mobile-list-item');
    if (mobileListItem && sidebarDrawerQuery.matches) {
      const toggle = event.target.closest('[data-mobile-list-toggle]');
      if (toggle) {
        toggleMobileListItem(mobileListItem);
        return;
      }
      if (!event.target.closest('a, button, input, select, textarea, form, label')) {
        toggleMobileListItem(mobileListItem);
        return;
      }
    }

    const row = event.target.closest('tr[data-row-href]');
    if (row && !event.target.closest('a, button, input, select, textarea, form')) {
      window.location.assign(row.dataset.rowHref);
      return;
    }

    const trigger = event.target.closest('[data-modal-template], [data-modal-confirm], [data-close-modal]');
    if (!trigger || !modal || !modalContent) return;
    if (trigger instanceof HTMLTableRowElement
      && event.target.closest('a, button, input, select, textarea, form, label')) return;

    if (trigger.hasAttribute('data-close-modal')) {
      closeModal();
      return;
    }
    if (trigger.dataset.modalConfirm) {
      confirmModal(trigger);
      return;
    }

    const template = document.getElementById(trigger.dataset.modalTemplate);
    if (!(template instanceof HTMLTemplateElement)) return;
    const content = template.content.cloneNode(true);
    if (template.id === 'income-monthly-edit') {
      const form = content.querySelector('[data-income-monthly-form]');
      const source = trigger.dataset.incomeEditSource || '';
      if (form) {
        form.elements.namedItem('income_source').value = source;
        form.elements.namedItem('amount').value = trigger.dataset.incomeEditAmount || '0';
        form.elements.namedItem('received_date').value = trigger.dataset.incomeEditDate || '';
        form.elements.namedItem('source_comment').value = trigger.dataset.incomeEditComment || '';
        const title = content.querySelector('[data-income-edit-title]');
        if (title) title.textContent = `Modifier ${source}`;
      }
    }
    if (template.id === 'income-create') {
      const form = content.querySelector('[data-income-entry-form]');
      if (form) configureIncomeEntry(form);
    }
    if (template.id === 'expense-create') {
      const form = content.querySelector('form');
      if (form) {
        const categoryId = trigger.dataset.expenseCategoryId;
        const monthKey = trigger.dataset.expenseMonth;
        if (categoryId) {
          const categorySelect = form.elements.namedItem('category_id');
          if (categorySelect) categorySelect.value = categoryId;
        }
        if (/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey || '') && monthKey) {
          const monthInput = form.elements.namedItem('month_key');
          const dateInput = form.elements.namedItem('expense_date');
          if (monthInput) monthInput.value = monthKey;
          if (dateInput && !dateInput.value.startsWith(`${monthKey}-`)) {
            dateInput.value = `${monthKey}-01`;
          }
        }
      }
    }
    if (template.id === 'export-confirmation') {
      const year = document.getElementById('export-year')?.value || new Date().getFullYear();
      const heading = content.querySelector('h2');
      const download = content.querySelector('a[href^="/export/"]');
      if (heading) heading.textContent = `Exporter le bilan ${year}`;
      if (download) download.href = `/export/${encodeURIComponent(year)}`;
    }
    if (template.id === 'rent-mark-selected-paid') {
      const selectedIds = Array.from(
        document.querySelectorAll('[data-rent-payment-select]:checked'),
        (checkbox) => checkbox.value,
      );
      const inputs = content.querySelector('[data-rent-selected-inputs]');
      selectedIds.forEach((value) => {
        const input = document.createElement('input');
        input.type = 'hidden';
        input.name = 'obligation_ids';
        input.value = value;
        inputs?.append(input);
      });

      const selectedCount = content.querySelector('[data-rent-selected-count]');
      if (selectedCount) selectedCount.textContent = String(selectedIds.length);
      const selectedLabel = content.querySelector('[data-rent-selected-label]');
      if (selectedLabel) {
        selectedLabel.textContent = selectedIds.length === 1 ? 'loyer sélectionné' : 'loyers sélectionnés';
      }
    }
    openModal(content, trigger);
  });

  const updateExpenseSelection = () => {
    const checkboxes = Array.from(document.querySelectorAll('[data-expense-select]'));
    const selectedCount = checkboxes.filter((checkbox) => checkbox.checked).length;
    const selectAll = document.querySelector('[data-expense-select-all]');
    if (selectAll instanceof HTMLInputElement) {
      selectAll.checked = checkboxes.length > 0 && selectedCount === checkboxes.length;
      selectAll.indeterminate = selectedCount > 0 && selectedCount < checkboxes.length;
    }
    document.querySelectorAll('[data-expense-selection-count]').forEach((counter) => {
      counter.textContent = `${selectedCount} sélectionnée${selectedCount === 1 ? '' : 's'}`;
    });
  };

  document.addEventListener('change', (event) => {
    if (!(event.target instanceof HTMLInputElement)) return;
    if (event.target.matches('[data-expense-select-all]')) {
      document.querySelectorAll('[data-expense-select]').forEach((checkbox) => {
        checkbox.checked = event.target.checked;
      });
    }
    if (event.target.matches('[data-expense-select], [data-expense-select-all]')) {
      updateExpenseSelection();
    }
  });
  updateExpenseSelection();

  document.addEventListener('keydown', (event) => {
    if ((event.key !== 'Enter' && event.key !== ' ') || !(event.target instanceof HTMLTableRowElement)) return;
    const row = event.target;
    if (row.classList.contains('mobile-list-item') && sidebarDrawerQuery.matches) {
      event.preventDefault();
      toggleMobileListItem(row);
      return;
    }
    if (!row.dataset.rowHref && !row.dataset.modalTemplate) return;
    event.preventDefault();
    if (row.dataset.rowHref) {
      window.location.assign(row.dataset.rowHref);
    } else {
      row.click();
    }
  });

  modal?.addEventListener('click', (event) => {
    if (event.target === modal.querySelector('.modal-backdrop')) closeModal();
    const target = event.target;
    if (!(target instanceof HTMLElement)) return;
    if (target.closest('[data-keep-editing]')) {
      closeUnsavedDialog();
    } else if (target.closest('[data-discard-changes]')) {
      closeModal(true);
    }
  });

  modalContent?.addEventListener('input', (event) => {
    const form = event.target.closest('form');
    if (form) form.dataset.modalDirty = 'true';
  });
  modalContent?.addEventListener('change', (event) => {
    const target = event.target;
    const form = target.closest('form');
    if (form) form.dataset.modalDirty = 'true';
    if (target.matches('[data-income-type]')) {
      const incomeForm = target.closest('[data-income-entry-form]');
      if (incomeForm) configureIncomeEntry(incomeForm);
    }
  });
  const syncRentPaymentSelection = () => {
    const checkboxes = Array.from(document.querySelectorAll('[data-rent-payment-select]'));
    const selectedCount = checkboxes.filter((checkbox) => checkbox.checked).length;
    const markSelectedButton = document.querySelector('[data-rent-selected-trigger]');
    const selectAll = document.querySelector('[data-rent-select-all]');
    if (markSelectedButton instanceof HTMLButtonElement) markSelectedButton.disabled = selectedCount === 0;
    if (selectAll instanceof HTMLInputElement) {
      selectAll.checked = checkboxes.length > 0 && selectedCount === checkboxes.length;
      selectAll.indeterminate = selectedCount > 0 && selectedCount < checkboxes.length;
    }
  };
  document.addEventListener('change', (event) => {
    if (!(event.target instanceof HTMLInputElement)) return;
    if (event.target.matches('[data-rent-select-all]')) {
      document.querySelectorAll('[data-rent-payment-select]').forEach((checkbox) => {
        checkbox.checked = event.target.checked;
      });
      syncRentPaymentSelection();
    } else if (event.target.matches('[data-rent-payment-select]')) {
      syncRentPaymentSelection();
    }
  });
  syncRentPaymentSelection();
  modalContent?.addEventListener('submit', (event) => {
    if (!(event.target instanceof HTMLFormElement) || event.target.method.toUpperCase() === 'GET') return;
    event.preventDefault();
    prepareIncomeSubmission(event.target);
    submitModalForm(event.target);
  });

  document.addEventListener('keydown', (event) => {
    if (modal?.classList.contains('open')) {
      if (event.key === 'Escape') {
        event.preventDefault();
        if (unsavedDialog) closeUnsavedDialog();
        else closeModal();
        return;
      }
      if (event.key === 'Tab') {
        const trap = unsavedDialog?.querySelector('.modal-unsaved-panel') || modalPanel;
        const focusable = trap ? focusableElements(trap) : [];
        if (!focusable.length) {
          event.preventDefault();
          trap?.focus();
          return;
        }
        const first = focusable[0];
        const last = focusable[focusable.length - 1];
        if (!trap?.contains(document.activeElement)) {
          event.preventDefault();
          (event.shiftKey ? last : first).focus();
        } else if (event.shiftKey && document.activeElement === first) {
          event.preventDefault();
          last.focus();
        } else if (!event.shiftKey && document.activeElement === last) {
          event.preventDefault();
          first.focus();
        }
      }
      return;
    }

    if (sidebar?.classList.contains('mobile-menu-open')) {
      if (event.key === 'Escape') {
        event.preventDefault();
        setMobileMenu(false);
      } else if (event.key === 'Tab') {
        const focusable = mobileMenu ? focusableElements(mobileMenu) : [];
        if (!focusable.length) return;
        const first = focusable[0];
        const last = focusable[focusable.length - 1];
        if (!mobileMenu?.contains(document.activeElement)) {
          event.preventDefault();
          (event.shiftKey ? last : first).focus();
        } else if (event.shiftKey && document.activeElement === first) {
          event.preventDefault();
          last.focus();
        } else if (!event.shiftKey && document.activeElement === last) {
          event.preventDefault();
          first.focus();
        }
      }
    }
  });

  const liveSearchControllers = new WeakMap();
  const liveFilterControllers = new WeakMap();
  const liveSearchTimers = new WeakMap();
  let globalSearchController;
  let globalSearchTimer;
  const normalizeSearch = (value) => String(value)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLocaleLowerCase();
  const typeLabels = {
    expense: 'Dépense',
    grocery: 'Compte boutique',
    income: 'Recette',
    rent: 'Loyer encaissé',
    savings: 'Épargne',
  };

  const setLiveSearchStatus = (form, message, isError = false) => {
    let status = form.nextElementSibling;
    if (!status?.classList.contains('live-search-status')) {
      status = document.createElement('p');
      status.className = 'live-search-status';
      status.setAttribute('aria-live', 'polite');
      form.insertAdjacentElement('afterend', status);
    }
    status.textContent = message;
    status.hidden = !message;
    status.setAttribute('role', isError ? 'alert' : 'status');
  };

  const formUrl = (form) => {
    const params = new URLSearchParams();
    for (const [name, value] of new FormData(form).entries()) {
      if (typeof value === 'string' && value.trim()) params.set(name, value.trim());
    }
    const url = new URL(form.getAttribute('action') || window.location.href, window.location.href);
    url.search = params.toString();
    return url;
  };

  const filterCurrentPageItems = (query) => {
    const normalizedQuery = normalizeSearch(query);
    const rows = [...document.querySelectorAll('.main-area tbody tr, .page-content tbody tr')]
      .filter((row) => !row.classList.contains('global-search-empty-row'));
    const cards = [...document.querySelectorAll('.income-entry-list .income-entry')];
    if (!normalizedQuery) {
      rows.forEach((row) => { row.hidden = false; });
      cards.forEach((card) => { card.hidden = false; });
      document.querySelectorAll('.global-search-empty-row').forEach((row) => row.remove());
      const dashboardTable = document.getElementById('dashboard-recent-table');
      const dashboardEmpty = document.getElementById('dashboard-search-empty');
      if (dashboardTable && dashboardEmpty) {
        dashboardTable.hidden = false;
        dashboardEmpty.hidden = true;
      }
      return 0;
    }
    let matchCount = 0;
    [...rows, ...cards].forEach((item) => {
      const text = item.dataset.operationSearch || item.textContent;
      const matches = normalizeSearch(text).includes(normalizedQuery);
      item.hidden = !matches;
      if (matches) matchCount += 1;
    });

    const bodies = new Set(rows.map((row) => row.parentElement).filter(Boolean));
    bodies.forEach((body) => {
      let emptyRow = body.querySelector('.global-search-empty-row');
      const visibleRows = [...body.querySelectorAll('tr:not(.global-search-empty-row)')].filter((row) => !row.hidden);
      if (!emptyRow) {
        emptyRow = document.createElement('tr');
        emptyRow.className = 'global-search-empty-row';
        const cell = document.createElement('td');
        cell.colSpan = Math.max(1, body.closest('table')?.querySelectorAll('thead th').length || 1);
        cell.textContent = 'Aucun résultat sur cette page.';
        emptyRow.append(cell);
        body.append(emptyRow);
      }
      emptyRow.hidden = !normalizedQuery || visibleRows.length > 0;
    });

    const dashboardTable = document.getElementById('dashboard-recent-table');
    const dashboardEmpty = document.getElementById('dashboard-search-empty');
    if (dashboardTable && dashboardEmpty) {
      const dashboardRows = [...dashboardTable.querySelectorAll('[data-dashboard-operation]')];
      const dashboardMatches = dashboardRows.filter((row) => !row.hidden).length;
      dashboardTable.hidden = dashboardMatches === 0;
      dashboardEmpty.hidden = !normalizedQuery || dashboardMatches > 0;
    }
    return matchCount;
  };

  const updatePageSearch = async (form) => {
    liveSearchControllers.get(form)?.abort();
    const controller = new AbortController();
    liveSearchControllers.set(form, controller);
    const url = formUrl(form);
    const currentResults = document.querySelector('.page-table-card');
    currentResults?.setAttribute('aria-busy', 'true');
    setLiveSearchStatus(form, 'Recherche en cours…');
    try {
      const response = await fetch(url, {
        headers: { Accept: 'text/html' },
        signal: controller.signal,
      });
      if (!response.ok) throw new Error(`La recherche a échoué (${response.status}).`);
      const page = new DOMParser().parseFromString(await response.text(), 'text/html');
      const nextResults = page.querySelector('.page-table-card');
      if (!currentResults || !nextResults) throw new Error('Les résultats de recherche sont indisponibles.');
      if (liveSearchControllers.get(form) !== controller) return;
      currentResults.replaceWith(nextResults);
      enhanceTables(nextResults);
      enhanceMobileDisclosureCards(nextResults);
      filterCurrentPageItems(document.querySelector('#global-search input')?.value || '');
      window.history.replaceState(window.history.state, '', `${url.pathname}${url.search}${url.hash}`);
      setLiveSearchStatus(form, '');
    } catch (error) {
      if (error.name === 'AbortError' || liveSearchControllers.get(form) !== controller) return;
      console.error(error);
      setLiveSearchStatus(form, 'La recherche est momentanément indisponible. Réessayez.', true);
    } finally {
      currentResults?.removeAttribute('aria-busy');
      document.querySelector('.page-table-card')?.removeAttribute('aria-busy');
    }
  };

  const updatePageFilter = async (form) => {
    liveFilterControllers.get(form)?.abort();
    const controller = new AbortController();
    liveFilterControllers.set(form, controller);
    const selector = form.dataset.liveFilterRoot;
    const currentRoot = selector ? form.closest(selector) : null;
    if (!selector || !currentRoot) {
      setLiveSearchStatus(form, 'Le filtre ne peut pas être appliqué.', true);
      return;
    }
    const globalQuery = document.querySelector('#global-search input')?.value || '';
    const url = formUrl(form);
    currentRoot.setAttribute('aria-busy', 'true');
    setLiveSearchStatus(form, 'Mise à jour des résultats…');
    try {
      const response = await fetch(url, {
        headers: { Accept: 'text/html' },
        signal: controller.signal,
      });
      if (!response.ok) throw new Error(`Le filtre a échoué (${response.status}).`);
      const page = new DOMParser().parseFromString(await response.text(), 'text/html');
      const nextRoot = page.querySelector(selector);
      if (!nextRoot) throw new Error('Les résultats filtrés sont indisponibles.');
      if (liveFilterControllers.get(form) !== controller) return;
      const nextSearchInput = nextRoot.querySelector('#global-search input');
      if (nextSearchInput) nextSearchInput.value = globalQuery;
      currentRoot.replaceWith(nextRoot);
      enhanceTables(nextRoot);
      enhanceMobileDisclosureCards(nextRoot);
      filterCurrentPageItems(globalQuery);
      if (globalQuery && nextSearchInput && document.body.dataset.page === 'overview') {
        runGlobalSearch(nextSearchInput);
      }
      window.history.replaceState(window.history.state, '', `${url.pathname}${url.search}${url.hash}`);
    } catch (error) {
      if (error.name === 'AbortError' || liveFilterControllers.get(form) !== controller) return;
      console.error(error);
      setLiveSearchStatus(form, 'Le filtre est momentanément indisponible. Réessayez.', true);
    } finally {
      currentRoot.removeAttribute('aria-busy');
      document.querySelector(selector)?.removeAttribute('aria-busy');
    }
  };

  const renderGlobalSearchResults = (container, operations, totalCount, query, localMatchCount) => {
    container.replaceChildren();
    if (!operations.length) {
      const message = document.createElement('p');
      message.className = 'global-search-message';
      message.textContent = localMatchCount
        ? 'Les correspondances de cette page sont affichées directement.'
        : 'Aucune opération trouvée.';
      container.append(message);
      return;
    }

    const list = document.createElement('ul');
    list.className = 'global-search-list';
    operations.forEach((operation) => {
      const item = document.createElement('li');
      const link = document.createElement('a');
      link.className = 'global-search-result';
      link.href = operation.href;
      const details = document.createElement('span');
      details.className = 'global-search-result-details';
      const title = document.createElement('strong');
      title.textContent = operation.title;
      const subtitle = document.createElement('small');
      const date = operation.date ? new Date(operation.date) : null;
      const dateLabel = date && Number.isFinite(date.getTime()) ? date.toLocaleDateString('fr-FR') : '';
      subtitle.textContent = [operation.category, typeLabels[operation.type] || 'Opération', dateLabel]
        .filter(Boolean)
        .join(' · ');
      details.append(title, subtitle);
      const amount = document.createElement('strong');
      amount.className = 'global-search-result-amount';
      amount.textContent = `${Number(operation.amount).toLocaleString('fr-FR')} FCFA`;
      link.append(details, amount);
      item.append(link);
      list.append(item);
    });
    container.append(list);
    if (totalCount > operations.length) {
      const more = document.createElement('a');
      more.className = 'global-search-more';
      more.href = `/history?search=${encodeURIComponent(query)}`;
      more.textContent = `Voir les ${totalCount - operations.length} autres résultats dans l’historique`;
      container.append(more);
    }
  };

  const runGlobalSearch = async (input) => {
    const query = input.value.trim();
    const form = input.closest('#global-search');
    const results = document.getElementById('global-search-results');
    if (!form || !results) return;
    globalSearchController?.abort();
    if (!query) {
      results.replaceChildren();
      results.hidden = true;
      form.setAttribute('aria-expanded', 'false');
      filterCurrentPageItems('');
      return;
    }
    const localMatchCount = filterCurrentPageItems(query);
    if (document.body.dataset.page !== 'overview') {
      results.replaceChildren();
      results.hidden = true;
      form.setAttribute('aria-expanded', 'false');
      return;
    }
    const controller = new AbortController();
    globalSearchController = controller;
    results.replaceChildren();
    const loading = document.createElement('p');
    loading.className = 'global-search-message';
    loading.textContent = 'Recherche en cours…';
    results.append(loading);
    results.hidden = false;
    form.setAttribute('aria-expanded', 'true');
    try {
      const url = new URL('/history', window.location.origin);
      url.searchParams.set('format', 'json');
      url.searchParams.set('search', query);
      const response = await fetch(url, {
        headers: { Accept: 'application/json' },
        signal: controller.signal,
      });
      if (!response.ok) throw new Error(`La recherche a échoué (${response.status}).`);
      const data = await response.json();
      if (globalSearchController !== controller || input.value.trim() !== query) return;
      renderGlobalSearchResults(results, data.operations, data.totalCount, query, localMatchCount);
    } catch (error) {
      if (error.name === 'AbortError' || globalSearchController !== controller) return;
      console.error(error);
      results.replaceChildren();
      const message = document.createElement('p');
      message.className = 'global-search-message';
      message.setAttribute('role', 'alert');
      message.textContent = 'La recherche est momentanément indisponible. Réessayez.';
      results.append(message);
    }
  };

  document.addEventListener('submit', (event) => {
    if (!(event.target instanceof HTMLFormElement)) return;
    const form = event.target;
    if (form.id === 'global-search') {
      event.preventDefault();
      window.clearTimeout(globalSearchTimer);
      const input = form.querySelector('input[name="search"]');
      if (input) runGlobalSearch(input);
      return;
    }
    if (!form.matches('[data-live-filter], [data-live-search]')) return;
    event.preventDefault();
    const searchInput = form.querySelector('input[type="search"][name="search"]');
    const liveSearchSubmit = form.dataset.liveSearchSubmit === 'true';
    delete form.dataset.liveSearchSubmit;
    if (searchInput && (liveSearchSubmit || (!event.submitter && document.activeElement === searchInput))) {
      updatePageSearch(form);
    } else if (form.matches('[data-live-filter]')) {
      updatePageFilter(form);
    } else {
      updatePageSearch(form);
    }
  });

  document.addEventListener('input', (event) => {
    if (!(event.target instanceof HTMLInputElement)) return;
    const input = event.target;
    if (input.matches('[data-category-option-search]')) {
      const searchableCategory = input.closest('[data-searchable-category]');
      const select = input.closest('form')?.querySelector('select[name="category"], select[name="category_id"]');
      if (!searchableCategory && !(select instanceof HTMLSelectElement)) return;
      const normalizedQuery = input.value
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toLocaleLowerCase('fr')
        .trim()
        .split(/\s+/)
        .filter(Boolean);
      let visibleCount = 0;
      if (searchableCategory) {
        searchableCategory.querySelectorAll('[data-category-option]').forEach((option) => {
          const normalizedName = option.textContent
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .toLocaleLowerCase('fr');
          const matches = normalizedQuery.every((term) => normalizedName.includes(term));
          option.hidden = !matches;
          if (matches) visibleCount += 1;
        });
        const status = searchableCategory.querySelector('[data-category-search-status]');
        if (status) {
          status.textContent = normalizedQuery.length
            ? visibleCount
              ? `${visibleCount} catégorie${visibleCount > 1 ? 's' : ''} correspondante${visibleCount > 1 ? 's' : ''}.`
              : 'Aucune catégorie correspondante.'
            : '';
        }
        return;
      }
      if (!(select instanceof HTMLSelectElement)) return;
      Array.from(select.options).forEach((option, index) => {
        if (index === 0) {
          option.hidden = false;
          return;
        }
        const normalizedName = option.textContent
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .toLocaleLowerCase('fr');
        const matches = normalizedQuery.every((term) => normalizedName.includes(term));
        option.hidden = !matches && option.value !== select.value;
        if (matches) visibleCount += 1;
      });
      const status = input.closest('label')?.querySelector('[data-category-search-status]');
      if (status) {
        status.textContent = normalizedQuery.length
          ? visibleCount
            ? `${visibleCount} catégorie${visibleCount > 1 ? 's' : ''} correspondante${visibleCount > 1 ? 's' : ''}.`
            : 'Aucune catégorie correspondante.'
          : '';
      }
      return;
    }
    if (input.matches('#global-search input[name="search"]')) {
      globalSearchController?.abort();
      window.clearTimeout(globalSearchTimer);
      if (!input.value.trim()) {
        runGlobalSearch(input);
        return;
      }
      filterCurrentPageItems(input.value);
      if (document.body.dataset.page !== 'overview') {
        const results = document.getElementById('global-search-results');
        results?.replaceChildren();
        if (results) results.hidden = true;
        input.closest('#global-search')?.setAttribute('aria-expanded', 'false');
        return;
      }
      const results = document.getElementById('global-search-results');
      const form = input.closest('#global-search');
      if (results) {
        results.replaceChildren();
        const loading = document.createElement('p');
        loading.className = 'global-search-message';
        loading.textContent = 'Recherche en cours…';
        results.append(loading);
        results.hidden = false;
        form?.setAttribute('aria-expanded', 'true');
      }
      globalSearchTimer = window.setTimeout(() => runGlobalSearch(input), 250);
      return;
    }
    const form = input.closest('form[data-live-search]');
    if (!form || input.name !== 'search') return;
    if (form.matches('[data-expense-list-search]')) {
      const filterSearch = document.querySelector('.expense-month-filter input[name="search"]');
      if (filterSearch instanceof HTMLInputElement) filterSearch.value = input.value;
    }
    liveSearchControllers.get(form)?.abort();
    window.clearTimeout(liveSearchTimers.get(form));
    form.dataset.liveSearchSubmit = 'true';
    liveSearchTimers.set(form, window.setTimeout(() => {
      if (form.isConnected) form.requestSubmit();
    }, 300));
  });

  document.addEventListener('keydown', (event) => {
    if (!(event.target instanceof HTMLInputElement)
      || !event.target.matches('[data-category-option-search]')) return;
    const searchableCategory = event.target.closest('[data-searchable-category]');
    if (event.key === 'Enter') {
      const matchingOptions = searchableCategory
        ? Array.from(searchableCategory.querySelectorAll('[data-category-option]'))
          .filter((option) => !option.hidden)
        : [];
      event.preventDefault();
      if (matchingOptions.length === 1) matchingOptions[0].click();
      return;
    }
    if (event.key === 'Escape' && searchableCategory) {
      const trigger = searchableCategory.querySelector('[data-category-select-trigger]');
      const menu = searchableCategory.querySelector('[data-category-select-menu]');
      if (!(trigger instanceof HTMLButtonElement) || !(menu instanceof HTMLElement)) return;
      event.preventDefault();
      menu.hidden = true;
      trigger.setAttribute('aria-expanded', 'false');
      trigger.focus();
    }
  });

  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const option = event.target.closest('[data-category-option]');
    if (option) {
      const searchableCategory = option.closest('[data-searchable-category]');
      const select = searchableCategory?.querySelector('[data-category-select-native]');
      const value = searchableCategory?.querySelector('[data-category-select-value]');
      const trigger = searchableCategory?.querySelector('[data-category-select-trigger]');
      const menu = searchableCategory?.querySelector('[data-category-select-menu]');
      if (!(select instanceof HTMLSelectElement)
        || !(value instanceof HTMLElement)
        || !(trigger instanceof HTMLButtonElement)
        || !(menu instanceof HTMLElement)
        || !(option instanceof HTMLButtonElement)) return;
      select.value = option.dataset.categoryValue || '';
      value.textContent = option.textContent.trim();
      trigger.setAttribute('aria-label', `Catégorie : ${value.textContent}`);
      searchableCategory.querySelectorAll('[data-category-option]').forEach((item) => {
        item.setAttribute('aria-selected', String(item === option));
      });
      menu.hidden = true;
      trigger.setAttribute('aria-expanded', 'false');
      select.dispatchEvent(new Event('change', { bubbles: true }));
      trigger.focus();
      return;
    }

    const trigger = event.target.closest('[data-category-select-trigger]');
    if (trigger instanceof HTMLButtonElement) {
      const searchableCategory = trigger.closest('[data-searchable-category]');
      const menu = searchableCategory?.querySelector('[data-category-select-menu]');
      const search = searchableCategory?.querySelector('[data-category-option-search]');
      if (!(menu instanceof HTMLElement) || !(search instanceof HTMLInputElement)) return;
      const shouldOpen = menu.hidden;
      document.querySelectorAll('[data-searchable-category] [data-category-select-menu]').forEach((openMenu) => {
        openMenu.hidden = true;
        openMenu.closest('[data-searchable-category]')
          ?.querySelector('[data-category-select-trigger]')
          ?.setAttribute('aria-expanded', 'false');
      });
      if (shouldOpen) {
        menu.hidden = false;
        trigger.setAttribute('aria-expanded', 'true');
        search.value = '';
        search.dispatchEvent(new Event('input', { bubbles: true }));
        search.focus();
      }
      return;
    }

    if (!event.target.closest('[data-searchable-category]')) {
      document.querySelectorAll('[data-searchable-category] [data-category-select-menu]').forEach((menu) => {
        menu.hidden = true;
        menu.closest('[data-searchable-category]')
          ?.querySelector('[data-category-select-trigger]')
          ?.setAttribute('aria-expanded', 'false');
      });
    }
  });

  document.addEventListener('change', (event) => {
    if (!(event.target instanceof Element) || !event.target.matches('select, input[type="month"], input[type="date"], input[type="number"]')) return;
    const form = event.target.closest('form[data-live-filter]');
    if (event.target.matches('select[name="category"], select[name="category_id"]')) {
      const categoryForm = event.target.closest('form');
      const alias = categoryForm?.querySelector('input[name="category_alias"]');
      if (alias instanceof HTMLInputElement) alias.value = '';
      const categorySearch = categoryForm?.querySelector('[data-category-option-search]');
      if (categorySearch instanceof HTMLInputElement && categorySearch.value) {
        categorySearch.value = '';
        categorySearch.dispatchEvent(new Event('input', { bubbles: true }));
      }
    }
    if (form) form.requestSubmit();
  });

  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const button = event.target.closest('[data-expense-month-offset], [data-expense-current-month]');
    if (!(button instanceof HTMLButtonElement)) return;
    const form = button.closest('form[data-expense-month-filter]');
    const monthInput = form?.querySelector('input[type="month"][name="month"]');
    if (!(form instanceof HTMLFormElement) || !(monthInput instanceof HTMLInputElement)) return;

    const selected = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(monthInput.value);
    const baseYear = selected ? Number(selected[1]) : new Date().getFullYear();
    const baseMonth = selected ? Number(selected[2]) - 1 : new Date().getMonth();
    const target = button.hasAttribute('data-expense-current-month')
      ? new Date()
      : new Date(baseYear, baseMonth + Number(button.dataset.expenseMonthOffset), 1);
    monthInput.value = `${target.getFullYear()}-${String(target.getMonth() + 1).padStart(2, '0')}`;
    form.requestSubmit();
  });

  const openMonthPicker = (input) => {
    if (!(input instanceof HTMLInputElement) || input.disabled || input.readOnly) return;
    if (typeof input.showPicker === 'function') {
      input.showPicker();
    } else {
      input.focus();
      input.click();
    }
  };
  document.addEventListener('click', (event) => {
    if (!(event.target instanceof Element)) return;
    const label = event.target.closest('label');
    const monthPicker = event.target.closest('.month-picker');
    const input = monthPicker?.querySelector('input[type="month"]')
      || label?.querySelector('input[type="month"]')
      || (label?.htmlFor ? document.getElementById(label.htmlFor) : null);
    if (!(input instanceof HTMLInputElement) || input.type !== 'month' || input.contains(event.target)) return;
    openMonthPicker(input);
    if (label) event.preventDefault();
  });

  document.addEventListener('keydown', (event) => {
    if (!(event.target instanceof HTMLInputElement) || !event.target.matches('#global-search input[name="search"]')) return;
    if (event.key === 'Escape') {
      const form = event.target.closest('#global-search');
      const results = document.getElementById('global-search-results');
      if (results) results.hidden = true;
      form?.setAttribute('aria-expanded', 'false');
    }
  });

  const requestedModalId = new URLSearchParams(window.location.search).get('open');
  const requestedModalTemplate = requestedModalId ? document.getElementById(requestedModalId) : null;
  if (requestedModalTemplate instanceof HTMLTemplateElement) {
    const trigger = [...document.querySelectorAll('[data-modal-template]')]
      .find((element) => element.dataset.modalTemplate === requestedModalId);
    const url = new URL(window.location.href);
    url.searchParams.delete('open');
    window.history.replaceState(window.history.state, '', `${url.pathname}${url.search}${url.hash}`);
    openModal(requestedModalTemplate.content.cloneNode(true), trigger || null);
  }
})();
