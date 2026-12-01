// ============================================================================
// CHOCONOTA 2.0 - CONTROLE DE VENDAS, PROMOÇÕES E PAGAMENTOS PARCIAIS
// ============================================================================

const STORAGE_KEYS = {
  RECORDS: 'choconota_records_v1',
  PRICES: 'choconota_prices_v2',
  WEBHOOK_URL: 'choconota_sheets_url_v1',
  PIX_KEY: 'choconota_pix_key_v1',
  AUTH_HASH: 'choconota_auth_hash_v1',
  AUTH_SESSION: 'choconota_auth_session_v1'
};

// URL da Planilha Google criptografada (só é descriptografada ao digitar o login e senha corretos)
const ENCRYPTED_DEFAULT_URL =
  'a4dac6f206e65ac744026f6c7aa495fdd92147519758ac757d59d852b9aa9adeac886a11d200c7598ce5138294b9a06dc3a269a2f7d9931bf4b1986a0f7573d87471ab43c91a50d872d40ad127920f84d77fc36c0de415832b03c4524c15b55833b4c2d69a7a9731fa181bef4b7a4a07';

// Hash SHA-256 padrão para autenticação (a senha nunca fica exposta em texto puro)
const DEFAULT_AUTH_HASH =
  'fbed72fdc17a21906cb23d6929f7395a337ecc102a1853b614ca3d22b56e695e';

// Catálogo principal de produtos
const CATALOG_PRODUCTS = [
  { id: 'trufa', name: 'Trufa', emoji: '🍬', defaultPrice: 5.00 },
  { id: 'cone', name: 'Cone Recheado', emoji: '🍦', defaultPrice: 8.00 },
  { id: 'salada', name: 'Salada de Fruta', emoji: '🍓', defaultPrice: 10.00 },
  { id: 'sanduiche', name: 'Sanduíche Natural', emoji: '🥪', defaultPrice: 10.00 },
  { id: 'suco', name: 'Suco', emoji: '🧃', defaultPrice: 6.00 }
];

const DEFAULT_PRICES = CATALOG_PRODUCTS.reduce((acc, item) => {
  acc[item.id] = item.defaultPrice;
  return acc;
}, {});

let state = {
  isAuthenticated: false,
  authHash: DEFAULT_AUTH_HASH,
  records: [],
  prices: { ...DEFAULT_PRICES },
  // Quantidades e preços unitários (inclusive promocionais) na venda atual
  formCatalog: {},
  // Lista de itens do campo aberto ("Vendeu algo diferente?")
  formCustomItems: [],
  webhookUrl: '',
  pixKey: '',
  isSyncing: false,
  personFilter: 'PENDENTE',
  personSearch: '',
  historyFilter: 'TODOS',
  historySearch: '',
  customTotalTouched: false,
  // Contexto do modal de pagamento parcial (pode ser por pessoa ou por registro específico)
  partialModalTarget: null
};

// Código do Google Apps Script atualizado para o botão "Copiar Código"
const APPS_SCRIPT_CODE = `const SHEET_VENDAS = 'Vendas';
const SHEET_RESUMO = 'Resumo Devedores';

function getOrCreateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetVendas = ss.getSheetByName(SHEET_VENDAS);
  if (!sheetVendas) sheetVendas = ss.insertSheet(SHEET_VENDAS);
  if (sheetVendas.getLastRow() === 0) {
    const headers = ['ID','Data','Horário','Nome da Pessoa','Descrição Produtos','Qtd Trufas','Qtd Cones','Quantidade Total','Sabor / Observação','Valor Total (R$)','Status / Abatimento'];
    sheetVendas.appendRow(headers);
    sheetVendas.getRange(1, 1, 1, headers.length).setBackground('#4E2618').setFontColor('#FFFFFF').setFontWeight('bold');
    sheetVendas.setFrozenRows(1);
  }
  let sheetResumo = ss.getSheetByName(SHEET_RESUMO);
  if (!sheetResumo) sheetResumo = ss.insertSheet(SHEET_RESUMO);
  return { ss, sheetVendas, sheetResumo };
}

function parsePaidAmountFromStatus(statusStr, totalValue) {
  const s = String(statusStr || 'PENDENTE').trim();
  if (s === 'PAGO') return totalValue;
  const match = s.match(/PARCIAL\\s*\\(Pago:\\s*([\\d.,]+)\\)/i);
  if (match) return parseFloat(match[1].replace(',', '.')) || 0;
  return 0;
}

function doGet() {
  try {
    const { sheetVendas } = getOrCreateSheets();
    const rows = sheetVendas.getDataRange().getDisplayValues();
    const records = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r[0]) continue;
      const totalValue = parseFloat(String(r[9]).replace('R$','').replace(/\\./g,'').replace(',','.').trim()) || 0;
      const rawStatus = String(r[10] || 'PENDENTE');
      const paidAmount = parsePaidAmountFromStatus(rawStatus, totalValue);
      const cleanStatus = rawStatus.startsWith('PARCIAL') ? 'PARCIAL' : (rawStatus === 'PAGO' ? 'PAGO' : 'PENDENTE');
      records.push({
        id: String(r[0]), date: String(r[1]), time: String(r[2]),
        customerName: String(r[3]), productDesc: String(r[4]),
        qtyTrufa: Number(r[5]) || 0, qtyCone: Number(r[6]) || 0,
        totalQty: Number(r[7]) || 0, flavorNotes: String(r[8] || ''),
        totalValue, paidAmount, status: cleanStatus
      });
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true, records })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse(e.postData.contents);
    const { sheetVendas, sheetResumo } = getOrCreateSheets();
    if (payload.action === 'SYNC_ALL' && Array.isArray(payload.records)) {
      writeAllRecords(sheetVendas, payload.records);
      rebuildResumoSheet(sheetResumo, payload.records);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function formatRowValues(rec) {
  const totalVal = Number(rec.totalValue) || 0;
  const paidVal = rec.status === 'PAGO' ? totalVal : (Number(rec.paidAmount) || 0);
  let statusCell = rec.status || 'PENDENTE';
  if (paidVal > 0 && paidVal < totalVal) {
    statusCell = 'PARCIAL (Pago: ' + paidVal.toFixed(2).replace('.', ',') + ')';
  }
  return [rec.id, rec.date, rec.time, rec.customerName, rec.productDesc, Number(rec.qtyTrufa)||0, Number(rec.qtyCone)||0, Number(rec.totalQty)||0, rec.flavorNotes||'', totalVal, statusCell];
}

function writeAllRecords(sheet, records) {
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).clearContent();
  if (records.length === 0) return;
  const rows = records.map(formatRowValues);
  sheet.getRange(2, 1, rows.length, 11).setValues(rows);
  sheet.getRange(2, 10, rows.length, 1).setNumberFormat('R$ #,##0.00');
  sheet.autoResizeColumns(1, 11);
}

function rebuildResumoSheet(sheetResumo, records) {
  sheetResumo.clear();
  const headers = ['Nome da Pessoa','Falta Pagar (Saldo Devedor)','Total Já Pago','Total Comprado','Qtd Itens Pendentes','Situação'];
  sheetResumo.appendRow(headers);
  sheetResumo.getRange(1, 1, 1, headers.length).setBackground('#4E2618').setFontColor('#FFFFFF').setFontWeight('bold');
  sheetResumo.setFrozenRows(1);
  const map = {};
  records.forEach(r => {
    const key = (r.customerName || 'Sem Nome').trim().toLowerCase();
    if (!map[key]) map[key] = { name: (r.customerName || 'Sem Nome').trim(), remainingDebt: 0, paidTotal: 0, boughtTotal: 0, pendingItemsQty: 0 };
    const totalVal = Number(r.totalValue) || 0;
    const paidVal = r.status === 'PAGO' ? totalVal : Math.min(totalVal, Math.max(0, Number(r.paidAmount) || 0));
    const remVal = Math.max(0, totalVal - paidVal);
    map[key].boughtTotal += totalVal;
    map[key].paidTotal += paidVal;
    map[key].remainingDebt += remVal;
    if (remVal > 0) map[key].pendingItemsQty += Number(r.totalQty) || 0;
  });
  const rows = Object.values(map).sort((a,b) => b.remainingDebt - a.remainingDebt).map(p => [p.name, p.remainingDebt, p.paidTotal, p.boughtTotal, p.pendingItemsQty, p.remainingDebt > 0.005 ? 'DEVENDO' : 'QUITADO']);
  if (rows.length > 0) {
    sheetResumo.getRange(2, 1, rows.length, headers.length).setValues(rows);
    sheetResumo.getRange(2, 2, rows.length, 3).setNumberFormat('R$ #,##0.00');
    sheetResumo.autoResizeColumns(1, headers.length);
  }
}`;

// ============================================================================
// INICIALIZAÇÃO E AUTENTICAÇÃO
// ============================================================================
document.addEventListener('DOMContentLoaded', () => {
  loadLocalState();
  resetFormCatalogState();
  bindAuthEvents();
  bindEvents();
  initClock();
  checkInitialAuth();
});

function normalizeRecord(r) {
  const totalValue = Number(r.totalValue) || 0;
  const rawStatus = String(r.status || 'PENDENTE').trim();
  let paidAmount = typeof r.paidAmount === 'number' ? r.paidAmount : undefined;

  // Se veio da Planilha Google com status codificado "PARCIAL (Pago: 10,00)"
  if (paidAmount === undefined) {
    if (rawStatus === 'PAGO') {
      paidAmount = totalValue;
    } else {
      const match = rawStatus.match(/PARCIAL\s*\(Pago:\s*([\d.,]+)\)/i);
      if (match) {
        paidAmount = parseFloat(match[1].replace(',', '.')) || 0;
      } else {
        paidAmount = 0;
      }
    }
  }

  paidAmount = Math.min(totalValue, Math.max(0, Number(paidAmount) || 0));
  let cleanStatus = 'PENDENTE';
  if (totalValue > 0 && paidAmount >= totalValue - 0.005) {
    cleanStatus = 'PAGO';
    paidAmount = totalValue;
  } else if (paidAmount > 0.005) {
    cleanStatus = 'PARCIAL';
  }

  return {
    ...r,
    totalValue,
    paidAmount,
    status: cleanStatus
  };
}

function getRecordRemaining(r) {
  const total = Number(r.totalValue) || 0;
  if (r.status === 'PAGO') return 0;
  const paid = Math.min(total, Math.max(0, Number(r.paidAmount) || 0));
  return Math.max(0, +(total - paid).toFixed(2));
}

function getRecordPaid(r) {
  const total = Number(r.totalValue) || 0;
  if (r.status === 'PAGO') return total;
  return Math.min(total, Math.max(0, Number(r.paidAmount) || 0));
}

function loadLocalState() {
  try {
    const savedHash = localStorage.getItem(STORAGE_KEYS.AUTH_HASH);
    if (savedHash) {
      state.authHash = savedHash;
    }

    const savedRecords = localStorage.getItem(STORAGE_KEYS.RECORDS);
    if (savedRecords) {
      const parsedRecords = JSON.parse(savedRecords);
      if (Array.isArray(parsedRecords)) {
        state.records = parsedRecords.map(normalizeRecord);
      }
    }

    // Migração suave de preços antigos v1 -> v2
    const savedPricesV2 = localStorage.getItem(STORAGE_KEYS.PRICES);
    const savedPricesV1 = localStorage.getItem('choconota_prices_v1');
    const rawPrices = savedPricesV2 || savedPricesV1;
    if (rawPrices) {
      const parsed = JSON.parse(rawPrices);
      CATALOG_PRODUCTS.forEach(p => {
        const val = Number(parsed[p.id]);
        state.prices[p.id] = !isNaN(val) && val >= 0 ? val : p.defaultPrice;
      });
    }

    const savedUrl = localStorage.getItem(STORAGE_KEYS.WEBHOOK_URL);
    if (savedUrl && savedUrl.trim()) {
      state.webhookUrl = savedUrl.trim();
    }

    const savedPix = localStorage.getItem(STORAGE_KEYS.PIX_KEY);
    if (savedPix) {
      state.pixKey = savedPix.trim();
    }
  } catch (e) {
    console.error('Erro ao carregar dados locais:', e);
  }
}

function resetFormCatalogState() {
  state.formCatalog = {};
  CATALOG_PRODUCTS.forEach(p => {
    state.formCatalog[p.id] = {
      qty: 0,
      unitPrice: state.prices[p.id]
    };
  });
  state.formCustomItems = [];
}

function decryptUrl(hex, keyStreamSeed) {
  let keyHex = '';
  let counter = 0;
  while (keyHex.length < hex.length) {
    keyHex += sha256(keyStreamSeed + ':' + counter++);
  }
  let out = '';
  for (let i = 0; i < hex.length; i += 2) {
    const k = parseInt(keyHex.substr(i, 2), 16);
    const c = parseInt(hex.substr(i, 2), 16) ^ k;
    out += String.fromCharCode(c);
  }
  return out;
}

function checkInitialAuth() {
  const savedSession =
    localStorage.getItem(STORAGE_KEYS.AUTH_SESSION) ||
    sessionStorage.getItem(STORAGE_KEYS.AUTH_SESSION);

  if (savedSession && savedSession === state.authHash) {
    unlockApp();
  } else {
    lockApp();
  }
}

function bindAuthEvents() {
  const loginForm = document.getElementById('loginForm');
  const btnTogglePass = document.getElementById('btnTogglePass');
  const passInput = document.getElementById('loginPassword');
  const btnLogout = document.getElementById('btnLogout');

  btnTogglePass.addEventListener('click', () => {
    const isPassword = passInput.type === 'password';
    passInput.type = isPassword ? 'text' : 'password';
    btnTogglePass.textContent = isPassword ? '🙈' : '👁️';
  });

  loginForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const user = document.getElementById('loginUsername').value.trim().toLowerCase();
    const pass = document.getElementById('loginPassword').value;
    const remember = document.getElementById('rememberMe').checked;
    const errorEl = document.getElementById('loginErrorMsg');

    const seed = `${user}:${pass}`;
    const candidateHash = sha256(seed);

    if (candidateHash === state.authHash) {
      errorEl.classList.add('hidden');

      if (!state.webhookUrl && candidateHash === DEFAULT_AUTH_HASH) {
        const unlockedUrl = decryptUrl(ENCRYPTED_DEFAULT_URL, seed);
        if (unlockedUrl.startsWith('https://')) {
          state.webhookUrl = unlockedUrl;
          localStorage.setItem(STORAGE_KEYS.WEBHOOK_URL, unlockedUrl);
        }
      }

      if (remember) {
        localStorage.setItem(STORAGE_KEYS.AUTH_SESSION, candidateHash);
      } else {
        sessionStorage.setItem(STORAGE_KEYS.AUTH_SESSION, candidateHash);
      }
      document.getElementById('loginPassword').value = '';
      unlockApp();
      showToast('🔓 Bem-vindo ao ChocoNota!');
    } else {
      errorEl.classList.remove('hidden');
    }
  });

  btnLogout.addEventListener('click', () => {
    localStorage.removeItem(STORAGE_KEYS.AUTH_SESSION);
    sessionStorage.removeItem(STORAGE_KEYS.AUTH_SESSION);
    lockApp();
    showToast('🔒 Sistema bloqueado com segurança.');
  });
}

function unlockApp() {
  state.isAuthenticated = true;
  document.getElementById('loginScreen').classList.add('hidden');
  document.getElementById('appShell').classList.remove('hidden');

  renderCatalogGrid();
  renderCustomItemsRows();
  renderSettingsPriceInputs();
  recalculateFormTotal();
  renderAll();

  if (state.webhookUrl) {
    pullFromGoogleSheets(false);
  }
}

function lockApp() {
  state.isAuthenticated = false;
  document.getElementById('appShell').classList.add('hidden');
  document.getElementById('settingsModal').classList.add('hidden');
  document.getElementById('partialPaymentModal').classList.add('hidden');
  document.getElementById('loginScreen').classList.remove('hidden');
  document.getElementById('loginUsername').focus();
}

function saveLocalRecords() {
  localStorage.setItem(STORAGE_KEYS.RECORDS, JSON.stringify(state.records));
}

function initClock() {
  const clockEl = document.getElementById('liveClock');
  const update = () => {
    const now = new Date();
    const dateStr = now.toLocaleDateString('pt-BR');
    const timeStr = now.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    clockEl.textContent = `${dateStr} • ${timeStr}`;
  };
  update();
  setInterval(update, 15000);
}

// ============================================================================
// CATÁLOGO DE PRODUTOS E CAMPO ABERTO (OUTROS ITENS)
// ============================================================================
function renderCatalogGrid() {
  const grid = document.getElementById('catalogGrid');
  if (!grid) return;

  grid.innerHTML = CATALOG_PRODUCTS.map(prod => {
    const itemState = state.formCatalog[prod.id] || { qty: 0, unitPrice: state.prices[prod.id] };
    const hasQty = itemState.qty > 0;
    const basePrice = state.prices[prod.id];
    const isPromo = hasQty && Math.abs(itemState.unitPrice - basePrice) > 0.005;

    return `
      <div class="product-counter-card ${hasQty ? 'has-qty' : ''}" id="card_${prod.id}">
        <div class="product-card-main">
          <div class="product-info">
            <span class="product-emoji">${prod.emoji}</span>
            <div>
              <strong>${escapeHtml(prod.name)}</strong>
              <span class="product-price">
                Padrão: ${formatCurrency(basePrice)} un.
                ${isPromo ? ` • 🏷️ Promo: ${formatCurrency(itemState.unitPrice)}` : ''}
              </span>
            </div>
          </div>
          <div class="stepper">
            <button type="button" class="stepper-btn minus" data-product="${prod.id}" aria-label="Diminuir ${escapeHtml(prod.name)}">−</button>
            <input type="number" value="${itemState.qty}" min="0" max="999" readonly class="stepper-input" />
            <button type="button" class="stepper-btn plus" data-product="${prod.id}" aria-label="Aumentar ${escapeHtml(prod.name)}">+</button>
          </div>
        </div>
        ${hasQty ? `
          <div class="product-promo-row">
            <span>🏷️ Valor un. nesta venda (Promoção/Ajuste):</span>
            <div class="promo-price-input-wrap">
              <span>R$</span>
              <input
                type="number"
                step="0.50"
                min="0"
                class="promo-unit-input"
                data-product-price="${prod.id}"
                value="${Number(itemState.unitPrice).toFixed(2)}"
                aria-label="Valor unitário de ${escapeHtml(prod.name)} nesta venda"
              />
            </div>
          </div>
        ` : ''}
      </div>
    `;
  }).join('');

  // Eventos dos botões + e -
  grid.querySelectorAll('.stepper-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const prodId = btn.dataset.product;
      const isPlus = btn.classList.contains('plus');
      const entry = state.formCatalog[prodId];
      if (!entry) return;

      entry.qty = isPlus ? entry.qty + 1 : Math.max(0, entry.qty - 1);
      if (entry.qty === 0) {
        entry.unitPrice = state.prices[prodId];
      }
      state.customTotalTouched = false;
      renderCatalogGrid();
      recalculateFormTotal();
    });
  });

  // Eventos de alteração do preço unitário promocional na hora da venda
  grid.querySelectorAll('.promo-unit-input').forEach(input => {
    input.addEventListener('input', () => {
      const prodId = input.dataset.productPrice;
      const val = parseFloat(input.value);
      if (state.formCatalog[prodId]) {
        state.formCatalog[prodId].unitPrice = isNaN(val) || val < 0 ? 0 : val;
        state.customTotalTouched = false;
        recalculateFormTotal();
      }
    });
  });
}

function renderCustomItemsRows() {
  const container = document.getElementById('customItemsContainer');
  if (!container) return;

  if (state.formCustomItems.length === 0) {
    container.innerHTML = '';
    return;
  }

  container.innerHTML = state.formCustomItems.map((item, idx) => `
    <div class="custom-item-row" data-idx="${idx}">
      <input
        type="text"
        class="input-field custom-name-input"
        placeholder="O que vendeu? (Ex: Bolo)"
        value="${escapeHtml(item.name)}"
        data-idx="${idx}"
      />
      <input
        type="number"
        min="1"
        max="999"
        class="input-field custom-qty-input"
        placeholder="Qtd"
        value="${item.qty}"
        data-idx="${idx}"
        title="Quantidade"
      />
      <input
        type="number"
        step="0.50"
        min="0"
        class="input-field custom-price-input"
        placeholder="R$ Un."
        value="${item.unitPrice !== '' ? item.unitPrice : ''}"
        data-idx="${idx}"
        title="Valor Unitário (R$)"
      />
      <button type="button" class="btn-remove-custom" data-idx="${idx}" title="Remover item">✕</button>
    </div>
  `).join('');

  container.querySelectorAll('.custom-name-input').forEach(inp => {
    inp.addEventListener('input', () => {
      const i = Number(inp.dataset.idx);
      state.formCustomItems[i].name = inp.value;
      recalculateFormTotal();
    });
  });

  container.querySelectorAll('.custom-qty-input').forEach(inp => {
    inp.addEventListener('input', () => {
      const i = Number(inp.dataset.idx);
      state.formCustomItems[i].qty = Math.max(1, parseInt(inp.value, 10) || 1);
      state.customTotalTouched = false;
      recalculateFormTotal();
    });
  });

  container.querySelectorAll('.custom-price-input').forEach(inp => {
    inp.addEventListener('input', () => {
      const i = Number(inp.dataset.idx);
      state.formCustomItems[i].unitPrice = inp.value === '' ? '' : Math.max(0, parseFloat(inp.value) || 0);
      state.customTotalTouched = false;
      recalculateFormTotal();
    });
  });

  container.querySelectorAll('.btn-remove-custom').forEach(btn => {
    btn.addEventListener('click', () => {
      const i = Number(btn.dataset.idx);
      state.formCustomItems.splice(i, 1);
      state.customTotalTouched = false;
      renderCustomItemsRows();
      recalculateFormTotal();
    });
  });
}

function renderSettingsPriceInputs() {
  const container = document.getElementById('settingsPricesContainer');
  if (!container) return;

  container.innerHTML = CATALOG_PRODUCTS.map(prod => `
    <div class="form-group" style="margin-bottom:4px;">
      <label for="settingPrice_${prod.id}">${prod.emoji} ${escapeHtml(prod.name)} (R$)</label>
      <input
        type="number"
        id="settingPrice_${prod.id}"
        data-setting-price="${prod.id}"
        step="0.50"
        min="0"
        class="input-field"
        value="${Number(state.prices[prod.id]).toFixed(2)}"
      />
    </div>
  `).join('');
}

// ============================================================================
// EVENTOS DA INTERFACE
// ============================================================================
function bindEvents() {
  // Navegação entre abas
  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      switchTab(btn.dataset.tab);
    });
  });

  // Botão "+ Adicionar outro item" (Campo aberto)
  document.getElementById('btnAddCustomRow').addEventListener('click', () => {
    state.formCustomItems.push({ name: '', qty: 1, unitPrice: '' });
    renderCustomItemsRows();
    const inputs = document.querySelectorAll('.custom-name-input');
    if (inputs.length > 0) inputs[inputs.length - 1].focus();
  });

  // Se o usuário editar manualmente o valor total (ex: pacote promocional)
  const customTotalInput = document.getElementById('customTotalValue');
  customTotalInput.addEventListener('input', () => {
    state.customTotalTouched = true;
    document.getElementById('btnResetCalculatedTotal').classList.remove('hidden');
    updateInitialPartialPreview();
  });

  document.getElementById('btnResetCalculatedTotal').addEventListener('click', () => {
    state.customTotalTouched = false;
    document.getElementById('btnResetCalculatedTotal').classList.add('hidden');
    recalculateFormTotal();
  });

  // Rádios de status de pagamento na venda (PENDENTE / PARCIAL / PAGO)
  document.querySelectorAll('input[name="saleStatus"]').forEach(radio => {
    radio.addEventListener('change', () => {
      const box = document.getElementById('initialPartialBox');
      if (radio.value === 'PARCIAL' && radio.checked) {
        box.classList.remove('hidden');
        document.getElementById('initialPaidAmount').focus();
      } else {
        box.classList.add('hidden');
      }
      updateInitialPartialPreview();
    });
  });

  document.getElementById('initialPaidAmount').addEventListener('input', updateInitialPartialPreview);

  // Chips de sabores rápidos
  document.querySelectorAll('#flavorChips .chip').forEach(chip => {
    chip.addEventListener('click', () => {
      const flavor = chip.dataset.flavor;
      const input = document.getElementById('flavorNotes');
      const current = input.value.trim();
      if (!current) {
        input.value = flavor;
      } else if (!current.toLowerCase().includes(flavor.toLowerCase())) {
        input.value = `${current}, ${flavor}`;
      }
      input.focus();
    });
  });

  // Autocomplete de Nome da Pessoa
  const nameInput = document.getElementById('customerName');
  const suggestionsBox = document.getElementById('customerSuggestions');

  nameInput.addEventListener('input', () => {
    renderNameSuggestions(nameInput.value);
  });

  nameInput.addEventListener('focus', () => {
    if (nameInput.value.trim().length > 0) {
      renderNameSuggestions(nameInput.value);
    }
  });

  document.addEventListener('click', (e) => {
    if (!e.target.closest('.autocomplete-wrapper')) {
      suggestionsBox.classList.add('hidden');
    }
  });

  // Submissão do formulário de Nova Venda
  document.getElementById('saleForm').addEventListener('submit', handleFormSubmit);

  // Filtros na aba "Devedores (Por Pessoa)"
  document.getElementById('searchPersonInput').addEventListener('input', (e) => {
    state.personSearch = e.target.value;
    renderPeopleList();
  });

  document.querySelectorAll('#personFilterGroup .seg-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#personFilterGroup .seg-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      state.personFilter = btn.dataset.filter;
      renderPeopleList();
    });
  });

  // Filtros na aba "Histórico"
  document.getElementById('searchHistoryInput').addEventListener('input', (e) => {
    state.historySearch = e.target.value;
    renderHistoryList();
  });

  document.querySelectorAll('#historyFilterGroup .seg-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#historyFilterGroup .seg-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      state.historyFilter = btn.dataset.filter;
      renderHistoryList();
    });
  });

  // Modal de Pagamento Parcial / Abatimento
  document.getElementById('btnClosePartialModal').addEventListener('click', closePartialModal);
  document.getElementById('partialPaymentModal').addEventListener('click', (e) => {
    if (e.target.id === 'partialPaymentModal') closePartialModal();
  });

  document.getElementById('partialPaymentInput').addEventListener('input', updatePartialModalPreview);

  document.querySelectorAll('#quickPartialAmounts .chip').forEach(chip => {
    chip.addEventListener('click', () => {
      if (!state.partialModalTarget) return;
      const maxDebt = state.partialModalTarget.maxDebt;
      const input = document.getElementById('partialPaymentInput');
      if (chip.dataset.full) {
        input.value = maxDebt.toFixed(2);
      } else if (chip.dataset.half) {
        input.value = (maxDebt / 2).toFixed(2);
      } else if (chip.dataset.add) {
        const current = parseFloat(input.value) || 0;
        const next = Math.min(maxDebt, current + Number(chip.dataset.add));
        input.value = next.toFixed(2);
      }
      updatePartialModalPreview();
    });
  });

  document.getElementById('partialPaymentForm').addEventListener('submit', handlePartialPaymentSubmit);

  // Botões de Modal de Configurações e Preços
  document.getElementById('btnOpenSettings').addEventListener('click', openSettingsModal);
  document.getElementById('btnSyncStatus').addEventListener('click', openSettingsModal);
  document.getElementById('btnEditPricesInline').addEventListener('click', openSettingsModal);
  document.getElementById('btnCloseSettings').addEventListener('click', closeSettingsModal);
  document.getElementById('settingsModal').addEventListener('click', (e) => {
    if (e.target.id === 'settingsModal') closeSettingsModal();
  });

  // Salvar preços padrão de todos os produtos
  document.getElementById('btnSavePrices').addEventListener('click', () => {
    let valid = true;
    const newPrices = {};
    CATALOG_PRODUCTS.forEach(prod => {
      const inp = document.getElementById(`settingPrice_${prod.id}`);
      const val = parseFloat(inp ? inp.value : state.prices[prod.id]);
      if (isNaN(val) || val < 0) {
        valid = false;
      } else {
        newPrices[prod.id] = val;
      }
    });

    if (!valid) {
      showToast('⚠️ Digite valores válidos para os preços.');
      return;
    }

    state.prices = newPrices;
    localStorage.setItem(STORAGE_KEYS.PRICES, JSON.stringify(state.prices));

    // Atualiza preços nos itens ainda com qtd 0
    CATALOG_PRODUCTS.forEach(prod => {
      if (state.formCatalog[prod.id] && state.formCatalog[prod.id].qty === 0) {
        state.formCatalog[prod.id].unitPrice = state.prices[prod.id];
      }
    });

    renderCatalogGrid();
    recalculateFormTotal();
    showToast('✅ Preços padrão atualizados!');
  });

  // Salvar Chave Pix opcional
  document.getElementById('btnSavePix').addEventListener('click', () => {
    const pix = document.getElementById('settingPixKey').value.trim();
    state.pixKey = pix;
    localStorage.setItem(STORAGE_KEYS.PIX_KEY, pix);
    showToast(pix ? '💸 Chave Pix salva! Ela irá no resumo do WhatsApp.' : 'Chave Pix removida.');
  });

  // Alterar Usuário e Senha
  document.getElementById('btnSaveCredentials').addEventListener('click', () => {
    const newUser = document.getElementById('settingNewUser').value.trim().toLowerCase();
    const newPass = document.getElementById('settingNewPass').value;

    if (!newUser || !newPass) {
      showToast('⚠️ Preencha o novo usuário e a nova senha.');
      return;
    }

    const newHash = sha256(`${newUser}:${newPass}`);
    state.authHash = newHash;
    localStorage.setItem(STORAGE_KEYS.AUTH_HASH, newHash);
    localStorage.setItem(STORAGE_KEYS.AUTH_SESSION, newHash);

    document.getElementById('settingNewUser').value = '';
    document.getElementById('settingNewPass').value = '';
    showToast(`🔐 Senha atualizada para o usuário "${newUser}"!`);
  });

  // Salvar URL da Planilha Google
  document.getElementById('btnSaveWebhook').addEventListener('click', async () => {
    const url = document.getElementById('sheetsWebhookUrl').value.trim();
    state.webhookUrl = url;
    localStorage.setItem(STORAGE_KEYS.WEBHOOK_URL, url);
    updateSyncStatusUI();

    if (!url) {
      showToast('Modo local ativado (sem link da planilha).');
      return;
    }
    await syncWithGoogleSheets(true);
    closeSettingsModal();
  });

  // Mostrar código do Google Apps Script
  document.getElementById('btnShowTutorial').addEventListener('click', () => {
    const box = document.getElementById('tutorialAccordion');
    box.classList.toggle('hidden');
  });

  // Copiar código do Google Apps Script
  document.getElementById('btnCopyAppsScript').addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
      showToast('📋 Código copiado! Agora cole no Apps Script da Planilha.');
    } catch {
      showToast('⚠️ Não foi possível copiar automaticamente. Veja o arquivo Code.gs.');
    }
  });

  // Botões de sincronizar e exportar CSV no Histórico
  document.getElementById('btnSyncNow').addEventListener('click', () => {
    if (!state.webhookUrl) {
      openSettingsModal();
      showToast('Configure o link da sua Planilha Google primeiro.');
      return;
    }
    syncWithGoogleSheets(true);
  });

  document.getElementById('btnExportCSV').addEventListener('click', exportToCSV);
}

function switchTab(tabId) {
  document.querySelectorAll('.tab-btn').forEach(b => {
    const active = b.dataset.tab === tabId;
    b.classList.toggle('active', active);
    b.setAttribute('aria-selected', active ? 'true' : 'false');
  });
  document.querySelectorAll('.tab-panel').forEach(p => {
    p.classList.toggle('active', p.id === tabId);
  });
}

// ============================================================================
// CÁLCULOS E FORMULÁRIO DE NOVA VENDA
// ============================================================================
function getCurrentFormSummary() {
  let calculatedTotal = 0;
  let totalQty = 0;
  const descParts = [];

  CATALOG_PRODUCTS.forEach(prod => {
    const entry = state.formCatalog[prod.id];
    if (entry && entry.qty > 0) {
      const subtotal = entry.qty * entry.unitPrice;
      calculatedTotal += subtotal;
      totalQty += entry.qty;
      const isCustomPrice = Math.abs(entry.unitPrice - state.prices[prod.id]) > 0.005;
      descParts.push(
        isCustomPrice
          ? `${entry.qty}x ${prod.name} (${formatCurrency(entry.unitPrice)})`
          : `${entry.qty}x ${prod.name}`
      );
    }
  });

  state.formCustomItems.forEach(item => {
    const name = (item.name || '').trim();
    const qty = Math.max(1, parseInt(item.qty, 10) || 1);
    const price = parseFloat(item.unitPrice) || 0;
    if (name || price > 0) {
      calculatedTotal += qty * price;
      totalQty += qty;
      descParts.push(`${qty}x ${name || 'Outro Item'}${price > 0 ? ` (${formatCurrency(price)})` : ''}`);
    }
  });

  return {
    calculatedTotal,
    totalQty,
    descParts,
    qtyTrufa: state.formCatalog.trufa ? state.formCatalog.trufa.qty : 0,
    qtyCone: state.formCatalog.cone ? state.formCatalog.cone.qty : 0
  };
}

function recalculateFormTotal() {
  const { calculatedTotal, totalQty, descParts } = getCurrentFormSummary();

  const hintEl = document.getElementById('totalItemsHint');
  if (totalQty === 0) {
    hintEl.textContent = 'Selecione os produtos acima';
  } else {
    hintEl.textContent = `${totalQty} item(ns): ${descParts.join(' + ')}`;
  }

  if (!state.customTotalTouched) {
    document.getElementById('customTotalValue').value = calculatedTotal.toFixed(2);
    document.getElementById('btnResetCalculatedTotal').classList.add('hidden');
  }

  updateInitialPartialPreview();
}

function updateInitialPartialPreview() {
  const totalValue = parseFloat(document.getElementById('customTotalValue').value) || 0;
  const paidNow = parseFloat(document.getElementById('initialPaidAmount').value) || 0;
  const remaining = Math.max(0, totalValue - paidNow);
  const previewEl = document.getElementById('initialRemainingPreview');
  if (previewEl) {
    previewEl.innerHTML = `Já pagou: <strong>${formatCurrency(paidNow)}</strong> • Fica devendo: <strong style="color:var(--pending-text)">${formatCurrency(remaining)}</strong>`;
  }
}

function handleFormSubmit(e) {
  e.preventDefault();
  if (!state.isAuthenticated) return;

  const customerName = document.getElementById('customerName').value.trim();
  const { totalQty, descParts, qtyTrufa, qtyCone } = getCurrentFormSummary();
  const flavorNotes = document.getElementById('flavorNotes').value.trim();
  const totalValue = parseFloat(document.getElementById('customTotalValue').value) || 0;
  const statusRadio = document.querySelector('input[name="saleStatus"]:checked');
  const chosenMode = statusRadio ? statusRadio.value : 'PENDENTE';

  if (!customerName) {
    showToast('⚠️ Informe o nome da pessoa.');
    document.getElementById('customerName').focus();
    return;
  }

  // Verificar se há item no campo aberto sem nome preenchido
  const hasUnnamedCustom = state.formCustomItems.some(i => !i.name.trim());
  if (hasUnnamedCustom) {
    showToast('⚠️ Digite o nome do item no campo aberto ou remova a linha.');
    return;
  }

  if (totalQty <= 0) {
    showToast('⚠️ Adicione pelo menos 1 produto na venda.');
    return;
  }

  let paidAmount = 0;
  let finalStatus = 'PENDENTE';

  if (chosenMode === 'PAGO') {
    paidAmount = totalValue;
    finalStatus = 'PAGO';
  } else if (chosenMode === 'PARCIAL') {
    const rawInitialPaid = parseFloat(document.getElementById('initialPaidAmount').value) || 0;
    if (rawInitialPaid <= 0) {
      showToast('⚠️ Informe quanto a pessoa já pagou agora.');
      document.getElementById('initialPaidAmount').focus();
      return;
    }
    if (rawInitialPaid >= totalValue) {
      paidAmount = totalValue;
      finalStatus = 'PAGO';
    } else {
      paidAmount = rawInitialPaid;
      finalStatus = 'PARCIAL';
    }
  }

  const now = new Date();
  const dateStr = now.toLocaleDateString('pt-BR');
  const timeStr = now.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });

  const newRecord = normalizeRecord({
    id: 'choco_' + Date.now() + '_' + Math.random().toString(36).substring(2, 6),
    date: dateStr,
    time: timeStr,
    customerName,
    productDesc: descParts.join(' + '),
    qtyTrufa,
    qtyCone,
    totalQty,
    flavorNotes,
    totalValue,
    paidAmount,
    status: finalStatus
  });

  state.records.unshift(newRecord);
  saveLocalRecords();

  // Limpar formulário para a próxima anotação
  document.getElementById('customerName').value = '';
  document.getElementById('flavorNotes').value = '';
  document.getElementById('initialPaidAmount').value = '';
  document.getElementById('initialPartialBox').classList.add('hidden');
  document.querySelector('input[name="saleStatus"][value="PENDENTE"]').checked = true;
  state.customTotalTouched = false;
  resetFormCatalogState();
  renderCatalogGrid();
  renderCustomItemsRows();
  recalculateFormTotal();
  renderAll();

  const rem = getRecordRemaining(newRecord);
  if (finalStatus === 'PARCIAL') {
    showToast(`💵 Anotado p/ ${customerName}! Pagou ${formatCurrency(paidAmount)}, falta ${formatCurrency(rem)}.`);
  } else {
    showToast(`🍫 Anotado para ${customerName} (${formatCurrency(totalValue)})!`);
  }

  // Sincronizar em background com a planilha Google
  syncWithGoogleSheets(false);
}

// ============================================================================
// MODAL DE PAGAMENTO PARCIAL / ABATIMENTO DE DÍVIDA
// ============================================================================
function openPartialModalForPerson(personKey) {
  const map = getGroupedPeopleMap();
  const person = map[personKey];
  if (!person || person.pendingValue <= 0) return;

  state.partialModalTarget = {
    type: 'PERSON',
    personKey,
    personName: person.name,
    maxDebt: person.pendingValue
  };

  document.getElementById('partialModalPersonName').textContent = `👤 ${person.name}`;
  document.getElementById('partialModalCurrentDebt').textContent = formatCurrency(person.pendingValue);
  const input = document.getElementById('partialPaymentInput');
  input.value = '';
  input.max = person.pendingValue.toFixed(2);
  updatePartialModalPreview();

  document.getElementById('partialPaymentModal').classList.remove('hidden');
  setTimeout(() => input.focus(), 80);
}

function openPartialModalForRecord(recordId) {
  const rec = state.records.find(r => r.id === recordId);
  if (!rec) return;
  const rem = getRecordRemaining(rec);
  if (rem <= 0) return;

  state.partialModalTarget = {
    type: 'RECORD',
    recordId,
    personName: rec.customerName,
    maxDebt: rem
  };

  document.getElementById('partialModalPersonName').textContent = `👤 ${rec.customerName} (${rec.productDesc})`;
  document.getElementById('partialModalCurrentDebt').textContent = formatCurrency(rem);
  const input = document.getElementById('partialPaymentInput');
  input.value = '';
  input.max = rem.toFixed(2);
  updatePartialModalPreview();

  document.getElementById('partialPaymentModal').classList.remove('hidden');
  setTimeout(() => input.focus(), 80);
}

function closePartialModal() {
  state.partialModalTarget = null;
  document.getElementById('partialPaymentModal').classList.add('hidden');
}

function updatePartialModalPreview() {
  if (!state.partialModalTarget) return;
  const maxDebt = state.partialModalTarget.maxDebt;
  const rawVal = parseFloat(document.getElementById('partialPaymentInput').value) || 0;
  const payingNow = Math.min(maxDebt, Math.max(0, rawVal));
  const newBalance = Math.max(0, +(maxDebt - payingNow).toFixed(2));

  document.getElementById('partialModalPayingNow').textContent = formatCurrency(payingNow);
  document.getElementById('partialModalNewBalance').textContent = formatCurrency(newBalance);
}

function handlePartialPaymentSubmit(e) {
  e.preventDefault();
  if (!state.isAuthenticated || !state.partialModalTarget) return;

  const rawAmount = parseFloat(document.getElementById('partialPaymentInput').value) || 0;
  if (rawAmount <= 0) {
    showToast('⚠️ Digite um valor maior que zero.');
    return;
  }

  const target = state.partialModalTarget;
  let amountToApply = Math.min(target.maxDebt, rawAmount);

  if (target.type === 'RECORD') {
    const idx = state.records.findIndex(r => r.id === target.recordId);
    if (idx !== -1) {
      const rec = state.records[idx];
      const currentPaid = getRecordPaid(rec);
      state.records[idx] = normalizeRecord({
        ...rec,
        paidAmount: +(currentPaid + amountToApply).toFixed(2)
      });
    }
  } else if (target.type === 'PERSON') {
    // Abate primeiro das compras pendentes mais antigas dessa pessoa
    const personIndices = [];
    for (let i = state.records.length - 1; i >= 0; i--) {
      const r = state.records[i];
      if ((r.customerName || '').trim().toLowerCase() === target.personKey && getRecordRemaining(r) > 0) {
        personIndices.push(i);
      }
    }

    let remainingToDistribute = amountToApply;
    for (const idx of personIndices) {
      if (remainingToDistribute <= 0.001) break;
      const rec = state.records[idx];
      const itemRem = getRecordRemaining(rec);
      const deduction = Math.min(itemRem, remainingToDistribute);
      const newPaid = +(getRecordPaid(rec) + deduction).toFixed(2);
      state.records[idx] = normalizeRecord({
        ...rec,
        paidAmount: newPaid
      });
      remainingToDistribute = +(remainingToDistribute - deduction).toFixed(2);
    }
  }

  const leftOver = Math.max(0, +(target.maxDebt - amountToApply).toFixed(2));
  const personName = target.personName;

  saveLocalRecords();
  closePartialModal();
  renderAll();

  if (leftOver <= 0.005) {
    showToast(`🎉 ${personName} quitou todo o saldo restante (${formatCurrency(amountToApply)})!`);
  } else {
    showToast(`💵 Recebido ${formatCurrency(amountToApply)} de ${personName}! Falta ${formatCurrency(leftOver)}.`);
  }

  syncWithGoogleSheets(false);
}

// ============================================================================
// AUTOCOMPLETE E CHIPS DE CLIENTES FREQUENTES
// ============================================================================
function getGroupedPeopleMap() {
  const map = {};
  state.records.forEach(r => {
    const cleanName = (r.customerName || 'Sem Nome').trim();
    const key = cleanName.toLowerCase();
    if (!map[key]) {
      map[key] = {
        key,
        name: cleanName,
        pendingValue: 0, // Saldo que ainda falta pagar
        paidValue: 0,    // Tudo que já pagou (incluindo pagamentos parciais)
        totalBought: 0,  // Soma total histórica
        pendingItemsQty: 0,
        items: []
      };
    }
    const rem = getRecordRemaining(r);
    const paid = getRecordPaid(r);
    const total = Number(r.totalValue) || 0;

    map[key].items.push(r);
    map[key].pendingValue = +(map[key].pendingValue + rem).toFixed(2);
    map[key].paidValue = +(map[key].paidValue + paid).toFixed(2);
    map[key].totalBought = +(map[key].totalBought + total).toFixed(2);
    if (rem > 0) {
      map[key].pendingItemsQty += Number(r.totalQty) || 0;
    }
  });
  return map;
}

function renderNameSuggestions(query) {
  const box = document.getElementById('customerSuggestions');
  const q = query.trim().toLowerCase();
  if (!q) {
    box.classList.add('hidden');
    return;
  }

  const people = Object.values(getGroupedPeopleMap()).filter(p =>
    p.name.toLowerCase().includes(q)
  );

  if (people.length === 0) {
    box.classList.add('hidden');
    return;
  }

  box.innerHTML = people.slice(0, 6).map(p => `
    <div class="suggestion-item" data-name="${escapeHtml(p.name)}">
      <span>${escapeHtml(p.name)}</span>
      ${p.pendingValue > 0
        ? `<span class="suggestion-debt">Falta ${formatCurrency(p.pendingValue)}</span>`
        : `<span style="font-size:0.75rem;color:var(--paid-text)">Em dia</span>`
      }
    </div>
  `).join('');

  box.classList.remove('hidden');

  box.querySelectorAll('.suggestion-item').forEach(item => {
    item.addEventListener('click', () => {
      document.getElementById('customerName').value = item.dataset.name;
      box.classList.add('hidden');
    });
  });
}

function renderQuickCustomersBar() {
  const bar = document.getElementById('QuickCustomersBar');
  const people = Object.values(getGroupedPeopleMap())
    .sort((a, b) => b.pendingValue - a.pendingValue || b.items.length - a.items.length)
    .slice(0, 5);

  if (people.length === 0) {
    bar.innerHTML = '';
    return;
  }

  bar.innerHTML = people.map(p => `
    <button type="button" class="chip quick-person-chip" data-name="${escapeHtml(p.name)}">
      👤 ${escapeHtml(p.name)}
    </button>
  `).join('');

  bar.querySelectorAll('.quick-person-chip').forEach(chip => {
    chip.addEventListener('click', () => {
      document.getElementById('customerName').value = chip.dataset.name;
    });
  });
}

// ============================================================================
// RENDERIZAÇÃO GERAL (CARDS DE RESUMO, POR PESSOA, HISTÓRICO)
// ============================================================================
function renderAll() {
  if (!state.isAuthenticated) return;
  renderTopSummary();
  renderQuickCustomersBar();
  renderPeopleList();
  renderHistoryList();
  updateSyncStatusUI();
}

function renderTopSummary() {
  let pendingTotal = 0;
  let paidTotal = 0;
  let totalItems = 0;
  const debtorsSet = new Set();

  state.records.forEach(r => {
    const rem = getRecordRemaining(r);
    const paid = getRecordPaid(r);
    totalItems += Number(r.totalQty) || 0;
    pendingTotal += rem;
    paidTotal += paid;
    if (rem > 0.005 && r.customerName) {
      debtorsSet.add(r.customerName.trim().toLowerCase());
    }
  });

  document.getElementById('totalPendingValue').textContent = formatCurrency(pendingTotal);
  const debtorCount = debtorsSet.size;
  document.getElementById('totalPendingCount').textContent =
    debtorCount === 1 ? '1 pessoa devendo' : `${debtorCount} pessoas devendo`;

  document.getElementById('totalPaidValue').textContent = formatCurrency(paidTotal);
  document.getElementById('totalItemsSold').textContent =
    totalItems === 1 ? '1 item vendido' : `${totalItems} itens vendidos`;

  document.getElementById('badgePessoas').textContent = debtorCount;
}

function renderPeopleList() {
  const container = document.getElementById('peopleListContainer');
  const map = getGroupedPeopleMap();
  let list = Object.values(map);

  if (state.personFilter === 'PENDENTE') {
    list = list.filter(p => p.pendingValue > 0.005);
  } else if (state.personFilter === 'PAGO') {
    list = list.filter(p => p.pendingValue <= 0.005 && p.paidValue > 0);
  }

  const q = state.personSearch.trim().toLowerCase();
  if (q) {
    list = list.filter(p => p.name.toLowerCase().includes(q));
  }

  list.sort((a, b) => b.pendingValue - a.pendingValue || a.name.localeCompare(b.name));

  if (list.length === 0) {
    container.innerHTML = `
      <div class="empty-state">
        <div class="empty-state-icon">🍫</div>
        <p><strong>Nenhuma pessoa encontrada neste filtro.</strong></p>
        <p style="font-size:0.82rem;margin-top:4px;">Use a aba "Anotar" para registrar suas vendas.</p>
      </div>
    `;
    return;
  }

  container.innerHTML = list.map(person => {
    const hasDebt = person.pendingValue > 0.005;
    const progressPercent = person.totalBought > 0
      ? Math.min(100, Math.round((person.paidValue / person.totalBought) * 100))
      : 0;

    return `
      <div class="person-card ${hasDebt ? 'has-debt' : 'all-paid'}">
        <div class="person-summary">
          <div class="person-info">
            <h3>${escapeHtml(person.name)}</h3>
            <span class="person-meta">
              ${hasDebt
                ? `${person.pendingItemsQty} item(ns) em aberto • Total comprado: ${formatCurrency(person.totalBought)}`
                : `${person.items.length} compra(s) no histórico`
              }
            </span>
            ${person.paidValue > 0 && hasDebt ? `
              <span class="person-paid-sub">✅ Já pagou ${formatCurrency(person.paidValue)} (${progressPercent}% quitado)</span>
            ` : ''}
          </div>
          <div class="person-amounts">
            ${hasDebt
              ? `
                <span class="person-debt-label">Falta Pagar</span>
                <span class="person-debt-badge">${formatCurrency(person.pendingValue)}</span>
              `
              : `<span class="person-paid-badge">✅ Quitado (${formatCurrency(person.paidValue)})</span>`
            }
          </div>
        </div>

        ${person.paidValue > 0 && hasDebt ? `
          <div class="person-progress-wrap">
            <div class="person-progress-bar">
              <div class="person-progress-fill" style="width: ${progressPercent}%"></div>
            </div>
          </div>
        ` : ''}

        <div class="person-actions-row">
          ${hasDebt ? `
            <button type="button" class="btn-whatsapp-share" data-person-key="${escapeHtml(person.key)}">
              📲 Enviar WhatsApp
            </button>
            <button type="button" class="btn-copy-summary" data-person-key="${escapeHtml(person.key)}" title="Copiar texto da cobrança">
              📋 Copiar
            </button>
          ` : ''}
        </div>

        <div class="person-actions-row">
          ${hasDebt ? `
            <button type="button" class="btn-partial-pay" data-person-key="${escapeHtml(person.key)}">
              💵 Abater Valor (Pagou Parte)
            </button>
            <button type="button" class="btn-pay-all" data-person-key="${escapeHtml(person.key)}">
              ✅ Quitar Restante
            </button>
          ` : ''}
          <button type="button" class="btn-add-more" data-person-name="${escapeHtml(person.name)}">
            ➕ Nova Venda
          </button>
        </div>

        <div class="person-items-list">
          ${person.items.map(item => {
            const rem = getRecordRemaining(item);
            const paid = getRecordPaid(item);
            const isPartial = item.status === 'PARCIAL';
            return `
              <div class="person-item-row">
                <div>
                  <strong>${escapeHtml(item.productDesc)}</strong>
                  ${item.flavorNotes ? `<span class="history-flavor"> • ${escapeHtml(item.flavorNotes)}</span>` : ''}
                  <div class="history-datetime">📅 ${escapeHtml(item.date)} às ${escapeHtml(item.time)}</div>
                  ${isPartial ? `
                    <span class="item-partial-tag">
                      Pagou ${formatCurrency(paid)} • Falta ${formatCurrency(rem)}
                    </span>
                  ` : ''}
                </div>
                <div style="display:flex;align-items:center;gap:6px;">
                  <div style="text-align:right;">
                    <strong>${formatCurrency(item.totalValue)}</strong>
                  </div>
                  <button
                    type="button"
                    class="btn-toggle-status ${rem > 0 ? 'mark-paid' : ''}"
                    data-id="${escapeHtml(item.id)}"
                  >
                    ${rem > 0 ? '✅ Quitar' : '↩️ Pago'}
                  </button>
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `;
  }).join('');

  // Botão Enviar WhatsApp
  container.querySelectorAll('.btn-whatsapp-share').forEach(btn => {
    btn.addEventListener('click', () => {
      sharePersonOnWhatsApp(btn.dataset.personKey);
    });
  });

  // Botão Copiar Resumo
  container.querySelectorAll('.btn-copy-summary').forEach(btn => {
    btn.addEventListener('click', () => {
      copyPersonDebtSummary(btn.dataset.personKey);
    });
  });

  // Botão Abater Valor (Pagamento Parcial da pessoa)
  container.querySelectorAll('.btn-partial-pay').forEach(btn => {
    btn.addEventListener('click', () => {
      openPartialModalForPerson(btn.dataset.personKey);
    });
  });

  // Botão Quitar Todo o Restante da pessoa
  container.querySelectorAll('.btn-pay-all').forEach(btn => {
    btn.addEventListener('click', () => {
      markAllPersonPaid(btn.dataset.personKey);
    });
  });

  // Botão Nova Venda para essa pessoa
  container.querySelectorAll('.btn-add-more').forEach(btn => {
    btn.addEventListener('click', () => {
      const name = btn.dataset.personName;
      switchTab('tab-novo');
      const nameInput = document.getElementById('customerName');
      nameInput.value = name;
      window.scrollTo({ top: 0, behavior: 'smooth' });
      showToast(`Anotando nova venda para ${name}`);
    });
  });

  // Botão Quitar / Reabrir item individual
  container.querySelectorAll('.btn-toggle-status').forEach(btn => {
    btn.addEventListener('click', () => {
      toggleRecordStatus(btn.dataset.id);
    });
  });
}

function renderHistoryList() {
  const container = document.getElementById('historyListContainer');
  let list = [...state.records];

  if (state.historyFilter === 'PENDENTE') {
    list = list.filter(r => getRecordRemaining(r) > 0.005);
  } else if (state.historyFilter === 'PAGO') {
    list = list.filter(r => getRecordRemaining(r) <= 0.005);
  }

  const q = state.historySearch.trim().toLowerCase();
  if (q) {
    list = list.filter(r =>
      (r.customerName || '').toLowerCase().includes(q) ||
      (r.flavorNotes || '').toLowerCase().includes(q) ||
      (r.date || '').toLowerCase().includes(q) ||
      (r.productDesc || '').toLowerCase().includes(q)
    );
  }

  document.getElementById('historyCountLabel').textContent =
    list.length === 1 ? '1 registro' : `${list.length} registros`;

  if (list.length === 0) {
    container.innerHTML = `
      <div class="empty-state">
        <div class="empty-state-icon">📋</div>
        <p><strong>Nenhum lançamento encontrado.</strong></p>
      </div>
    `;
    return;
  }

  container.innerHTML = list.map(item => {
    const rem = getRecordRemaining(item);
    const paid = getRecordPaid(item);
    const isPartial = item.status === 'PARCIAL';
    const isPaid = item.status === 'PAGO';

    let badgeClass = 'pendente';
    let badgeText = '⏳ Pendente';
    if (isPaid) {
      badgeClass = 'pago';
      badgeText = '✅ Pago';
    } else if (isPartial) {
      badgeClass = 'parcial';
      badgeText = `💵 Parcial (Pagou ${formatCurrency(paid)})`;
    }

    return `
      <div class="history-card">
        <div class="history-top">
          <span class="history-person">${escapeHtml(item.customerName)}</span>
          <span class="history-datetime">📅 ${escapeHtml(item.date)} • ⏰ ${escapeHtml(item.time)}</span>
        </div>
        <div class="history-middle">
          <div>
            <div class="history-products">${escapeHtml(item.productDesc)} (Qtd: ${item.totalQty})</div>
            ${item.flavorNotes ? `<div class="history-flavor">OBS/Sabor: ${escapeHtml(item.flavorNotes)}</div>` : ''}
          </div>
          <div class="history-price-col">
            <div class="history-price">${formatCurrency(item.totalValue)}</div>
            ${isPartial ? `<div class="history-remaining-sub">Falta: ${formatCurrency(rem)}</div>` : ''}
          </div>
        </div>
        <div class="history-bottom">
          <span class="status-badge ${badgeClass}">
            ${badgeText}
          </span>
          <div class="item-btns">
            ${rem > 0 ? `
              <button type="button" class="btn-item-partial" data-id="${escapeHtml(item.id)}">
                💵 Abater
              </button>
            ` : ''}
            <button
              type="button"
              class="btn-toggle-status ${rem > 0 ? 'mark-paid' : ''}"
              data-id="${escapeHtml(item.id)}"
            >
              ${rem > 0 ? '✅ Quitar' : 'Voltar p/ Pendente'}
            </button>
            <button type="button" class="btn-delete" data-id="${escapeHtml(item.id)}" title="Excluir anotação">
              🗑️
            </button>
          </div>
        </div>
      </div>
    `;
  }).join('');

  container.querySelectorAll('.btn-item-partial').forEach(btn => {
    btn.addEventListener('click', () => openPartialModalForRecord(btn.dataset.id));
  });

  container.querySelectorAll('.btn-toggle-status').forEach(btn => {
    btn.addEventListener('click', () => toggleRecordStatus(btn.dataset.id));
  });

  container.querySelectorAll('.btn-delete').forEach(btn => {
    btn.addEventListener('click', () => deleteRecord(btn.dataset.id));
  });
}

// ============================================================================
// AÇÕES DE STATUS (DAR BAIXA / EXCLUIR)
// ============================================================================
function toggleRecordStatus(id) {
  if (!state.isAuthenticated) return;
  const idx = state.records.findIndex(r => r.id === id);
  if (idx === -1) return;

  const rec = state.records[idx];
  const isCurrentlyPaid = rec.status === 'PAGO';

  state.records[idx] = normalizeRecord({
    ...rec,
    paidAmount: isCurrentlyPaid ? 0 : rec.totalValue,
    status: isCurrentlyPaid ? 'PENDENTE' : 'PAGO'
  });

  saveLocalRecords();
  renderAll();

  showToast(
    state.records[idx].status === 'PAGO'
      ? `✅ Pagamento de ${rec.customerName} registrado!`
      : `⏳ Anotação de ${rec.customerName} voltou para Pendente.`
  );
  syncWithGoogleSheets(false);
}

function markAllPersonPaid(personKey) {
  if (!state.isAuthenticated) return;
  let count = 0;
  let personName = '';
  state.records = state.records.map(r => {
    if ((r.customerName || '').trim().toLowerCase() === personKey && getRecordRemaining(r) > 0) {
      personName = r.customerName;
      count++;
      return normalizeRecord({
        ...r,
        paidAmount: r.totalValue,
        status: 'PAGO'
      });
    }
    return r;
  });

  if (count > 0) {
    saveLocalRecords();
    renderAll();
    showToast(`🎉 Todas as compras de ${personName} foram quitadas!`);
    syncWithGoogleSheets(false);
  }
}

function deleteRecord(id) {
  if (!state.isAuthenticated) return;
  const rec = state.records.find(r => r.id === id);
  if (!rec) return;

  const confirmDelete = window.confirm(
    `Deseja excluir a anotação de ${rec.customerName} (${rec.productDesc} - ${formatCurrency(rec.totalValue)})?`
  );
  if (!confirmDelete) return;

  state.records = state.records.filter(r => r.id !== id);
  saveLocalRecords();
  renderAll();
  showToast('🗑️ Anotação removida.');
  syncWithGoogleSheets(false);
}

// ============================================================================
// INTEGRAÇÃO COM GOOGLE PLANILHAS (GOOGLE SHEETS)
// ============================================================================
function updateSyncStatusUI() {
  const dot = document.getElementById('syncDot');
  const text = document.getElementById('syncText');
  const modalBadge = document.getElementById('modalConnBadge');
  const urlInput = document.getElementById('sheetsWebhookUrl');

  if (urlInput && document.activeElement !== urlInput) {
    urlInput.value = state.webhookUrl;
  }

  if (state.isSyncing) {
    dot.className = 'sync-dot syncing';
    text.textContent = 'Salvando...';
    return;
  }

  if (state.webhookUrl) {
    dot.className = 'sync-dot connected';
    text.textContent = 'Planilha OK';
    modalBadge.textContent = 'Conectado';
    modalBadge.className = 'conn-badge connected';
  } else {
    dot.className = 'sync-dot';
    text.textContent = 'Conectar Planilha';
    modalBadge.textContent = 'Salvo no Celular';
    modalBadge.className = 'conn-badge';
  }
}

// Formata os registros de modo 100% compatível tanto com o Code.gs antigo quanto o novo
function serializeRecordsForSheets() {
  return state.records.map(r => {
    const rem = getRecordRemaining(r);
    const paid = getRecordPaid(r);
    let sheetStatus = r.status;
    if (r.status === 'PARCIAL' && paid > 0 && rem > 0) {
      sheetStatus = `PARCIAL (Pago: ${paid.toFixed(2).replace('.', ',')})`;
    }
    return {
      ...r,
      status: sheetStatus
    };
  });
}

async function syncWithGoogleSheets(showFeedback = false) {
  if (!state.webhookUrl || !state.isAuthenticated) return;

  state.isSyncing = true;
  updateSyncStatusUI();

  try {
    await fetch(state.webhookUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8'
      },
      body: JSON.stringify({
        action: 'SYNC_ALL',
        records: serializeRecordsForSheets()
      })
    });

    if (showFeedback) {
      showToast('📊 Planilha Google sincronizada com sucesso!');
    }
  } catch (err) {
    console.error('Erro ao sincronizar com Google Sheets:', err);
    if (showFeedback) {
      showToast('⚠️ Sem conexão agora. Os dados estão salvos no celular.');
    }
  } finally {
    state.isSyncing = false;
    updateSyncStatusUI();
  }
}

async function pullFromGoogleSheets(showFeedback = false) {
  if (!state.webhookUrl || !state.isAuthenticated) return;

  state.isSyncing = true;
  updateSyncStatusUI();

  try {
    const response = await fetch(state.webhookUrl, { method: 'GET' });
    const data = await response.json();
    if (data && data.ok && Array.isArray(data.records)) {
      if (data.records.length > 0 || state.records.length === 0) {
        state.records = data.records.map(normalizeRecord);
        saveLocalRecords();
        renderAll();
      } else if (state.records.length > 0 && data.records.length === 0) {
        await syncWithGoogleSheets(false);
      }
      if (showFeedback) showToast('📊 Dados atualizados da Planilha Google!');
    }
  } catch (err) {
    console.warn('Pull inicial ignorado ou offline:', err);
  } finally {
    state.isSyncing = false;
    updateSyncStatusUI();
  }
}

function exportToCSV() {
  if (!state.isAuthenticated) return;
  if (state.records.length === 0) {
    showToast('⚠️ Não há registros para exportar.');
    return;
  }

  const headers = [
    'Data',
    'Horario',
    'Nome da Pessoa',
    'Produtos',
    'Quantidade Total',
    'Sabor / Observacao',
    'Valor Total (R$)',
    'Valor Ja Pago (R$)',
    'Falta Pagar (R$)',
    'Status'
  ];

  const rows = state.records.map(r => [
    r.date,
    r.time,
    `"${(r.customerName || '').replace(/"/g, '""')}"`,
    `"${(r.productDesc || '').replace(/"/g, '""')}"`,
    r.totalQty || 0,
    `"${(r.flavorNotes || '').replace(/"/g, '""')}"`,
    (Number(r.totalValue) || 0).toFixed(2).replace('.', ','),
    getRecordPaid(r).toFixed(2).replace('.', ','),
    getRecordRemaining(r).toFixed(2).replace('.', ','),
    r.status
  ]);

  const csvContent = '\uFEFF' + [headers.join(';'), ...rows.map(e => e.join(';'))].join('\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);

  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', `choconota_devedores_${new Date().toISOString().slice(0, 10)}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  showToast('📥 Planilha baixada!');
}

// ============================================================================
// CRIPTOGRAFIA SHA-256 (FUNCIONA TANTO NO GITHUB HTTPS QUANTO EM ARQUIVO LOCAL)
// ============================================================================
function sha256(ascii) {
  function rightRotate(value, amount) {
    return (value >>> amount) | (value << (32 - amount));
  }

  const utf8 = unescape(encodeURIComponent(ascii));
  const mathPow = Math.pow;
  const maxWord = mathPow(2, 32);
  const lengthProperty = 'length';
  let i, j;
  let result = '';

  const words = [];
  const asciiBitLength = utf8[lengthProperty] * 8;

  let hash = (sha256.h = sha256.h || []);
  const k = (sha256.k = sha256.k || []);
  let primeCounter = k[lengthProperty];

  const isComposite = {};
  for (let candidate = 2; primeCounter < 64; candidate++) {
    if (!isComposite[candidate]) {
      for (i = 0; i < 313; i += candidate) {
        isComposite[i] = candidate;
      }
      hash[primeCounter] = (mathPow(candidate, 0.5) * maxWord) | 0;
      k[primeCounter++] = (mathPow(candidate, 1 / 3) * maxWord) | 0;
    }
  }

  let padded = utf8 + '\x80';
  while ((padded[lengthProperty] % 64) - 56) padded += '\x00';
  for (i = 0; i < padded[lengthProperty]; i++) {
    j = padded.charCodeAt(i);
    if (j >> 8) return '';
    words[i >> 2] |= j << ((3 - (i % 4)) * 8);
  }
  words[words[lengthProperty]] = (asciiBitLength / maxWord) | 0;
  words[words[lengthProperty]] = asciiBitLength;

  let h = hash.slice(0, 8);
  for (j = 0; j < words[lengthProperty]; ) {
    const w = words.slice(j, (j += 16));
    const oldHash = h.slice(0);

    for (i = 0; i < 64; i++) {
      const w15 = w[i - 15],
        w2 = w[i - 2];

      const a = h[0],
        e = h[4];
      const temp1 =
        h[7] +
        (rightRotate(e, 6) ^ rightRotate(e, 11) ^ rightRotate(e, 25)) +
        ((e & h[5]) ^ (~e & h[6])) +
        k[i] +
        (w[i] =
          i < 16
            ? w[i]
            : (w[i - 16] +
                (rightRotate(w15, 7) ^ rightRotate(w15, 18) ^ (w15 >>> 3)) +
                w[i - 7] +
                (rightRotate(w2, 17) ^ rightRotate(w2, 19) ^ (w2 >>> 10))) |
              0);
      const temp2 =
        (rightRotate(a, 2) ^ rightRotate(a, 13) ^ rightRotate(a, 22)) +
        ((a & h[1]) ^ (a & h[2]) ^ (h[1] & h[2]));

      h = [(temp1 + temp2) | 0].concat(h);
      h[4] = (h[4] + temp1) | 0;
      h.pop();
    }

    for (i = 0; i < 8; i++) {
      h[i] = (h[i] + oldHash[i]) | 0;
    }
  }

  for (i = 0; i < 8; i++) {
    for (j = 3; j + 1; j--) {
      const b = (h[i] >> (j * 8)) & 255;
      result += (b < 16 ? 0 : '') + b.toString(16);
    }
  }
  return result;
}

// ============================================================================
// COMPARTILHAMENTO PELO WHATSAPP
// ============================================================================
function buildWhatsAppDebtMessage(person) {
  const pendingItems = person.items
    .filter(item => getRecordRemaining(item) > 0.005)
    .slice()
    .reverse(); // Ordem cronológica (mais antiga primeiro)

  const lines = [
    `Olá, *${person.name}*! 😊`,
    `Segue o resumo do que está em aberto:`,
    ``
  ];

  pendingItems.forEach(item => {
    const rem = getRecordRemaining(item);
    const paid = getRecordPaid(item);
    const flavorPart = item.flavorNotes ? ` (${item.flavorNotes})` : '';
    const timePart = item.time ? ` às ${item.time}` : '';

    if (item.status === 'PARCIAL' && paid > 0) {
      lines.push(
        `📅 *${item.date}*${timePart} — ${item.productDesc}${flavorPart}: ${formatCurrency(item.totalValue)} _(Já pagou ${formatCurrency(paid)} • Falta *${formatCurrency(rem)}*)_`
      );
    } else {
      lines.push(
        `📅 *${item.date}*${timePart} — ${item.productDesc}${flavorPart}: *${formatCurrency(rem)}*`
      );
    }
  });

  lines.push(``);
  lines.push(`💰 *Total a pagar: ${formatCurrency(person.pendingValue)}*`);

  if (state.pixKey) {
    lines.push(`🔑 *Pix:* ${state.pixKey}`);
  }

  return lines.join('\n');
}

function sharePersonOnWhatsApp(personKey) {
  const map = getGroupedPeopleMap();
  const person = map[personKey];
  if (!person || person.pendingValue <= 0.005) return;

  const message = buildWhatsAppDebtMessage(person);
  const waUrl = `https://api.whatsapp.com/send?text=${encodeURIComponent(message)}`;
  window.open(waUrl, '_blank', 'noopener');
}

async function copyPersonDebtSummary(personKey) {
  const map = getGroupedPeopleMap();
  const person = map[personKey];
  if (!person || person.pendingValue <= 0.005) return;

  const message = buildWhatsAppDebtMessage(person);
  try {
    await navigator.clipboard.writeText(message);
    showToast(`📋 Resumo de ${person.name} copiado!`);
  } catch {
    showToast('⚠️ Não foi possível copiar. Use o botão Enviar WhatsApp.');
  }
}

// ============================================================================
// UTILITÁRIOS E MODAIS
// ============================================================================
function openSettingsModal() {
  if (!state.isAuthenticated) return;
  renderSettingsPriceInputs();
  const pixInput = document.getElementById('settingPixKey');
  if (pixInput) pixInput.value = state.pixKey || '';
  updateSyncStatusUI();
  document.getElementById('settingsModal').classList.remove('hidden');
}

function closeSettingsModal() {
  document.getElementById('settingsModal').classList.add('hidden');
}

function formatCurrency(value) {
  const num = Number(value) || 0;
  return num.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

let toastTimer = null;
function showToast(msg) {
  const toast = document.getElementById('toast');
  toast.textContent = msg;
  toast.classList.remove('hidden');
  if (toastTimer) clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    toast.classList.add('hidden');
  }, 3200);
}
