const SPREADSHEET_ID = '1MRmEIenXA_vKXEjGv4g4P2GvrFELSHQPBUnMO2G1ams'; // Optional fallback
const CACHE_DURATION = 19800; // 5 hours 30 minutes in seconds

function getSpreadsheet() {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {}

  if (!ss && typeof SPREADSHEET_ID !== 'undefined' && SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    try {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    } catch (e) {}
  }

  if (!ss) {
    throw new Error("No active spreadsheet found. Please bind this script to a Google Sheet (Extensions > Apps Script).");
  }

  ensureDatabaseInitialized(ss);
  return ss;
}

function ensureDatabaseInitialized(ss) {
  if (!ss) return;
  try {
    ss.setSpreadsheetTimeZone('Asia/Kolkata');
  } catch (e) {}
  
  // 1. admin sheet
  let adminSheet = ss.getSheetByName('admin');
  if (!adminSheet) {
    adminSheet = ss.insertSheet('admin');
    adminSheet.appendRow(['Username', 'Password', 'Table Layout', 'Min Amount', 'Cycle', 'Reward Value', 'Reward System Status']);
    adminSheet.appendRow(['admin', '1234', '[]', 150, 10, 150, 1]);
  } else if (adminSheet.getLastRow() < 2) {
    if (adminSheet.getLastRow() === 0) {
      adminSheet.appendRow(['Username', 'Password', 'Table Layout', 'Min Amount', 'Cycle', 'Reward Value', 'Reward System Status']);
    }
    adminSheet.appendRow(['admin', '1234', '[]', 150, 10, 150, 1]);
  }

  // 2. reward sheet (Compact JSON format)
  let rewardSheet = ss.getSheetByName('reward');
  if (!rewardSheet) {
    rewardSheet = ss.insertSheet('reward');
    rewardSheet.appendRow(['Mobile Number', 'Customer State (JSON)']);
  }

  // 3. entry sheet (Compact JSON format)
  let entrySheet = ss.getSheetByName('entry');
  if (!entrySheet) {
    entrySheet = ss.insertSheet('entry');
    entrySheet.appendRow(['Date', 'Mobile Number', 'Transaction Details (JSON)']);
  }

  // 4. category sheet
  let categorySheet = ss.getSheetByName('category');
  if (!categorySheet) {
    categorySheet = ss.insertSheet('category');
    categorySheet.appendRow(['Category Index', 'Category Name', 'Active Status']);
  }

  // 5. dishes sheet
  let dishesSheet = ss.getSheetByName('dishes');
  if (!dishesSheet) {
    dishesSheet = ss.insertSheet('dishes');
    dishesSheet.appendRow(['Category Index', 'Dish Index', 'Dish Name', 'Dish Amount', 'Active Status']);
  }

  // 6. type_flavour sheet
  let flavourSheet = ss.getSheetByName('type_flavour');
  if (!flavourSheet) {
    flavourSheet = ss.insertSheet('type_flavour');
    flavourSheet.appendRow(['Dish Index', 'Flavour Name', 'Active Status']);
  }

  // 7. resturant_partner sheet
  let partnerSheet = ss.getSheetByName('resturant_partner');
  if (!partnerSheet) {
    partnerSheet = ss.insertSheet('resturant_partner');
    partnerSheet.appendRow(['Name', 'URL']);
    partnerSheet.appendRow(['Zomato', 'https://www.zomato.com/partner']);
    partnerSheet.appendRow(['Swiggy', 'https://partner.swiggy.com/']);
  }
}

function getCachedConfig() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('adminConfig');
  if (cached) {
    try { return JSON.parse(cached); } catch(e) {}
  }

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  let data = [];
  try {
    data = sheet.getRange('A2:G2').getValues()[0];
  } catch(e) {
    data = ['admin', '1234', '[]', 150, 10, 150, 1];
  }

  const config = {
    username: String(data[0] || 'admin'),
    password: String(data[1] || '1234'),
    minAmount: Number(data[3]) || 150,
    cycle: Number(data[4]) || 10,
    rewardValue: Number(data[5]) || 150,
    rewardSystemOn: (data[6] === '' || data[6] === undefined || data[6] === null) ? true : Number(data[6]) === 1
  };

  cache.put('adminConfig', JSON.stringify(config), CACHE_DURATION);
  return config;
}

/* ───── Router ───── */
function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  let result;
  try {
    const p = e.parameter;
    switch (p.action) {
      case 'getConfig':          result = getConfigPublic(); break;
      case 'getIntegrationLinks':result = getIntegrationLinks(); break;
      case 'addIntegrationLink': result = addIntegrationLink(p.name, p.url); break;
      case 'getCustomer':        result = getCustomer(p.mobile); break;
      case 'addEntry':           result = addEntry(p); break;
      case 'claimReward':        result = claimReward(p.mobile); break;
      case 'getCustomerDetails': result = getCustomerDetails(p.mobile); break;
      case 'getAdminData':       result = getAdminData(); break;
      case 'getHeatmapData':     result = getHeatmapData(p.type); break;
      case 'getMonthDayHeatmap': result = getMonthDayHeatmap(p.type); break;
      case 'getTimeBetweenVisits': result = getTimeBetweenVisits(); break;
      case 'getAdminCreds':      result = verifyAdminCreds(p.inputUser, p.inputPass); break;
      case 'saveTableCount':     result = saveTableCount(p.count); break;
      case 'saveTableCategories': result = saveTableCategories(p.categoriesJson); break;
      case 'getTableCount':      result = getTableCount(); break;
      case 'addCategory':        result = addCategory(p.categoryName); break;
      case 'getCategories':      result = getCategories(); break;
      case 'updateCategory':     result = updateCategory(p.index, p.newName); break;
      case 'deleteCategory':     result = deleteCategory(p.index); break;
      case 'addDish':            result = addDish(p.parentIndex, p.dishName, p.amount); break;
      case 'getDishes':          result = getDishes(p.parentIndex); break;
      case 'updateDish':         result = updateDish(p.rowIndex, p.newName, p.newAmount); break;
      case 'deleteDish':         result = deleteDish(p.rowIndex); break;
      case 'addFlavour':         result = addFlavour(p.dishIndex, p.flavourName); break;
      case 'getFlavours':        result = getFlavours(p.dishIndex); break;
      case 'getFlavoursMap':     result = getFlavoursMap(); break;
      case 'updateFlavour':      result = updateFlavour(p.rowIndex, p.newName); break;
      case 'deleteFlavour':      result = deleteFlavour(p.rowIndex); break;
      case 'getAllEntries':      result = getAllEntries(); break;
      case 'getAllCacheData':    result = getAllCacheData(); break;
      case 'addbillEntry':     result = addbillEntry(p); break;
      case 'getBestSellingDishes': result = getBestSellingDishes(p.targetDate); break;
      case 'updateRewardToggle': result = updateRewardToggle(p.status); break;
      case 'updateAdminCreds':   result = updateAdminCreds(p.username, p.password); break;
      case 'updateRewardConfig': result = updateRewardConfig(p.minAmount, p.cycle, p.rewardValue); break;
      // Removed getTablesData, saveTableData, clearTableData in Phase 1
      case 'verifyAdminPassword': result = verifyAdminPassword(p.inputPass); break;
      case 'deleteEntryRow':    result = deleteEntryRow(p.mobile, p.date, p.time, p.source); break;
      case 'updateEntryRow':    result = updateEntryRow(p.mobile, p.date, p.time, p.source, p.newMobile, p.newAmount, p.newCash, p.newUpi, p.newCard, p.newMessage); break;
      default: result = { error: 'Invalid action' };
    }
  } catch (err) {
    result = { error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───── Public config (no credentials) ───── */
function getConfigPublic() {
  const c = getCachedConfig();
  return { minAmount: c.minAmount, cycle: c.cycle, rewardValue: c.rewardValue, rewardSystemOn: c.rewardSystemOn };
}

/* ───── Verify Admin Credentials (frontend-only auth) ───── */
function verifyAdminCreds(inputUser, inputPass) {
  const config = getCachedConfig();
  const match = (String(inputUser) === config.username) && (String(inputPass) === config.password);
  return { authenticated: match };
}

/* ───── Update Reward System Toggle ───── */
function updateRewardToggle(status) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  const val = Number(status) === 1 ? 1 : 0;
  sheet.getRange('G2').setValue(val);
  // Clear cached config so the new value takes effect immediately
  CacheService.getScriptCache().remove('adminConfig');
  return { success: true, rewardSystemOn: val === 1 };
}

/* ───── Get customer from reward ───── */
function getCustomer(mobile) {
  if (!mobile || String(mobile).trim() === '') {
    return { found: false, mobile: '' };
  }
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('reward');
  if (!sheet) return { found: false, mobile: String(mobile).trim() };

  const data = sheet.getDataRange().getValues();
  const config = getCachedConfig();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(mobile).trim()) {
      let state = {};
      try {
        state = typeof data[i][1] === 'object' ? data[i][1] : JSON.parse(data[i][1]);
      } catch (e) {
        state = { totalEntries: Number(data[i][1]) || 0, rewardsClaimed: Number(data[i][2]) || 0, eligible: false, lastVisitDate: '' };
      }

      const totalEntries = Number(state.totalEntries) || 0;
      const rewardsClaimed = Number(state.rewardsClaimed) || 0;
      const eligible = (totalEntries > 0) && (Math.floor(totalEntries / config.cycle) > rewardsClaimed);

      return {
        found: true,
        mobile: String(data[i][0]).trim(),
        totalEntries: totalEntries,
        rewardsClaimed: rewardsClaimed,
        eligible: eligible,
        lastVisitDate: state.lastVisitDate || '',
        row: i + 1
      };
    }
  }
  return { found: false, mobile: String(mobile).trim() };
}

/* ───── Add Entry ───── */
function addEntry(p) {
  const mobile  = p.mobile ? String(p.mobile).trim() : '';
  if (mobile === '') {
    return addbillEntry(p);
  }
  // Failsafe: if reward system is OFF, route to bill-only
  const configCheck = getCachedConfig();
  if (!configCheck.rewardSystemOn) {
    return addbillEntry(p);
  }
  const amount  = Number(p.amount);
  const date    = String(p.date);
  const time    = String(p.time);
  const message = p.message ? String(p.message) : '';
  const cashAmt = Number(p.cashAmt || 0);
  const upiAmt  = Number(p.upiAmt || 0);
  const cardAmt = Number(p.cardAmt || 0);
  const orderItems = p.orderItems ? String(p.orderItems) : '';

  const config = getCachedConfig();
  if (amount < config.minAmount) return addbillEntry(p);

  const ss = getSpreadsheet();
  const reward = ss.getSheetByName('reward');
  const data1  = reward.getDataRange().getValues();

  let customerRow = -1, totalEntries = 0, rewardsClaimed = 0, lastVisitDate = '';

  for (let i = 1; i < data1.length; i++) {
    if (String(data1[i][0]).trim() === String(mobile).trim()) {
      customerRow = i + 1;
      let state = {};
      try {
        state = typeof data1[i][1] === 'object' ? data1[i][1] : JSON.parse(data1[i][1]);
      } catch (e) {
        state = { totalEntries: Number(data1[i][1]) || 0, rewardsClaimed: Number(data1[i][2]) || 0, eligible: false, lastVisitDate: '' };
      }
      totalEntries   = Number(state.totalEntries) || 0;
      rewardsClaimed = Number(state.rewardsClaimed) || 0;
      lastVisitDate  = state.lastVisitDate || '';
      break;
    }
  }

  if (lastVisitDate === date) return addbillEntry(p);

  totalEntries += 1;
  const eligible = (totalEntries > 0) && (Math.floor(totalEntries / config.cycle) > rewardsClaimed);

  const newRewardState = {
    totalEntries: totalEntries,
    rewardsClaimed: rewardsClaimed,
    eligible: eligible,
    lastVisitDate: date
  };

  if (customerRow === -1) {
    reward.appendRow([mobile, JSON.stringify(newRewardState)]);
  } else {
    reward.getRange(customerRow, 2).setValue(JSON.stringify(newRewardState));
  }

  const entry = ss.getSheetByName('entry');
  const txPayload = {
    numEntries: totalEntries,
    amount: amount,
    date: date,
    time: time,
    message: message,
    cash: cashAmt,
    upi: upiAmt,
    card: cardAmt,
    orderItems: orderItems,
    source: 'entry'
  };

  entry.appendRow([date, mobile, JSON.stringify(txPayload)]);

  return {
    success: true, mobile: mobile, totalEntries: totalEntries,
    rewardsClaimed: rewardsClaimed, eligible: eligible,
    index: totalEntries, cycle: config.cycle, rewardValue: config.rewardValue
  };
}

/* ───── Claim Reward ───── */
function claimReward(mobile) {
  if (!mobile || String(mobile).trim() === '') {
    return { error: 'Invalid customer mobile number.' };
  }
  const config = getCachedConfig();
  const ss = getSpreadsheet();
  const reward = ss.getSheetByName('reward');
  const data1  = reward.getDataRange().getValues();

  for (let i = 1; i < data1.length; i++) {
    if (String(data1[i][0]).trim() === String(mobile).trim()) {
      let state = {};
      try {
        state = typeof data1[i][1] === 'object' ? data1[i][1] : JSON.parse(data1[i][1]);
      } catch (e) {
        state = { totalEntries: Number(data1[i][1]) || 0, rewardsClaimed: Number(data1[i][2]) || 0, eligible: false, lastVisitDate: '' };
      }

      const totalEntries   = Number(state.totalEntries) || 0;
      let rewardsClaimed   = Number(state.rewardsClaimed) || 0;
      const eligible       = (totalEntries > 0) && (Math.floor(totalEntries / config.cycle) > rewardsClaimed);

      if (!eligible)
        return { error: 'Customer is not eligible for reward right now.' };

      rewardsClaimed += 1;
      const newEligible = (totalEntries > 0) && (Math.floor(totalEntries / config.cycle) > rewardsClaimed);

      state.rewardsClaimed = rewardsClaimed;
      state.eligible = newEligible;

      reward.getRange(i + 1, 2).setValue(JSON.stringify(state));

      return {
        success: true, mobile: mobile, totalEntries: totalEntries,
        rewardsClaimed: rewardsClaimed, eligible: newEligible,
        rewardValue: config.rewardValue, cycle: config.cycle
      };
    }
  }
  return { error: 'Customer not found' };
}

/* ───── Customer Details (entry) ───── */
function getCustomerDetails(mobile) {
  const config = getCachedConfig();
  if (!mobile || String(mobile).trim() === '') {
    return { entries: [], cycle: config.cycle, rewardValue: config.rewardValue };
  }
  const ss = getSpreadsheet();
  const entry = ss.getSheetByName('entry');
  if (!entry) return { entries: [], cycle: config.cycle, rewardValue: config.rewardValue };
  const data   = entry.getDataRange().getValues();
  const entries = [];

  for (let i = 1; i < data.length; i++) {
    const rowMobile = String(data[i][1] || '').trim();
    if (rowMobile === String(mobile).trim()) {
      let tx = {};
      try {
        tx = typeof data[i][2] === 'object' ? data[i][2] : JSON.parse(data[i][2]);
      } catch (e) {
        tx = { amount: Number(data[i][2]) || 0, date: String(data[i][0]), time: '' };
      }

      let dStr = tx.date;
      if (!dStr) {
        if (data[i][0] instanceof Date) {
          try { dStr = Utilities.formatDate(data[i][0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
        } else {
          dStr = String(data[i][0] || '').trim();
        }
      }

      entries.push({
        mobile: rowMobile,
        index: (tx.numEntries !== null && tx.numEntries !== undefined && tx.numEntries !== '') ? Number(tx.numEntries) : '-',
        amount: Number(tx.amount) || 0,
        date: dStr,
        time: tx.time || '',
        message: tx.message || ''
      });
    }
  }
  return { entries: entries, cycle: config.cycle, rewardValue: config.rewardValue };
}

/* ───── Admin Data ───── */
function getAdminData() {
  const ss     = getSpreadsheet();
  const config = getCachedConfig();
  const cData  = ss.getSheetByName('reward').getDataRange().getValues().slice(1);
  const tData  = ss.getSheetByName('entry').getDataRange().getValues().slice(1);

  // Parse all customer records strictly from reward sheet (Column B JSON)
  const rewardCustomers = [];
  let totalLoyaltyVisits = 0;
  let repeatCount = 0;
  let newCount = 0;
  
  const visitFrequencyDist = {
    '1 Visit': 0,
    '2 Visits': 0,
    '3-4 Visits': 0,
    '5-9 Visits': 0,
    '10+ Visits': 0
  };

  cData.forEach(r => {
    const m = String(r[0] || '').trim();
    if (!m) return;

    let state = {};
    if (r[1]) {
      try { state = typeof r[1] === 'object' ? r[1] : JSON.parse(r[1]); } catch (e) {}
    }

    const entries = Number(state.totalEntries) || 0;
    const claimed = Number(state.rewardsClaimed) || 0;
    const elig = (entries > 0) && (Math.floor(entries / config.cycle) > claimed);
    const lvd = state.lastVisitDate ? String(state.lastVisitDate).trim() : '';

    rewardCustomers.push({
      mobile: m,
      entries: entries,
      rewardsClaimed: claimed,
      eligible: elig,
      lastVisitDate: lvd
    });

    totalLoyaltyVisits += entries;

    if (entries > 1) {
      repeatCount++;
    } else if (entries === 1) {
      newCount++;
    }

    if (entries === 1) visitFrequencyDist['1 Visit']++;
    else if (entries === 2) visitFrequencyDist['2 Visits']++;
    else if (entries >= 3 && entries <= 4) visitFrequencyDist['3-4 Visits']++;
    else if (entries >= 5 && entries <= 9) visitFrequencyDist['5-9 Visits']++;
    else if (entries >= 10) visitFrequencyDist['10+ Visits']++;
  });

  const totalCustomers = rewardCustomers.length;
  const topCustomers   = [...rewardCustomers].sort((a, b) => b.entries - a.entries).slice(0, 10);
  const avgVisits      = totalCustomers > 0 ? Math.round((totalLoyaltyVisits / totalCustomers) * 100) / 100 : 0;
  const repeatRate     = totalCustomers > 0 ? Math.round((repeatCount / totalCustomers) * 1000) / 10 : 0;

  const totalVisits    = tData.length;
  const rewardsGiven   = rewardCustomers.reduce((s, r) => s + r.rewardsClaimed, 0);
  const rewardsPending = rewardCustomers.filter(r => r.eligible).length;

  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  let todayCount = 0;
  let todayAmount = 0;
  let totalAmount = 0;

  tData.forEach(r => {
    let tx = {};
    if (r[2]) {
      try { tx = typeof r[2] === 'object' ? r[2] : JSON.parse(r[2]); } catch (e) {}
    }
    const amt = Number(tx.amount) || 0;
    
    let dStr = tx.date;
    if (!dStr) {
      if (r[0] instanceof Date) {
        try { dStr = Utilities.formatDate(r[0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
      } else {
        dStr = String(r[0] || '').trim();
      }
    }

    totalAmount += amt;
    if (dStr === today) {
      todayCount++;
      todayAmount += amt;
    }
  });

  const totalLength = tData.length;
  const avgBilling  = totalLength > 0 ? Math.round(totalAmount / totalLength) : 0;

  const possibleRewards = totalCustomers > 0 ? rewardCustomers.reduce((s, r) => s + Math.floor(r.entries / config.cycle), 0) : 0;
  const conversionRate  = possibleRewards > 0 ? Math.round((rewardsGiven / possibleRewards) * 10000) / 100 : 0;

  return {
    totalCustomers, totalVisits, rewardsGiven, rewardsPending,
    todayCount, todayAmount, avgBilling, topCustomers,
    rewardCustomers, visitFrequencyDist, repeatRate,
    repeatCount, newCount, avgVisits, conversionRate,
    config: { cycle: config.cycle, rewardValue: config.rewardValue, minAmount: config.minAmount }
  };
}

/* ───── Heatmap (heavy) ───── */
function getHeatmapData(type) {
  const ss   = getSpreadsheet();
  const data = ss.getSheetByName('entry').getDataRange().getValues().slice(1);
  const matrix = Array.from({ length: 7 }, () => Array(24).fill(0));

  data.forEach(r => {
    try {
      let tx = {};
      if (r[2]) {
        try { tx = typeof r[2] === 'object' ? r[2] : JSON.parse(r[2]); } catch (e) {}
      }
      
      let dStr = tx.date;
      if (!dStr) {
        if (r[0] instanceof Date) {
          try { dStr = Utilities.formatDate(r[0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
        } else {
          dStr = String(r[0] || '').trim();
        }
      }

      const timeStr = String(tx.time || '').trim();
      const amt = Number(tx.amount) || 0;

      let day = -1;
      const dParts = dStr.split('-');
      if (dParts.length === 3) {
        day = new Date(Number(dParts[0]), Number(dParts[1]) - 1, Number(dParts[2])).getDay();
      }

      let hour = -1;
      if (timeStr.includes('AM') || timeStr.includes('PM') || timeStr.includes('am') || timeStr.includes('pm')) {
        const match = timeStr.match(/(\d+):(\d+)(?::(\d+))?\s*(AM|PM|am|pm)/i);
        if (match) {
          let h = parseInt(match[1], 10);
          const isPM = match[4].toUpperCase() === 'PM';
          if (isPM && h < 12) h += 12;
          else if (!isPM && h === 12) h = 0;
          hour = h;
        }
      } else {
        hour = parseInt(timeStr.split(':')[0], 10);
      }

      if (!isNaN(day) && hour >= 0 && hour < 24) {
        matrix[day][hour] += (type === 'amount') ? amt : 1;
      }
    } catch (_) {}
  });

  return { matrix: matrix };
}

/* ───── Month-Day Heatmap (heavy) ───── */
function getMonthDayHeatmap(type) {
  const ss   = getSpreadsheet();
  const data = ss.getSheetByName('entry').getDataRange().getValues().slice(1);
  const matrix = Array.from({ length: 12 }, () => Array(31).fill(0));

  data.forEach(r => {
    try {
      let tx = {};
      if (r[2]) {
        try { tx = typeof r[2] === 'object' ? r[2] : JSON.parse(r[2]); } catch (e) {}
      }
      
      let dStr = tx.date;
      if (!dStr) {
        if (r[0] instanceof Date) {
          try { dStr = Utilities.formatDate(r[0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
        } else {
          dStr = String(r[0] || '').trim();
        }
      }

      const parts = dStr.split('-');
      if (parts.length === 3) {
        const month = parseInt(parts[1], 10) - 1;
        const day = parseInt(parts[2], 10) - 1;

        if (month >= 0 && month < 12 && day >= 0 && day < 31) {
          let val = 1;
          if (type === 'amount') val = Number(tx.amount) || 0;
          else if (type === 'cash') val = Number(tx.cash) || 0;
          else if (type === 'upi') val = Number(tx.upi) || 0;
          else if (type === 'card') val = Number(tx.card) || 0;
          matrix[month][day] += val;
        }
      }
    } catch (_) {}
  });

  return { matrix: matrix };
}

/* ───── Customer Visit Frequency Distribution (reward sheet only) ───── */
function getTimeBetweenVisits() {
  const ss = getSpreadsheet();
  const cData = ss.getSheetByName('reward').getDataRange().getValues().slice(1);

  const dist = {
    '1 Visit': 0,
    '2 Visits': 0,
    '3-4 Visits': 0,
    '5-9 Visits': 0,
    '10+ Visits': 0
  };

  let totalVisits = 0;
  let totalCustomers = 0;
  let repeatCount = 0;

  cData.forEach(r => {
    const m = String(r[0] || '').trim();
    if (!m) return;

    let state = {};
    if (r[1]) {
      try { state = typeof r[1] === 'object' ? r[1] : JSON.parse(r[1]); } catch (e) {}
    }

    const entries = Number(state.totalEntries) || 0;
    totalCustomers++;
    totalVisits += entries;
    if (entries > 1) repeatCount++;

    if (entries === 1) dist['1 Visit']++;
    else if (entries === 2) dist['2 Visits']++;
    else if (entries >= 3 && entries <= 4) dist['3-4 Visits']++;
    else if (entries >= 5 && entries <= 9) dist['5-9 Visits']++;
    else if (entries >= 10) dist['10+ Visits']++;
  });

  const avg = totalCustomers > 0 ? Math.round((totalVisits / totalCustomers) * 100) / 100 : 0;
  const repeatRate = totalCustomers > 0 ? Math.round((repeatCount / totalCustomers) * 1000) / 10 : 0;

  return {
    avg,
    totalCustomers,
    repeatCount,
    repeatRate,
    distribution: dist
  };
}

/* ───── POS System Features ───── */

function saveTableCount(count) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  sheet.getRange(2, 3).setValue(count);
  CacheService.getScriptCache().remove('adminConfig');
  return { success: true, count: count };
}

function saveTableCategories(categoriesJson) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  sheet.getRange(2, 3).setValue(categoriesJson);
  CacheService.getScriptCache().remove('adminConfig');
  return { success: true };
}

function getTableCount() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  const rawData = sheet.getRange(2, 3).getValue();
  let categories = [];
  let totalCount = 0;
  
  try {
    const parsed = JSON.parse(rawData);
    if (Array.isArray(parsed)) {
      categories = parsed;
    }
  } catch (e) {
    // rawData is a plain table count number
    const count = Number(rawData) || 0;
    if (count > 0) {
      categories = [{ id: 1, name: 'General', count: count }];
    }
  }
  
  categories.forEach(c => {
    totalCount += Number(c.count) || 0;
  });
  
  return { count: totalCount, categories: categories };
}

function addCategory(categoryName) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('category');
  if (!sheet) {
    sheet = ss.insertSheet('category');
    sheet.appendRow(['Category Index', 'Category Name', 'Active Status']);
  }
  const data = sheet.getDataRange().getValues();
  let maxIndex = 0;
  for (let i = 1; i < data.length; i++) {
    const idx = Number(data[i][0]);
    if (idx > maxIndex) maxIndex = idx;
  }
  const newIndex = maxIndex + 1;
  sheet.appendRow([newIndex, categoryName, 1]);
  return { success: true, index: newIndex, name: categoryName, status: 1 };
}

function getCategories() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('category');
  if (!sheet) return { categories: [] };
  const data = sheet.getDataRange().getValues();
  const categories = [];
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][2]) === 1) {
      categories.push({
        index: Number(data[i][0]),
        name: String(data[i][1]),
        status: 1
      });
    }
  }
  return { categories: categories };
}

function updateCategory(index, newName) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('category');
  if (!sheet) return { error: 'category not found' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][0]) === Number(index)) {
      sheet.getRange(i + 1, 2).setValue(newName);
      return { success: true };
    }
  }
  return { error: 'Category not found' };
}

function deleteCategory(index) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('category');
  if (!sheet) return { error: 'category not found' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][0]) === Number(index)) {
      sheet.getRange(i + 1, 3).setValue(0);
      return { success: true };
    }
  }
  return { error: 'Category not found' };
}

function addDish(parentIndex, dishName, amount) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('dishes');
  if (!sheet) {
    sheet = ss.insertSheet('dishes');
    sheet.appendRow(['Category Index', 'Dish Index', 'Dish Name', 'Dish Amount', 'Active Status']);
  }
  const data = sheet.getDataRange().getValues();
  let maxIndex = 0;
  for (let i = 1; i < data.length; i++) {
    const idx = Number(data[i][1]); // Dish Index is column B
    if (idx > maxIndex) maxIndex = idx;
  }
  const newIndex = maxIndex + 1;
  sheet.appendRow([parentIndex, newIndex, dishName, amount, 1]);
  return { success: true, dishIndex: newIndex };
}

function getDishes(parentIndex) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('dishes');
  if (!sheet) return { dishes: [] };
  
  // if parentIndex is not provided, fetch all active dishes (useful for admin dropdown)
  const fetchAll = parentIndex === undefined || parentIndex === null || parentIndex === '';

  const data = sheet.getDataRange().getValues();
  const dishes = [];
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][4]) === 1 && (fetchAll || Number(data[i][0]) === Number(parentIndex))) {
      dishes.push({
        parentIndex: Number(data[i][0]),
        dishIndex: Number(data[i][1]),
        name: String(data[i][2]),
        amount: Number(data[i][3]),
        status: 1,
        rowIndex: i + 1
      });
    }
  }
  return { dishes: dishes };
}

function updateDish(rowIndex, newName, newAmount) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('dishes');
  if (!sheet) return { error: 'dishes not found' };
  sheet.getRange(rowIndex, 3).setValue(newName); // Column C
  sheet.getRange(rowIndex, 4).setValue(newAmount); // Column D
  return { success: true };
}

function deleteDish(rowIndex) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('dishes');
  if (!sheet) return { error: 'dishes not found' };
  sheet.getRange(rowIndex, 5).setValue(0); // Column E
  return { success: true };
}

/* ───── Dish Flavours (type_flavour) ───── */

function addFlavour(dishIndex, flavourName) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('type_flavour');
  if (!sheet) {
    sheet = ss.insertSheet('type_flavour');
    sheet.appendRow(['Dish Index', 'Type / Flavour Name', 'Status']);
  }
  sheet.appendRow([dishIndex, flavourName, 1]);
  return { success: true };
}

function getFlavours(dishIndex) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('type_flavour');
  if (!sheet) return { flavours: [] };
  
  const data = sheet.getDataRange().getValues();
  const flavours = [];
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][2]) === 1 && Number(data[i][0]) === Number(dishIndex)) {
      flavours.push({
        dishIndex: Number(data[i][0]),
        name: String(data[i][1]),
        status: 1,
        rowIndex: i + 1
      });
    }
  }
  return { flavours: flavours };
}

function getFlavoursMap() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('type_flavour');
  if (!sheet) return { flavoursMap: {} };
  
  const data = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][2]) === 1) {
      const dIndex = String(data[i][0]);
      if (!map[dIndex]) map[dIndex] = [];
      map[dIndex].push(String(data[i][1]));
    }
  }
  return { flavoursMap: map };
}

function updateFlavour(rowIndex, newName) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('type_flavour');
  if (!sheet) return { error: 'type_flavour not found' };
  sheet.getRange(rowIndex, 2).setValue(newName);
  return { success: true };
}

function deleteFlavour(rowIndex) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('type_flavour');
  if (!sheet) return { error: 'type_flavour not found' };
  sheet.getRange(rowIndex, 3).setValue(0);
  return { success: true };
}

/* ───── Sheet 7 Entries (Uncounted & Duplicates) ───── */

function addbillEntry(p) {
  const mobile  = p.mobile ? String(p.mobile).trim() : '';
  const amount  = Number(p.amount);
  const date    = String(p.date);
  const time    = String(p.time);
  const message = p.message ? String(p.message) : '';
  const cashAmt = Number(p.cashAmt || 0);
  const upiAmt  = Number(p.upiAmt || 0);
  const cardAmt = Number(p.cardAmt || 0);
  const orderItems = p.orderItems ? String(p.orderItems) : '';

  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('entry');
  if (!sheet) {
    sheet = ss.insertSheet('entry');
    sheet.appendRow(['Date', 'Mobile Number', 'Transaction Details (JSON)']);
  }

  const txPayload = {
    numEntries: null,
    amount: amount,
    date: date,
    time: time,
    message: message,
    cash: cashAmt,
    upi: upiAmt,
    card: cardAmt,
    orderItems: orderItems,
    source: 'bill'
  };

  sheet.appendRow([date, mobile, JSON.stringify(txPayload)]);
  
  if (mobile && mobile.trim() !== '') {
    const config = getCachedConfig();
    if (config.rewardSystemOn) {
      const cust = getCustomer(mobile);
      if (cust.found) {
        return { 
          success: true, 
          mobile: cust.mobile, 
          totalEntries: cust.totalEntries,
          rewardsClaimed: cust.rewardsClaimed, 
          eligible: cust.eligible,
          cycle: config.cycle,
          rewardValue: config.rewardValue,
          isDegradedBill: true
        };
      }
    }
  }
  
  return { success: true };
}

function getAllEntries() {
  const ss = getSpreadsheet();
  const s2Sheet = ss.getSheetByName('entry');
  const tData = s2Sheet ? s2Sheet.getDataRange().getValues().slice(1) : [];

  const entries = [];

  tData.forEach(r => {
    const mobileCol = String(r[1] || '').trim();
    
    let tx = {};
    if (r[2]) {
      try {
        tx = typeof r[2] === 'object' ? r[2] : JSON.parse(r[2]);
      } catch (e) {
        tx = {};
      }
    }

    let dStr = tx.date;
    if (!dStr) {
      if (r[0] instanceof Date) {
        try { dStr = Utilities.formatDate(r[0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
      } else {
        dStr = String(r[0] || '').trim();
      }
    }

    const isBill = tx.numEntries === null || tx.numEntries === undefined || tx.numEntries === '' || tx.source === 'bill';

    entries.push({
      mobile: tx.mobile || mobileCol,
      numEntries: isBill ? null : Number(tx.numEntries),
      amount: Number(tx.amount || 0),
      date: dStr,
      time: tx.time || '',
      message: tx.message || '',
      cash: Number(tx.cash || 0),
      upi: Number(tx.upi || 0),
      card: Number(tx.card || 0),
      orderItems: tx.orderItems ? String(tx.orderItems) : '',
      source: isBill ? 'bill' : 'entry'
    });
  });

  entries.sort((a, b) => {
    const dateTimeA = (a.date || '') + 'T' + (a.time || '');
    const dateTimeB = (b.date || '') + 'T' + (b.time || '');
    return dateTimeB.localeCompare(dateTimeA);
  });

  return entries;
}

/* ───── Best Selling Dishes Dynamic Aggregation ───── */
function getBestSellingDishes(targetDate) {
  const ss = getSpreadsheet();
  const s2Sheet = ss.getSheetByName('entry');
  const s2Data = s2Sheet ? s2Sheet.getDataRange().getValues().slice(1) : [];
  
  const dailyAgg = {};
  const overallAgg = {};
  
  s2Data.forEach(row => {
    let tx = {};
    if (row[2]) {
      try { tx = typeof row[2] === 'object' ? row[2] : JSON.parse(row[2]); } catch (e) {}
    }
    
    let dateStr = tx.date;
    if (!dateStr) {
      if (row[0] instanceof Date) {
        try { dateStr = Utilities.formatDate(row[0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch (_) {}
      } else {
        dateStr = String(row[0] || '').trim();
      }
    }

    const itemsJson = tx.orderItems || '';
    if (!itemsJson) return;

    try {
      const items = JSON.parse(itemsJson);
      if (!Array.isArray(items)) return;
      
      items.forEach(item => {
        const category = String(item.categoryName || 'Unknown');
        const dishName = String(item.dishName || '');
        const flavour = String(item.flavour || '');
        const qty = Number(item.qty) || 0;
        
        const key = category + '||' + dishName + '||' + flavour;
        
        // Overall
        if (!overallAgg[key]) {
          overallAgg[key] = { category, dishName, flavour, qty: 0 };
        }
        overallAgg[key].qty += qty;
        
        // Daily
        if (targetDate && dateStr === targetDate) {
          if (!dailyAgg[key]) {
            dailyAgg[key] = { category, dishName, flavour, qty: 0 };
          }
          dailyAgg[key].qty += qty;
        }
      });
    } catch (_) {}
  });
  
  const dailyList = Object.keys(dailyAgg).map(k => dailyAgg[k])
    .sort((a, b) => b.qty - a.qty)
    .slice(0, 5);
    
  const overallList = Object.keys(overallAgg).map(k => overallAgg[k])
    .sort((a, b) => b.qty - a.qty)
    .slice(0, 5);
    
  return { daily: dailyList, overall: overallList };
}

/* ══════════════════════════════════════════════════
   THIRD-PARTY INTEGRATION DOCK (resturant_partner)
═════════════════════════════════════════════════════ */

function getIntegrationLinks() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('resturant_partner');
  
  if (!sheet) {
    // Initialize sheet with defaults
    sheet = ss.insertSheet('resturant_partner');
    sheet.appendRow(['Name', 'URL']);
    sheet.appendRow(['Zomato', 'https://www.zomato.com/partner']);
    sheet.appendRow(['Swiggy', 'https://partner.swiggy.com/']);
    
    return { 
      links: [
        {name: 'Zomato', url: 'https://www.zomato.com/partner'},
        {name: 'Swiggy', url: 'https://partner.swiggy.com/'}
      ] 
    };
  }
  
  const data = sheet.getDataRange().getValues().slice(1); // skip header
  const links = data.map(r => ({ name: r[0], url: r[1] }));
  return { links };
}

function addIntegrationLink(name, url) {
  if (!name || !url) return { error: 'Name and URL are required' };
  
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('resturant_partner');
  
  if (!sheet) {
    sheet = ss.insertSheet('resturant_partner');
    sheet.appendRow(['Name', 'URL']);
    sheet.appendRow(['Zomato', 'https://www.zomato.com/partner']);
    sheet.appendRow(['Swiggy', 'https://partner.swiggy.com/']);
  }
  
  sheet.appendRow([name, url]);
  return { success: true };
}

/* ══════════════════════════════════════════════════
   ADMIN SETTINGS & REWARD CONTROLS
═════════════════════════════════════════════════════ */

function updateAdminCreds(username, password) {
  if (!username || !password || String(username).trim() === '' || String(password).trim() === '') {
    return { error: 'Username and password cannot be empty.' };
  }
  
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  sheet.getRange('A2').setValue(String(username).trim());
  sheet.getRange('B2').setValue(String(password).trim());
  
  // Clear cached config so the new credentials take effect immediately
  CacheService.getScriptCache().remove('adminConfig');
  return { success: true };
}

function updateRewardConfig(minAmount, cycle, rewardValue) {
  const minAmtNum = Number(minAmount);
  const cycleNum = Number(cycle);
  const rewardValNum = Number(rewardValue);
  
  if (isNaN(minAmtNum) || minAmtNum < 0) {
    return { error: 'Minimum amount must be a positive number.' };
  }
  if (isNaN(cycleNum) || cycleNum < 1) {
    return { error: 'Visits cycle length must be at least 1.' };
  }
  if (isNaN(rewardValNum) || rewardValNum < 0) {
    return { error: 'Reward valuation amount must be a positive number.' };
  }
  
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('admin');
  
  sheet.getRange('D2').setValue(minAmtNum);
  sheet.getRange('E2').setValue(cycleNum);
  sheet.getRange('F2').setValue(rewardValNum);
  
  // Clear cached config so changes take effect immediately
  CacheService.getScriptCache().remove('adminConfig');
  
  return { success: true, minAmount: minAmtNum, cycle: cycleNum, rewardValue: rewardValNum };
}

/* ───── Verify Admin Password ───── */
function verifyAdminPassword(password) {
  const config = getCachedConfig();
  const match = (String(password) === config.password);
  return { authenticated: match };
}

/* ───── Helper to find row index of entry/bill in compact JSON ───── */
function findRowIndex(sheetName, mobile, dateStr, timeStr) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('entry');
  if (!sheet) return -1;
  const values = sheet.getDataRange().getValues();

  const targetMobile = String(mobile || '').trim();
  const targetDate = String(dateStr || '').trim();
  const targetTime = String(timeStr || '').trim();

  for (let i = 1; i < values.length; i++) {
    let tx = {};
    if (values[i][2]) {
      try { tx = typeof values[i][2] === 'object' ? values[i][2] : JSON.parse(values[i][2]); } catch (e) {}
    }

    // Resolve Row Mobile
    let rowMobile = String(values[i][1] || '').trim();
    if (!rowMobile && tx.mobile) rowMobile = String(tx.mobile).trim();

    // Resolve Row Date
    let rowDate = tx.date ? String(tx.date).trim() : '';
    if (!rowDate) {
      if (values[i][0] instanceof Date) {
        try { rowDate = Utilities.formatDate(values[i][0], 'Asia/Kolkata', 'yyyy-MM-dd'); } catch(_) {}
      } else {
        rowDate = String(values[i][0] || '').trim();
      }
    }

    // Resolve Row Time
    const rowTime = tx.time ? String(tx.time).trim() : '';

    // Mobile Match (exact match or both empty/anonymous)
    const mobileMatch = (rowMobile === targetMobile) || (!rowMobile && !targetMobile);

    // Date Match
    const dateMatch = (rowDate === targetDate);

    // Time Match (exact match, substring match, or ignore whitespace/case)
    let timeMatch = false;
    if (!targetTime && !rowTime) {
      timeMatch = true;
    } else if (targetTime && rowTime) {
      timeMatch = (rowTime === targetTime) ||
                  (rowTime.substring(0, 5) === targetTime.substring(0, 5)) ||
                  (rowTime.replace(/\s+/g, '').toLowerCase() === targetTime.replace(/\s+/g, '').toLowerCase());
    }

    if (mobileMatch && dateMatch && timeMatch) {
      return i + 1; // 1-based row index
    }
  }
  return -1;
}

/* ───── Helper to recalculate reward stats for a mobile number ───── */
function decrementRewardForMobile(mobile) {
  const ss = getSpreadsheet();
  const rewardSheet = ss.getSheetByName('reward');
  if (!rewardSheet) return;

  const rewardData = rewardSheet.getDataRange().getValues();
  let customerRow = -1;
  let state = null;

  for (let i = 1; i < rewardData.length; i++) {
    if (String(rewardData[i][0]).trim() === String(mobile).trim()) {
      customerRow = i + 1;
      try {
        state = typeof rewardData[i][1] === 'object' ? rewardData[i][1] : JSON.parse(rewardData[i][1]);
      } catch (e) {}
      break;
    }
  }

  if (customerRow !== -1 && state) {
    const currentTotal = Number(state.totalEntries) || 0;
    const currentClaimed = Number(state.rewardsClaimed) || 0;
    if (currentTotal > 0) {
      const newTotal = currentTotal - 1;
      if (newTotal === 0 && currentClaimed === 0) {
        rewardSheet.deleteRow(customerRow);
      } else {
        const config = getCachedConfig();
        const eligible = (newTotal > 0) && (Math.floor(newTotal / config.cycle) > currentClaimed);
        state.totalEntries = newTotal;
        state.eligible = eligible;
        rewardSheet.getRange(customerRow, 2).setValue(JSON.stringify(state));
      }
    }
  }
}

/* ───── Delete Entry Row ───── */
function deleteEntryRow(mobile, dateStr, timeStr, source) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('entry');
  if (!sheet) return { error: 'Sheet not found' };

  const rowIdx = findRowIndex('entry', mobile, dateStr, timeStr);
  if (rowIdx === -1) {
    return { error: 'Transaction not found in database' };
  }

  const rawJson = sheet.getRange(rowIdx, 3).getValue();
  let tx = {};
  try { tx = typeof rawJson === 'object' ? rawJson : JSON.parse(rawJson); } catch (e) {}
  const isLoyalty = tx.numEntries !== null && tx.numEntries !== undefined && tx.numEntries !== '' && tx.source !== 'bill';

  sheet.deleteRow(rowIdx);

  if (isLoyalty && mobile) {
    decrementRewardForMobile(mobile);
  }

  return { success: true };
}

/* ───── Update Entry Row ───── */
function updateEntryRow(mobile, dateStr, timeStr, source, newMobile, newAmount, newCash, newUpi, newCard, newMessage) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('entry');
  if (!sheet) return { error: 'Sheet not found' };

  const rowIdx = findRowIndex('entry', mobile, dateStr, timeStr);
  if (rowIdx === -1) {
    return { error: 'Transaction not found in database' };
  }

  const rawJson = sheet.getRange(rowIdx, 3).getValue();
  let tx = {};
  try { tx = typeof rawJson === 'object' ? rawJson : JSON.parse(rawJson); } catch (e) {}

  tx.mobile = String(newMobile || '').trim();
  tx.amount = Number(newAmount);
  tx.date = dateStr;
  tx.time = timeStr;
  tx.message = newMessage;
  tx.cash = Number(newCash);
  tx.upi = Number(newUpi);
  tx.card = Number(newCard);

  sheet.getRange(rowIdx, 1).setValue(dateStr);
  sheet.getRange(rowIdx, 2).setValue(String(newMobile || '').trim());
  sheet.getRange(rowIdx, 3).setValue(JSON.stringify(tx));

  return { success: true };
}

/* ───── Combined Cache Endpoint ───── */
function getAllCacheData() {
  return {
    config: getConfigPublic(),
    entries: getAllEntries(),
    adminData: getAdminData(),
    categories: getCategories(),
    tableCount: getTableCount(),
    dishes: getDishes(),
    flavoursMap: getFlavoursMap()
  };
}



