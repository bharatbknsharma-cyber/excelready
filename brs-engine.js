// brs-engine.js (Phase 1: Accounting Integrity Remediated)
// Deterministic Bank Reconciliation, Digital PDF & Scanned PDF OCR Engine for Excel Ready (by CA Ready)
// Runs 100% client-side in the browser. Zero financial data is sent to any server or third-party AI API.

(function (window) {
  'use strict';

  const BRS = {};

  // =========================================================
  // 1. INDIAN DATE & NUMBER PARSERS
  // =========================================================
  const MONTHS = {
    jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
    jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
  };

  BRS.parseIndianDate = function (val) {
    if (val === null || val === undefined || val === '') return null;
    if (val instanceof Date && !isNaN(val.getTime())) {
      return new Date(Date.UTC(val.getFullYear(), val.getMonth(), val.getDate()));
    }
    if (typeof val === 'number' && val > 20000 && val < 80000) {
      const utcDays = Math.floor(val - 25569);
      return new Date(utcDays * 86400 * 1000);
    }
    const s = String(val).trim();
    if (!s) return null;

    let m = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/);
    if (m) {
      let d = parseInt(m[1], 10);
      let mo = parseInt(m[2], 10) - 1;
      let y = parseInt(m[3], 10);
      if (y < 100) y += y < 50 ? 2000 : 1900;
      if (mo >= 0 && mo <= 11 && d >= 1 && d <= 31) {
        return new Date(Date.UTC(y, mo, d));
      }
    }

    m = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
    if (m) {
      let y = parseInt(m[1], 10);
      let mo = parseInt(m[2], 10) - 1;
      let d = parseInt(m[3], 10);
      return new Date(Date.UTC(y, mo, d));
    }

    m = s.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3})[A-Za-z]*[\s\-\/](\d{2,4})$/);
    if (m) {
      let d = parseInt(m[1], 10);
      let mo = MONTHS[m[2].toLowerCase()];
      let y = parseInt(m[3], 10);
      if (y < 100) y += y < 50 ? 2000 : 1900;
      if (mo !== undefined) return new Date(Date.UTC(y, mo, d));
    }

    const parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return new Date(Date.UTC(parsed.getFullYear(), parsed.getMonth(), parsed.getDate()));
    }
    return null;
  };

  BRS.formatDate = function (dt) {
    if (!dt) return '';
    const d = String(dt.getUTCDate()).padStart(2, '0');
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const y = dt.getUTCFullYear();
    return `${d}/${m}/${y}`;
  };

  BRS.daysBetween = function (d1, d2) {
    if (!d1 || !d2) return Infinity;
    return Math.round(Math.abs(d1.getTime() - d2.getTime()) / 86400000);
  };

  BRS.parseAmount = function (val) {
    if (val === null || val === undefined || val === '') return { value: 0, indicator: null };
    if (typeof val === 'number') return { value: val, indicator: null };
    let s = String(val).trim();
    if (!s || s === '-' || s.toLowerCase() === 'nil') return { value: 0, indicator: null };

    let indicator = null;
    if (/\bdr\.?$/i.test(s)) { indicator = 'DR'; s = s.replace(/\bdr\.?$/i, '').trim(); }
    else if (/\bcr\.?$/i.test(s)) { indicator = 'CR'; s = s.replace(/\bcr\.?$/i, '').trim(); }

    let neg = false;
    if (s.startsWith('(') && s.endsWith(')')) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/[₹$,\s]/g, '').replace(/INR/gi, '');
    const num = parseFloat(s);
    if (isNaN(num)) return { value: 0, indicator };
    return { value: neg ? -Math.abs(num) : num, indicator };
  };

  BRS.round2 = function (n) {
    return Math.round((n + Number.EPSILON) * 100) / 100;
  };

  BRS.toPaise = function (n) {
    return Math.round((Number(n) || 0) * 100);
  };

  // =========================================================
  // 2. COLUMN AUTO-DETECTION & M4 VALIDATION
  // =========================================================
  BRS.autoMapColumns = function (headers, type) {
    const hNorm = headers.map(h => String(h || '').toLowerCase().trim());
    const find = (patterns) => {
      for (const p of patterns) {
        const idx = hNorm.findIndex(h => h.includes(p));
        if (idx !== -1) return idx;
      }
      return -1;
    };

    if (type === 'book') {
      return {
        date: find(['txn date', 'transaction date', 'voucher date', 'date']),
        narration: find(['narration', 'particular', 'description', 'details', 'remarks']),
        debit: find(['debit', 'dr amount', 'dr.', 'receipt', 'deposit']),
        credit: find(['credit', 'cr amount', 'cr.', 'payment', 'withdrawal']),
        amount: find(['amount', 'net amount', 'value']),
        drcr: find(['dr/cr', 'drcr', 'type', 'indicator', 'cr/dr']),
        ref: find(['utr', 'ref', 'cheque', 'chq', 'instrument', 'voucher no'])
      };
    } else {
      return {
        date: find(['txn date', 'transaction date', 'value date', 'date']),
        narration: find(['narration', 'description', 'particular', 'remarks', 'details']),
        withdrawal: find(['withdrawal', 'debit', 'dr', 'paid']),
        deposit: find(['deposit', 'credit', 'cr', 'received']),
        amount: find(['amount', 'net amount', 'txn amount']),
        drcr: find(['dr/cr', 'drcr', 'type', 'indicator', 'cr/dr']),
        balance: find(['balance', 'closing']),
        ref: find(['utr', 'ref', 'cheque', 'chq', 'instrument', 'txn id'])
      };
    }
  };

  // M4: Mandatory Field Validation
  BRS.validateMapping = function (mapping, type) {
    const label = type === 'book' ? 'Bank Book' : 'Bank Statement';
    if (!mapping || mapping.date === undefined || mapping.date < 0) {
      return { valid: false, error: `${label}: Transaction Date column is required. Please map the Date column before reconciling.` };
    }
    if (type === 'book') {
      const hasDrCrCols = (mapping.debit >= 0 || mapping.credit >= 0);
      const hasAmountCol = (mapping.amount >= 0);
      if (!hasDrCrCols && !hasAmountCol) {
        return { valid: false, error: `${label}: You must map either Debit/Credit columns or an Amount column.` };
      }
    } else {
      const hasWdDpCols = (mapping.withdrawal >= 0 || mapping.deposit >= 0);
      const hasAmountCol = (mapping.amount >= 0);
      if (!hasWdDpCols && !hasAmountCol) {
        return { valid: false, error: `${label}: You must map either Withdrawal/Deposit columns or an Amount column.` };
      }
    }
    return { valid: true, error: null };
  };

  // =========================================================
  // 3. FILE PARSERS (XLSX/CSV, DIGITAL PDF, SCANNED PDF OCR)
  // =========================================================
  BRS.parseExcelOrCsv = function (file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = function (e) {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: 'array', cellDates: true });
          const sheetName = wb.SheetNames[0];
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
          if (!rows.length) return reject(new Error('File appears to be empty.'));

          let headerIdx = 0;
          for (let i = 0; i < Math.min(15, rows.length); i++) {
            const nonEmpty = rows[i].filter(c => String(c).trim() !== '').length;
            if (nonEmpty >= 3) { headerIdx = i; break; }
          }
          const headers = rows[headerIdx].map((h, i) => String(h || `Col_${i + 1}`).trim());
          const bodyRows = rows.slice(headerIdx + 1)
            .filter(r => r.some(c => String(c).trim() !== ''))
            .map((r, idx) => ({ cells: r, page: 1, lineNo: idx + 1, confidence: 100 }));

          resolve({
            sourceType: 'excel',
            isScanned: false,
            lowConfidence: false,
            headers,
            rows: bodyRows,
            warnings: []
          });
        } catch (err) {
          reject(new Error('Could not parse Excel/CSV file: ' + err.message));
        }
      };
      reader.onerror = () => reject(new Error('Failed to read file.'));
      reader.readAsArrayBuffer(file);
    });
  };

  // =========================================================
  // PHASE 2: COORDINATE-BASED PDF EXTRACTION & RUNNING BALANCE VALIDATION
  // Supports HDFC, ICICI, SBI, Axis, Kotak & generic Indian bank statements
  // =========================================================
  BRS.BANK_HEADER_SYNONYMS = {
    date: ['txn date', 'transaction date', 'value date', 'tran date', 'post date', 'date'],
    narration: ['narration', 'particulars', 'particular', 'description', 'transaction details', 'remarks', 'details'],
    ref: ['chq/ref no', 'chq./ref.no.', 'cheque no', 'chq no', 'ref no', 'utr', 'instrument id', 'reference', 'ref'],
    withdrawal: ['withdrawal', 'withdrawal amt.', 'debit', 'dr amount', 'dr.', 'paid out', 'debit amount'],
    deposit: ['deposit', 'deposit amt.', 'credit', 'cr amount', 'cr.', 'paid in', 'credit amount'],
    balance: ['closing balance', 'running balance', 'balance', 'bal.']
  };

  BRS.detectBankProfile = function (fullText) {
    const t = String(fullText || '').toUpperCase();
    if (t.includes('HDFC BANK')) return 'HDFC Bank';
    if (t.includes('ICICI BANK')) return 'ICICI Bank';
    if (t.includes('STATE BANK OF INDIA') || /\bSBI\b/.test(t)) return 'SBI';
    if (t.includes('AXIS BANK')) return 'Axis Bank';
    if (t.includes('KOTAK MAHINDRA')) return 'Kotak Mahindra Bank';
    return 'Generic Indian Bank Statement';
  };

  // Detect column X-centers from a header row of PDF.js text items
  BRS.detectColumnBoundsFromHeader = function (lineItems) {
    const bounds = {};
    const matched = [];
    for (const item of lineItems) {
      const txt = item.str.toLowerCase().trim();
      if (!txt) continue;
      for (const [colKey, syns] of Object.entries(BRS.BANK_HEADER_SYNONYMS)) {
        if (bounds[colKey]) continue;
        if (syns.some(s => txt === s || txt.includes(s))) {
          bounds[colKey] = { x: item.x, label: item.str };
          matched.push({ key: colKey, x: item.x, w: item.w || 40 });
          break;
        }
      }
    }
    if (matched.length < 3 || !bounds.date) return null;
    matched.sort((a, b) => a.x - b.x);
    // Compute midpoint boundaries between adjacent columns
    const ranges = matched.map((m, idx) => {
      const prevMid = idx === 0 ? -Infinity : (matched[idx - 1].x + m.x) / 2;
      const nextMid = idx === matched.length - 1 ? Infinity : (m.x + matched[idx + 1].x) / 2;
      return { key: m.key, x: m.x, minX: prevMid, maxX: nextMid };
    });
    return ranges;
  };

  BRS.assignItemToColumn = function (x, ranges) {
    for (const r of ranges) {
      if (x >= r.minX && x < r.maxX) return r.key;
    }
    return 'narration';
  };

  // Simple grayscale + adaptive threshold preprocessing for scanned PDF OCR canvas
  BRS.preprocessOcrCanvas = function (canvas) {
    const ctx = canvas.getContext('2d');
    const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const d = imgData.data;
    for (let i = 0; i < d.length; i += 4) {
      // Luma grayscale
      const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      // High-contrast binarization for cleaner bank statement digits
      const val = gray > 175 ? 255 : 0;
      d[i] = val;
      d[i + 1] = val;
      d[i + 2] = val;
    }
    ctx.putImageData(imgData, 0, 0);
  };

  // Extract printed Opening / Closing balance hints without discarding them silently
  BRS.extractBalanceHint = function (text) {
    const amtMatch = text.match(/[\(\-]?\d{1,3}(?:,\d{2,3})*(?:\.\d{1,2})?\)?(?:\s?(?:DR|CR))?/i);
    if (!amtMatch) return null;
    return BRS.parseAmount(amtMatch[0]).value;
  };

  // Strict Running Balance Continuity Validator (does NOT auto-correct balances)
  BRS.validateRunningBalances = function (rows, openingBalanceHint) {
    const issues = [];
    let prevBalPaise = (openingBalanceHint !== null && openingBalanceHint !== undefined)
      ? BRS.toPaise(openingBalanceHint)
      : null;

    rows.forEach((rowObj, idx) => {
      const cells = rowObj.cells || [];
      const wd = BRS.parseAmount(cells[2]).value;
      const dp = BRS.parseAmount(cells[3]).value;
      const balRaw = cells[4];
      const hasBal = String(balRaw || '').trim() !== '';
      const currBalPaise = hasBal ? BRS.toPaise(BRS.parseAmount(balRaw).value) : null;

      rowObj.balanceMismatch = false;
      rowObj.balanceDiff = 0;
      rowObj.expectedBalance = null;

      if (prevBalPaise !== null && currBalPaise !== null) {
        const expectedPaise = prevBalPaise + BRS.toPaise(dp) - BRS.toPaise(wd);
        const diffPaise = currBalPaise - expectedPaise;
        if (Math.abs(diffPaise) > 1) { // > ₹0.01 tolerance
          rowObj.balanceMismatch = true;
          rowObj.balanceDiff = BRS.round2(diffPaise / 100);
          rowObj.expectedBalance = BRS.round2(expectedPaise / 100);
          rowObj.uncertain = true;
          issues.push({
            rowIndex: idx,
            page: rowObj.page || 1,
            date: cells[0] || '',
            expected: rowObj.expectedBalance,
            actual: BRS.round2(currBalPaise / 100),
            diff: rowObj.balanceDiff
          });
        }
      }
      if (currBalPaise !== null) {
        prevBalPaise = currBalPaise;
      }
    });
    return issues;
  };

  BRS.parsePdf = async function (file, onProgress) {
    if (!window.pdfjsLib) {
      throw new Error('PDF.js library failed to load. Check internet connection.');
    }
    const buf = await file.arrayBuffer();
    const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const totalPages = pdf.numPages;

    let totalChars = 0;
    let allPageLines = [];
    let fullSampleText = '';

    for (let p = 1; p <= totalPages; p++) {
      if (onProgress) onProgress(`Scanning PDF page ${p} of ${totalPages}...`);
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      const pageStr = tc.items.map(it => it.str).join(' ');
      totalChars += pageStr.trim().length;
      if (p === 1) fullSampleText = pageStr;

      // Group items by Y coordinate (4px bucket) keeping X & width
      const lineMap = {};
      for (const item of tc.items) {
        const str = (item.str || '').trim();
        if (!str) continue;
        const y = Math.round(item.transform[5] / 4) * 4;
        if (!lineMap[y]) lineMap[y] = [];
        lineMap[y].push({ x: item.transform[4], w: item.width || 0, str });
      }
      const ys = Object.keys(lineMap).map(Number).sort((a, b) => b - a);
      for (const y of ys) {
        const items = lineMap[y].sort((a, b) => a.x - b.x);
        allPageLines.push({ page: p, y, items, text: items.map(i => i.str).join(' ') });
      }
    }

    const bankProfile = BRS.detectBankProfile(fullSampleText);
    let openingBalance = null;
    let closingBalance = null;

    // Extract Opening & Closing Balance hints
    for (const ln of allPageLines) {
      if (openingBalance === null && /opening balance/i.test(ln.text)) {
        openingBalance = BRS.extractBalanceHint(ln.text);
      }
      if (/closing balance/i.test(ln.text)) {
        closingBalance = BRS.extractBalanceHint(ln.text);
      }
    }

    // Scanned PDF detection -> OCR with image preprocessing
    if (totalChars < 40 && window.Tesseract) {
      const warnings = [`Scanned/image PDF detected (${bankProfile}). Extracted via client-side OCR with binarization preprocessing — verify EVERY row before reconciling.`];
      let ocrLines = [];
      let sumConf = 0;
      let confCount = 0;

      for (let p = 1; p <= totalPages; p++) {
        if (onProgress) onProgress(`Running OCR on scanned PDF page ${p} of ${totalPages}...`);
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale: 2.2 });
        const canvas = document.createElement('canvas');
        canvas.width = vp.width;
        canvas.height = vp.height;
        const ctx = canvas.getContext('2d');
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        BRS.preprocessOcrCanvas(canvas);

        const res = await window.Tesseract.recognize(canvas, 'eng');
        const pageConf = res.data.confidence || 0;
        sumConf += pageConf;
        confCount++;

        const lines = (res.data.text || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
        lines.forEach(line => {
          ocrLines.push({ page: p, text: line, confidence: Math.round(pageConf) });
        });
      }

      const avgConf = confCount ? Math.round(sumConf / confCount) : 0;
      const rows = BRS.extractTransactionsFromLines(ocrLines);
      if (avgConf < 80) {
        rows.forEach(r => { r.uncertain = true; });
        warnings.push(`Low OCR confidence (${avgConf}%). All rows flagged as uncertain — manual verification required.`);
      }
      const balanceIssues = BRS.validateRunningBalances(rows, openingBalance);
      if (balanceIssues.length) {
        warnings.push(`${balanceIssues.length} running-balance discrepancy(ies) detected. Review highlighted rows before reconciling.`);
      }

      return {
        sourceType: 'pdf-ocr',
        bankProfile,
        isScanned: true,
        lowConfidence: avgConf < 80,
        openingBalance,
        closingBalance,
        balanceIssues,
        headers: ['Date', 'Narration', 'Withdrawal / Credit', 'Deposit / Debit', 'Balance', 'Ref / UTR'],
        rows,
        warnings
      };
    }

    // Digital PDF: Try X-coordinate column detection first
    let activeRanges = null;
    for (const ln of allPageLines) {
      const detected = BRS.detectColumnBoundsFromHeader(ln.items);
      if (detected) { activeRanges = detected; break; }
    }

    const dateStartRegex = /^(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|\d{1,2}[\s\-][A-Za-z]{3}[\s\-]\d{2,4}|\d{4}-\d{2}-\d{2})\b/;
    const skipRegex = /(page \d+ of|statement of account|brought forward|carried forward|opening balance b\/f|closing balance c\/f)/i;

    let rows = [];
    if (activeRanges) {
      let current = null;
      for (const ln of allPageLines) {
        const text = ln.text.trim();
        if (!text) continue;
        // Skip repeated table headers on subsequent pages
        if (BRS.detectColumnBoundsFromHeader(ln.items)) continue;
        if (skipRegex.test(text)) continue;

        const dm = text.match(dateStartRegex);
        if (dm) {
          if (current) rows.push(current);
          const buckets = { date: '', narration: '', ref: '', withdrawal: '', deposit: '', balance: '' };
          for (const it of ln.items) {
            const colKey = BRS.assignItemToColumn(it.x, activeRanges);
            buckets[colKey] = (buckets[colKey] + ' ' + it.str).trim();
          }
          current = {
            cells: [
              buckets.date || dm[0],
              buckets.narration,
              buckets.withdrawal,
              buckets.deposit,
              buckets.balance,
              buckets.ref
            ],
            page: ln.page,
            confidence: 98,
            uncertain: (!buckets.withdrawal && !buckets.deposit)
          };
        } else if (current && text.length < 130 && !/^page\s+\d+/i.test(text)) {
          // Continued narration / multi-line transaction across page break
          current.cells[1] = (current.cells[1] + ' ' + text).trim();
        }
      }
      if (current) rows.push(current);
    } else {
      // Fallback to line-based extraction if header coordinates unavailable
      rows = BRS.extractTransactionsFromLines(allPageLines);
    }

    const balanceIssues = BRS.validateRunningBalances(rows, openingBalance);
    const warnings = [`Detected format: ${bankProfile} (${activeRanges ? 'X-coordinate column parser' : 'fallback line parser'}).`];
    if (balanceIssues.length) {
      warnings.push(`⚠️ ${balanceIssues.length} running-balance discrepancy(ies) found (Previous + Deposit - Withdrawal ≠ Current). Do NOT proceed until reviewed.`);
    }

    return {
      sourceType: 'pdf-digital',
      bankProfile,
      isScanned: false,
      lowConfidence: rows.length === 0 || balanceIssues.length > 0,
      openingBalance,
      closingBalance,
      balanceIssues,
      headers: ['Date', 'Narration', 'Withdrawal / Credit', 'Deposit / Debit', 'Balance', 'Ref / UTR'],
      rows,
      warnings
    };
  };

  BRS.extractTransactionsFromLines = function (lines) {
    const dateStartRegex = /^(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|\d{1,2}[\s\-][A-Za-z]{3}[\s\-]\d{2,4}|\d{4}-\d{2}-\d{2})\b/;
    // Supports integer amounts (5000, 1,25,000) AND decimal amounts (5,000.50) with optional Dr/Cr
    const amtRegex = /[\(\-]?\d{1,3}(?:,\d{2,3})*(?:\.\d{1,2})?\)?(?:\s?(?:DR|CR))?|[\(\-]?\d+(?:\.\d{1,2})?\)?(?:\s?(?:DR|CR))?/gi;
    const skipHeaderRegex = /(opening balance|closing balance|page \d+ of|statement of account|brought forward|carried forward|date\s+narration|date\s+particulars)/i;

    const extracted = [];
    let current = null;

    for (const ln of lines) {
      const text = (ln.text || '').trim();
      if (!text) continue;
      if (skipHeaderRegex.test(text)) continue;

      const dm = text.match(dateStartRegex);
      if (dm) {
        if (current) extracted.push(current);
        const rest = text.slice(dm[0].length).trim();

        const refMatch = rest.match(/\b([A-Z]{2,6}\d{4,}|CHQ\d+|REF\d+)\b/i);
        const ref = refMatch ? refMatch[0].toUpperCase() : '';
        // Strip reference token before scanning amounts so digits in ref are never treated as currency
        const restNoRef = ref ? rest.replace(refMatch[0], ' ') : rest;
        const nums = (restNoRef.match(amtRegex) || []).filter(x => /\d/.test(x) && (x.includes('.') || x.includes(',') || x.length >= 3));

        let withdrawal = '', deposit = '', balance = '';
        let uncertain = false;
        if (nums.length >= 3) {
          balance = nums[nums.length - 1];
          deposit = nums[nums.length - 2];
          withdrawal = nums[nums.length - 3];
        } else if (nums.length === 2) {
          balance = nums[1];
          // Flag 2-number lines as uncertain so user confirms Withdrawal vs Deposit in preview table
          withdrawal = nums[0];
          uncertain = true;
        } else if (nums.length === 1) {
          withdrawal = nums[0];
          uncertain = true;
        } else {
          uncertain = true;
        }

        let nar = rest;
        if (nums.length) {
          const firstAmtIdx = nar.indexOf(nums[0]);
          if (firstAmtIdx > 0) nar = nar.slice(0, firstAmtIdx).trim();
        }

        current = {
          cells: [dm[0], nar || rest, withdrawal, deposit, balance, ref],
          page: ln.page || 1,
          confidence: ln.confidence !== undefined ? ln.confidence : 90,
          uncertain
        };
      } else if (current) {
        if (text.length < 120 && !/^page\s+\d+/i.test(text)) {
          current.cells[1] = (current.cells[1] + ' ' + text).trim();
        }
      }
    }
    if (current) extracted.push(current);
    return extracted;
  };

  // =========================================================
  // 4. STANDARDIZE TRANSACTIONS (H4: Separate Dr/Cr Indicator Support)
  // =========================================================
  BRS.normalizeTransactions = function (rawRows, mapping, type) {
    const warnings = [];
    const txns = rawRows.map((rowObj, idx) => {
      const r = rowObj.cells;
      const dtRaw = mapping.date >= 0 ? r[mapping.date] : '';
      const dt = BRS.parseIndianDate(dtRaw);
      const narration = mapping.narration >= 0 ? String(r[mapping.narration] || '').trim() : '';
      const refRaw = mapping.ref >= 0 ? String(r[mapping.ref] || '').trim() : '';
      let ref = refRaw.toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (!ref) {
        const m = narration.match(/\b(UTR[A-Z0-9]+|CHQ[0-9]+|REF[A-Z0-9]+)\b/i);
        if (m) ref = m[0].toUpperCase();
      }

      // Parse separate Dr/Cr column if mapped
      let colInd = null;
      if (mapping.drcr !== undefined && mapping.drcr >= 0) {
        const rawInd = String(r[mapping.drcr] || '').trim().toUpperCase();
        if (/^(DR|D|DEBIT)\.?$/.test(rawInd)) colInd = 'DR';
        else if (/^(CR|C|CREDIT)\.?$/.test(rawInd)) colInd = 'CR';
        else if (rawInd !== '') {
          warnings.push(`Row ${idx + 1} (${type}): Unrecognized Dr/Cr indicator "${rawInd}".`);
        }
      }

      let inflow = 0;  // Debit in Bank Book / Deposit in Bank Statement
      let outflow = 0; // Credit in Bank Book / Withdrawal in Bank Statement
      let balance = null;

      if (type === 'book') {
        const dr = mapping.debit >= 0 ? BRS.parseAmount(r[mapping.debit]).value : 0;
        const cr = mapping.credit >= 0 ? BRS.parseAmount(r[mapping.credit]).value : 0;
        if (dr !== 0 || cr !== 0) {
          if (dr >= 0) inflow += dr; else outflow += Math.abs(dr);
          if (cr >= 0) outflow += cr; else inflow += Math.abs(cr);
        } else if (mapping.amount >= 0) {
          const parsedAmt = BRS.parseAmount(r[mapping.amount]);
          // H4: Validate conflicting inline vs separate indicator
          if (colInd && parsedAmt.indicator && colInd !== parsedAmt.indicator) {
            warnings.push(`Row ${idx + 1} (${type}): Conflicting Dr/Cr indicators (inline ${parsedAmt.indicator} vs column ${colInd}). Using column ${colInd}.`);
          }
          const finalInd = colInd || parsedAmt.indicator;
          if (finalInd === 'DR') {
            inflow = Math.abs(parsedAmt.value);
          } else if (finalInd === 'CR') {
            outflow = Math.abs(parsedAmt.value);
          } else {
            // Fall back to sign if no indicator present
            if (parsedAmt.value < 0) outflow = Math.abs(parsedAmt.value);
            else inflow = Math.abs(parsedAmt.value);
            if (mapping.drcr >= 0 && parsedAmt.value !== 0) {
              warnings.push(`Row ${idx + 1} (${type}): Missing Dr/Cr indicator; defaulted by sign.`);
            }
          }
        }
      } else {
        const wd = mapping.withdrawal >= 0 ? BRS.parseAmount(r[mapping.withdrawal]).value : 0;
        const dp = mapping.deposit >= 0 ? BRS.parseAmount(r[mapping.deposit]).value : 0;
        if (wd !== 0 || dp !== 0) {
          if (wd >= 0) outflow += wd; else inflow += Math.abs(wd);
          if (dp >= 0) inflow += dp; else outflow += Math.abs(dp);
        } else if (mapping.amount >= 0) {
          const parsedAmt = BRS.parseAmount(r[mapping.amount]);
          if (colInd && parsedAmt.indicator && colInd !== parsedAmt.indicator) {
            warnings.push(`Row ${idx + 1} (${type}): Conflicting Dr/Cr indicators (inline ${parsedAmt.indicator} vs column ${colInd}). Using column ${colInd}.`);
          }
          const finalInd = colInd || parsedAmt.indicator;
          // In Bank Statement: Dr = Withdrawal (Outflow), Cr = Deposit (Inflow)
          if (finalInd === 'DR') {
            outflow = Math.abs(parsedAmt.value);
          } else if (finalInd === 'CR') {
            inflow = Math.abs(parsedAmt.value);
          } else {
            if (parsedAmt.value < 0) outflow = Math.abs(parsedAmt.value);
            else inflow = Math.abs(parsedAmt.value);
          }
        }
        if (mapping.balance >= 0) balance = BRS.parseAmount(r[mapping.balance]).value;
      }

      const signed = BRS.round2(inflow - outflow);
      return {
        id: `${type === 'book' ? 'B' : 'S'}-${idx + 1}`,
        idx,
        source: type,
        page: rowObj.page || 1,
        confidence: rowObj.confidence !== undefined ? rowObj.confidence : 100,
        rawDate: String(dtRaw || ''),
        date: dt,
        dateStr: BRS.formatDate(dt),
        narration,
        narNorm: narration.toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim(),
        ref,
        refRaw,
        inflow: BRS.round2(inflow),
        outflow: BRS.round2(outflow),
        signed,
        paise: BRS.toPaise(signed),
        balance,
        category: '',
        isPotentialDuplicate: false,
        duplicateOf: null,
        matchId: null
      };
    }).filter(t => t.inflow !== 0 || t.outflow !== 0 || t.narration !== '');

    // Attach warnings as non-enumerable property so array iteration stays untouched
    Object.defineProperty(txns, 'warnings', { value: warnings, enumerable: false });
    return txns;
  };

  BRS.narrationSimilarity = function (a, b) {
    if (!a || !b) return 0;
    const stop = new Set(['neft', 'rtgs', 'imps', 'upi', 'to', 'from', 'by', 'of', 'the', 'and', 'ref', 'payment', 'transfer']);
    const t1 = new Set(a.split(' ').filter(w => w.length > 2 && !stop.has(w)));
    const t2 = new Set(b.split(' ').filter(w => w.length > 2 && !stop.has(w)));
    if (!t1.size || !t2.size) return 0;
    let common = 0;
    t1.forEach(w => { if (t2.has(w)) common++; });
    return common / Math.max(t1.size, t2.size);
  };

  // Helper: Check if two transactions have conflicting non-empty references (C3)
  BRS.hasConflictingRef = function (a, b) {
    return Boolean(a.ref && b.ref && a.ref !== b.ref);
  };

  // =========================================================
  // 5. DETERMINISTIC RECONCILIATION ENGINE (Phase 1 Fixes)
  // =========================================================
  BRS.reconcile = function (bookTxns, bankTxns, options = {}) {
    const dateTol = Number(options.dateToleranceDays || 3);
    const openingBooks = Number(options.openingBooks || 0);
    const openingBank = Number(options.openingBank || 0);

    const bMatched = new Set();
    const sMatched = new Set();
    const matched = [];
    const candidates = []; // Ambiguous / recurring / 1-to-many / many-to-one requiring confirmation
    const auditTrail = []; // C1: Complete audit trail of user confirmations

    // H3: Improved Duplicate Detection
    // Considers date, amount, AND (same non-empty ref OR high narration similarity >= 0.75).
    // Marks ONLY subsequent occurrences as potential duplicates, preserving the original transaction.
    const detectDupes = (list) => {
      const dupes = [];
      for (let i = 0; i < list.length; i++) {
        const orig = list[i];
        if (orig.isPotentialDuplicate) continue;
        for (let j = i + 1; j < list.length; j++) {
          const curr = list[j];
          if (curr.isPotentialDuplicate) continue;
          if (orig.dateStr === curr.dateStr && orig.paise === curr.paise) {
            const sameRef = Boolean(orig.ref && curr.ref && orig.ref === curr.ref);
            const diffRef = BRS.hasConflictingRef(orig, curr);
            const narSim = BRS.narrationSimilarity(orig.narNorm, curr.narNorm);
            if (!diffRef && (sameRef || narSim >= 0.75)) {
              curr.isPotentialDuplicate = true;
              curr.duplicateOf = orig.id;
              dupes.push({ ...curr, originalId: orig.id, reason: sameRef ? 'Same Date, Amount & Ref' : `Same Date, Amount & Narration (${Math.round(narSim * 100)}%)` });
            }
          }
        }
      }
      return dupes;
    };

    // Reset any prior dup flags before fresh run
    bookTxns.forEach(t => { t.isPotentialDuplicate = false; t.duplicateOf = null; });
    bankTxns.forEach(t => { t.isPotentialDuplicate = false; t.duplicateOf = null; });

    const bookDuplicates = detectDupes(bookTxns);
    const bankDuplicates = detectDupes(bankTxns);
    const dupBookIds = new Set(bookDuplicates.map(d => d.id));
    const dupBankIds = new Set(bankDuplicates.map(d => d.id));

    // PASS 1: Exact Match (same signed amount, same date, matching non-empty ref)
    for (const b of bookTxns) {
      if (bMatched.has(b.id) || dupBookIds.has(b.id)) continue;
      for (const s of bankTxns) {
        if (sMatched.has(s.id) || dupBankIds.has(s.id)) continue;
        if (b.paise === s.paise && b.date && s.date && BRS.daysBetween(b.date, s.date) === 0) {
          if (b.ref && s.ref && b.ref === s.ref) {
            bMatched.add(b.id); sMatched.add(s.id);
            matched.push({ type: 'Exact Match', confidence: 100, books: [b], banks: [s], book: b, bank: s, diffDays: 0, diffAmt: 0, confirmedBy: 'System (Deterministic)' });
            break;
          }
        }
      }
    }

    // PASS 2: Reference-Based Match (matching UTR/cheque/ref, exact amount, any date)
    for (const b of bookTxns) {
      if (bMatched.has(b.id) || dupBookIds.has(b.id) || !b.ref) continue;
      for (const s of bankTxns) {
        if (sMatched.has(s.id) || dupBankIds.has(s.id) || !s.ref) continue;
        if (b.ref === s.ref && b.paise === s.paise) {
          const dd = BRS.daysBetween(b.date, s.date);
          bMatched.add(b.id); sMatched.add(s.id);
          matched.push({ type: dd === 0 ? 'Exact Match' : 'Reference Match (Date Diff)', confidence: 98, books: [b], banks: [s], book: b, bank: s, diffDays: dd === Infinity ? '' : dd, diffAmt: 0, confirmedBy: 'System (Deterministic)' });
          break;
        }
      }
    }

    // PASS 3: Amount + Date Tolerance Match (C3: NEVER match conflicting non-empty refs; send ambiguous recurring to confirmation)
    for (const b of bookTxns) {
      if (bMatched.has(b.id) || dupBookIds.has(b.id)) continue;
      const eligible = bankTxns.filter(s =>
        !sMatched.has(s.id) &&
        !dupBankIds.has(s.id) &&
        !BRS.hasConflictingRef(b, s) &&
        b.paise === s.paise &&
        b.date && s.date &&
        BRS.daysBetween(b.date, s.date) <= dateTol
      );
      if (eligible.length === 1) {
        const s = eligible[0];
        // Also check if another unmatched book entry shares the exact same amount in the same window (ambiguous recurring)
        const competingBooks = bookTxns.filter(ob =>
          ob.id !== b.id &&
          !bMatched.has(ob.id) &&
          !dupBookIds.has(ob.id) &&
          !BRS.hasConflictingRef(ob, s) &&
          ob.paise === s.paise &&
          ob.date && s.date &&
          BRS.daysBetween(ob.date, s.date) <= dateTol
        );
        if (competingBooks.length === 0) {
          const dd = BRS.daysBetween(b.date, s.date);
          bMatched.add(b.id); sMatched.add(s.id);
          matched.push({ type: `Amount Match (≤${dateTol}d)`, confidence: dd === 0 ? 92 : 85, books: [b], banks: [s], book: b, bank: s, diffDays: dd, diffAmt: 0, confirmedBy: 'System (Deterministic)' });
        } else {
          // Ambiguous recurring payment -> require user confirmation
          candidates.push({
            id: `CAND-REC-${b.id}-${s.id}`,
            type: 'Ambiguous Recurring Match',
            books: [b],
            banks: [s],
            diffAmt: 0,
            accepted: false,
            confirmedAt: null
          });
        }
      } else if (eligible.length > 1) {
        eligible.forEach(s => {
          candidates.push({
            id: `CAND-REC-${b.id}-${s.id}`,
            type: 'Ambiguous Recurring Match',
            books: [b],
            banks: [s],
            diffAmt: 0,
            accepted: false,
            confirmedAt: null
          });
        });
      }
    }

    // PASS 4: Narration Similarity + Same Amount (C3: ENFORCE 15-day max window & NO conflicting refs)
    for (const b of bookTxns) {
      if (bMatched.has(b.id) || dupBookIds.has(b.id)) continue;
      let bestS = null, bestScore = 0;
      for (const s of bankTxns) {
        if (sMatched.has(s.id) || dupBankIds.has(s.id)) continue;
        if (BRS.hasConflictingRef(b, s)) continue;
        if (b.paise === s.paise && b.date && s.date && BRS.daysBetween(b.date, s.date) <= 15) {
          const sim = BRS.narrationSimilarity(b.narNorm, s.narNorm);
          if (sim >= 0.4 && sim > bestScore) { bestScore = sim; bestS = s; }
        }
      }
      if (bestS) {
        const dd = BRS.daysBetween(b.date, bestS.date);
        bMatched.add(b.id); sMatched.add(bestS.id);
        matched.push({ type: 'Narration Match (≤15d)', confidence: Math.round(70 + bestScore * 20), books: [b], banks: [bestS], book: b, bank: bestS, diffDays: dd, diffAmt: 0, confirmedBy: 'System (Deterministic)' });
      }
    }

    // PASS 5: Ambiguous Candidates (Same Ref Amount Mismatch + Many-to-One + One-to-Many) -> NEVER AUTO-CONFIRMED
    const remBook = bookTxns.filter(b => !bMatched.has(b.id));
    const remBank = bankTxns.filter(s => !sMatched.has(s.id));

    for (const b of remBook) {
      if (!b.ref) continue;
      for (const s of remBank) {
        if (!s.ref) continue;
        if (b.ref === s.ref && b.paise !== s.paise) {
          candidates.push({
            id: `CAND-AMT-${b.id}-${s.id}`,
            type: 'Amount Mismatch (Same Ref)',
            books: [b],
            banks: [s],
            diffAmt: BRS.round2(b.signed - s.signed),
            accepted: false,
            confirmedAt: null
          });
        }
      }
    }

    // 5b: Many-to-One (2 Book entries = 1 Bank entry)
    for (const s of remBank) {
      const sameSignBooks = remBook.filter(b => !dupBookIds.has(b.id) && Math.sign(b.paise) === Math.sign(s.paise) && b.date && s.date && BRS.daysBetween(b.date, s.date) <= Math.max(dateTol, 5));
      for (let i = 0; i < sameSignBooks.length; i++) {
        for (let j = i + 1; j < sameSignBooks.length; j++) {
          if (sameSignBooks[i].paise + sameSignBooks[j].paise === s.paise) {
            candidates.push({
              id: `CAND-M2O-${sameSignBooks[i].id}-${sameSignBooks[j].id}-${s.id}`,
              type: 'Many-to-One (2 Books = 1 Bank)',
              books: [sameSignBooks[i], sameSignBooks[j]],
              banks: [s],
              diffAmt: 0,
              accepted: false,
              confirmedAt: null
            });
          }
        }
      }
    }

    // Auto-classify unmatched items (C2: Strict category separation)
    const classifyBook = (b) => {
      if (dupBookIds.has(b.id)) return 'Duplicate entries';
      const hasRefMatch = remBank.some(s => s.ref && b.ref && s.ref === b.ref);
      if (hasRefMatch) return 'Amount mismatch';
      const n = b.narNorm;
      if (b.outflow > 0 && (n.includes('chq') || n.includes('cheque') || b.ref.startsWith('CHQ'))) {
        return 'Cheques issued but not presented';
      }
      if (b.inflow > 0 && (n.includes('chq') || n.includes('cheque') || b.ref.startsWith('CHQ'))) {
        return 'Cheques deposited but not cleared';
      }
      return 'Timing differences';
    };

    const classifyBank = (s) => {
      if (dupBankIds.has(s.id)) return 'Duplicate entries';
      const hasRefMatch = remBook.some(b => b.ref && s.ref && b.ref === s.ref);
      if (hasRefMatch) return 'Amount mismatch';
      const n = s.narNorm;
      if (s.outflow > 0 && /charge|fee|sms|gst|penalty|commission|folio/.test(n)) {
        return 'Bank charges not recorded in books';
      }
      if (s.inflow > 0 && /interest|int\.|int pd/.test(n)) {
        return 'Interest credited by bank';
      }
      if (s.outflow > 0) return 'Direct bank debits';
      if (s.inflow > 0) return 'Direct bank credits';
      return 'Unknown exceptions';
    };

    const unmatchedBook = remBook.map(b => ({ ...b, category: classifyBook(b) }));
    const unmatchedBank = remBank.map(s => ({ ...s, category: classifyBank(s) }));

    const result = {
      bookTxns,
      bankTxns,
      matched,
      unmatchedBook,
      unmatchedBank,
      candidates,
      duplicates: { book: bookDuplicates, bank: bankDuplicates },
      auditTrail,
      options: { dateTol, openingBooks, openingBank },
      summary: {}
    };

    BRS.recomputeSummary(result);
    return result;
  };

  // Helper to recompute KPIs & closing balances deterministically (used after C1 user confirmation)
  BRS.recomputeSummary = function (result) {
    const { bookTxns, bankTxns, matched, unmatchedBook, unmatchedBank, duplicates, options } = result;
    const sumBookSigned = bookTxns.reduce((acc, t) => acc + t.paise, 0) / 100;
    const sumBankSigned = bankTxns.reduce((acc, t) => acc + t.paise, 0) / 100;
    const closingBooks = BRS.round2(options.openingBooks + sumBookSigned);
    const closingBank = BRS.round2(options.openingBank + sumBankSigned);

    const unmatchedDebitAmt = BRS.round2(
      unmatchedBook.reduce((a, b) => a + b.inflow, 0) + unmatchedBank.reduce((a, s) => a + s.outflow, 0)
    );
    const unmatchedCreditAmt = BRS.round2(
      unmatchedBook.reduce((a, b) => a + b.outflow, 0) + unmatchedBank.reduce((a, s) => a + s.inflow, 0)
    );

    const matchedBookCount = bookTxns.length - unmatchedBook.length;
    const reconPct = bookTxns.length ? BRS.round2((matchedBookCount / bookTxns.length) * 100) : 0;

    result.summary = {
      totalBook: bookTxns.length,
      totalBank: bankTxns.length,
      matchedCount: matched.length,
      matchedBookCount,
      unmatchedBookCount: unmatchedBook.length,
      unmatchedBankCount: unmatchedBank.length,
      duplicateCount: duplicates.book.length + duplicates.bank.length,
      unmatchedDebitAmt,
      unmatchedCreditAmt,
      reconPct,
      openingBooks: options.openingBooks,
      openingBank: options.openingBank,
      closingBooks,
      closingBank,
      variance: BRS.round2(closingBank - closingBooks)
    };
  };

  // C1: Confirm or Revert an Ambiguous / Many-to-One Candidate
  BRS.confirmCandidate = function (result, candidateId, userLabel = 'User') {
    const cand = result.candidates.find(c => c.id === candidateId);
    if (!cand) return { ok: false, error: 'Candidate not found.' };
    if (cand.accepted) return { ok: false, error: 'Candidate already confirmed.' };

    // Prevent double matching
    const bookIds = cand.books.map(b => b.id);
    const bankIds = cand.banks.map(s => s.id);
    const allBooksStillUnmatched = bookIds.every(id => result.unmatchedBook.some(b => b.id === id));
    const allBanksStillUnmatched = bankIds.every(id => result.unmatchedBank.some(s => s.id === id));

    if (!allBooksStillUnmatched || !allBanksStillUnmatched) {
      return { ok: false, error: 'One or more transactions in this candidate are already matched.' };
    }

    cand.accepted = true;
    cand.confirmedAt = new Date().toISOString();

    // Remove from unmatched sets
    result.unmatchedBook = result.unmatchedBook.filter(b => !bookIds.includes(b.id));
    result.unmatchedBank = result.unmatchedBank.filter(s => !bankIds.includes(s.id));

    // Move into matched set
    result.matched.push({
      type: `${cand.type} (User Confirmed)`,
      confidence: 100,
      books: cand.books,
      banks: cand.banks,
      book: {
        id: bookIds.join(', '),
        dateStr: cand.books.map(b => b.dateStr).join(', '),
        narration: cand.books.map(b => b.narration).join(' | '),
        refRaw: cand.books.map(b => b.refRaw).filter(Boolean).join(', '),
        signed: BRS.round2(cand.books.reduce((a, b) => a + b.signed, 0))
      },
      bank: {
        id: bankIds.join(', '),
        dateStr: cand.banks.map(s => s.dateStr).join(', '),
        narration: cand.banks.map(s => s.narration).join(' | '),
        refRaw: cand.banks.map(s => s.refRaw).filter(Boolean).join(', '),
        signed: BRS.round2(cand.banks.reduce((a, s) => a + s.signed, 0))
      },
      diffDays: '',
      diffAmt: cand.diffAmt,
      confirmedBy: userLabel,
      confirmedAt: cand.confirmedAt
    });

    // Audit Trail entry
    result.auditTrail.push({
      timestamp: cand.confirmedAt,
      action: 'CONFIRMED_MATCH',
      candidateId: cand.id,
      type: cand.type,
      bookIds,
      bankIds,
      diffAmt: cand.diffAmt,
      confirmedBy: userLabel
    });

    BRS.recomputeSummary(result);
    return { ok: true };
  };

  // =========================================================
  // 6. EXPORT 7-SHEET EXCEL BRS WORKBOOK (C2: Strict Category BRS)
  // =========================================================
  BRS.computeFinalBRS = function (result) {
    const s = result.summary;
    const sumBookCat = (cat, field) => BRS.round2(result.unmatchedBook.filter(b => b.category === cat).reduce((a, b) => a + b[field], 0));
    const sumBankCat = (cat, field) => BRS.round2(result.unmatchedBank.filter(t => t.category === cat).reduce((a, t) => a + t[field], 0));

    const chqIssuedNotPresented = sumBookCat('Cheques issued but not presented', 'outflow');
    const otherBookOutflows = BRS.round2(result.unmatchedBook.filter(b => b.category !== 'Cheques issued but not presented' && b.category !== 'Duplicate entries' && b.category !== 'Amount mismatch').reduce((a, b) => a + b.outflow, 0));
    const bookDuplicatesNet = BRS.round2(result.unmatchedBook.filter(b => b.category === 'Duplicate entries').reduce((a, b) => a + (b.outflow - b.inflow), 0));
    const bookAmtMismatchNet = BRS.round2(result.unmatchedBook.filter(b => b.category === 'Amount mismatch').reduce((a, b) => a + (b.outflow - b.inflow), 0));

    const chqDepositedNotCleared = sumBookCat('Cheques deposited but not cleared', 'inflow');
    const otherBookInflows = BRS.round2(result.unmatchedBook.filter(b => b.category !== 'Cheques deposited but not cleared' && b.category !== 'Duplicate entries' && b.category !== 'Amount mismatch').reduce((a, b) => a + b.inflow, 0));

    const interestCredited = sumBankCat('Interest credited by bank', 'inflow');
    const directCredits = sumBankCat('Direct bank credits', 'inflow');
    const bankCharges = sumBankCat('Bank charges not recorded in books', 'outflow');
    const directDebits = sumBankCat('Direct bank debits', 'outflow');
    const otherBankNet = BRS.round2(result.unmatchedBank.filter(t =>
      !['Interest credited by bank', 'Direct bank credits', 'Bank charges not recorded in books', 'Direct bank debits'].includes(t.category)
    ).reduce((a, t) => a + (t.inflow - t.outflow), 0));

    const calculatedBankBal = BRS.round2(
      s.closingBooks +
      chqIssuedNotPresented +
      otherBookOutflows +
      bookDuplicatesNet +
      bookAmtMismatchNet -
      chqDepositedNotCleared -
      otherBookInflows +
      interestCredited +
      directCredits -
      bankCharges -
      directDebits +
      otherBankNet
    );

    const unexplainedDiff = BRS.round2(s.closingBank - calculatedBankBal);

    return {
      chqIssuedNotPresented,
      otherBookOutflows,
      bookDuplicatesNet,
      bookAmtMismatchNet,
      chqDepositedNotCleared,
      otherBookInflows,
      interestCredited,
      directCredits,
      bankCharges,
      directDebits,
      otherBankNet,
      calculatedBankBal,
      actualBankBal: s.closingBank,
      unexplainedDiff
    };
  };

  BRS.exportExcelReport = function (result) {
    if (!window.XLSX) return alert('SheetJS library not loaded.');
    const wb = XLSX.utils.book_new();
    const s = result.summary;

    const sumRows = [
      ['EXCEL READY BY CA READY - BANK RECONCILIATION SUMMARY'],
      ['Generated On', new Date().toLocaleString('en-IN')],
      [],
      ['Metric', 'Value'],
      ['Total Bank Book Transactions', s.totalBook],
      ['Total Bank Statement Transactions', s.totalBank],
      ['Matched Groups', s.matchedCount],
      ['Matched Book Transactions', s.matchedBookCount],
      ['Unmatched Bank Book Transactions', s.unmatchedBookCount],
      ['Unmatched Bank Statement Transactions', s.unmatchedBankCount],
      ['Potential Duplicate Rows', s.duplicateCount],
      ['Unmatched Debit Entries (₹)', s.unmatchedDebitAmt],
      ['Unmatched Credit Entries (₹)', s.unmatchedCreditAmt],
      ['Reconciliation Percentage (%)', s.reconPct],
      ['Closing Balance per Bank Book (₹)', s.closingBooks],
      ['Closing Balance per Bank Statement (₹)', s.closingBank],
      ['Net Difference (Bank - Books) (₹)', s.variance]
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sumRows), 'Reconciliation Summary');

    const mRows = result.matched.map(m => ({
      'Match Type': m.type,
      'Confidence %': m.confidence,
      'Confirmed By': m.confirmedBy || 'System',
      'Book Date': m.book.dateStr,
      'Book Narration': m.book.narration,
      'Book Ref': m.book.refRaw,
      'Book Amount (Signed ₹)': m.book.signed,
      'Bank Date': m.bank.dateStr,
      'Bank Narration': m.bank.narration,
      'Bank Ref': m.bank.refRaw,
      'Bank Amount (Signed ₹)': m.bank.signed,
      'Date Diff (Days)': m.diffDays
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(mRows.length ? mRows : [{ Note: 'No matched transactions' }]), 'Matched Transactions');

    const ubRows = result.unmatchedBook.map(b => ({
      'ID': b.id, 'Date': b.dateStr, 'Narration': b.narration, 'Ref / Cheque': b.refRaw,
      'Debit / Inflow (₹)': b.inflow, 'Credit / Outflow (₹)': b.outflow, 'Net Signed (₹)': b.signed, 'Category': b.category
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ubRows.length ? ubRows : [{ Note: 'Nil' }]), 'Unmatched Bank Book');

    const usRows = result.unmatchedBank.map(t => ({
      'ID': t.id, 'Date': t.dateStr, 'Narration': t.narration, 'UTR / Ref': t.refRaw,
      'Withdrawal (₹)': t.outflow, 'Deposit (₹)': t.inflow, 'Net Signed (₹)': t.signed, 'Category': t.category
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(usRows.length ? usRows : [{ Note: 'Nil' }]), 'Unmatched Bank Statement');

    const dRows = [
      ...result.duplicates.book.map(d => ({ Source: 'Bank Book', ID: d.id, Original_ID: d.originalId, Date: d.dateStr, Narration: d.narration, Amount: d.signed, Ref: d.refRaw, Reason: d.reason })),
      ...result.duplicates.bank.map(d => ({ Source: 'Bank Statement', ID: d.id, Original_ID: d.originalId, Date: d.dateStr, Narration: d.narration, Amount: d.signed, Ref: d.refRaw, Reason: d.reason }))
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(dRows.length ? dRows : [{ Note: 'No duplicates detected' }]), 'Potential Duplicates');

    const eRows = [
      ...result.candidates.map(c => ({
        'Exception Type': c.type,
        'Status': c.accepted ? `Confirmed by User (${c.confirmedAt})` : 'Pending Review',
        'Book Entry IDs': c.books.map(x => x.id).join(', '),
        'Bank Entry IDs': c.banks.map(x => x.id).join(', '),
        'Difference (₹)': c.diffAmt
      })),
      ...result.auditTrail.map(a => ({
        'Exception Type': `AUDIT: ${a.action}`,
        'Status': `Confirmed by ${a.confirmedBy} at ${a.timestamp}`,
        'Book Entry IDs': a.bookIds.join(', '),
        'Bank Entry IDs': a.bankIds.join(', '),
        'Difference (₹)': a.diffAmt
      }))
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(eRows.length ? eRows : [{ Note: 'No exceptions' }]), 'Exception Report');

    const brs = BRS.computeFinalBRS(result);
    const brsRows = [
      ['FINAL BANK RECONCILIATION STATEMENT (BRS)'],
      ['Particulars', 'Amount (₹)'],
      ['Balance as per Bank Book (Closing)', s.closingBooks],
      ['Add: Cheques issued but not presented', brs.chqIssuedNotPresented],
      ['Add: Other Book Outflows / Timing Differences', brs.otherBookOutflows],
      ['Add/Less: Potential Duplicate Entries in Books (Net)', brs.bookDuplicatesNet],
      ['Add/Less: Amount Mismatches in Books (Net)', brs.bookAmtMismatchNet],
      ['Less: Cheques deposited but not cleared', -brs.chqDepositedNotCleared],
      ['Less: Other Book Inflows / Timing Differences', -brs.otherBookInflows],
      ['Add: Interest credited by bank (not in Books)', brs.interestCredited],
      ['Add: Direct bank credits (not in Books)', brs.directCredits],
      ['Less: Bank charges not recorded in books', -brs.bankCharges],
      ['Less: Direct bank debits (not in Books)', -brs.directDebits],
      ['Add/Less: Other Bank Exceptions (Duplicates/Mismatches/Unknown)', brs.otherBankNet],
      ['Calculated Balance as per Bank Statement', brs.calculatedBankBal],
      ['Actual Balance as per Bank Statement', brs.actualBankBal],
      ['Unexplained Difference (Should be 0.00)', brs.unexplainedDiff]
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(brsRows), 'Final BRS');

    XLSX.writeFile(wb, `ExcelReady_BRS_Report_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  window.BRSEngine = BRS;
})(window);
