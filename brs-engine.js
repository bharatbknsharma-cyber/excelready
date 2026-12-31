// brs-engine.js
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
    // Excel serial date number
    if (typeof val === 'number' && val > 20000 && val < 80000) {
      const utcDays = Math.floor(val - 25569);
      return new Date(utcDays * 86400 * 1000);
    }
    const s = String(val).trim();
    if (!s) return null;

    // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY (2 or 4 digit year)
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

    // YYYY-MM-DD or YYYY/MM/DD
    m = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
    if (m) {
      let y = parseInt(m[1], 10);
      let mo = parseInt(m[2], 10) - 1;
      let d = parseInt(m[3], 10);
      return new Date(Date.UTC(y, mo, d));
    }

    // DD-MMM-YYYY or DD MMM YYYY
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

  // Parses Indian numbers (1,23,456.78), Dr/Cr suffix, parentheses negative (100.00)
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
    // Remove currency symbols, spaces, commas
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
  // 2. COLUMN AUTO-DETECTION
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
        ref: find(['utr', 'ref', 'cheque', 'chq', 'instrument', 'voucher no'])
      };
    } else {
      return {
        date: find(['txn date', 'transaction date', 'value date', 'date']),
        narration: find(['narration', 'description', 'particular', 'remarks', 'details']),
        withdrawal: find(['withdrawal', 'debit', 'dr', 'paid']),
        deposit: find(['deposit', 'credit', 'cr', 'received']),
        balance: find(['balance', 'closing']),
        ref: find(['utr', 'ref', 'cheque', 'chq', 'instrument', 'txn id'])
      };
    }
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

          // Detect first row with >= 3 non-empty headers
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

  BRS.parsePdf = async function (file, onProgress) {
    if (!window.pdfjsLib) {
      throw new Error('PDF.js library failed to load. Check internet connection.');
    }
    const buf = await file.arrayBuffer();
    const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const totalPages = pdf.numPages;

    let allTextLines = [];
    let totalChars = 0;

    for (let p = 1; p <= totalPages; p++) {
      if (onProgress) onProgress(`Scanning PDF page ${p} of ${totalPages}...`);
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      const pageChars = tc.items.map(it => it.str).join('').trim().length;
      totalChars += pageChars;

      // Group items by Y coordinate (within 4px tolerance) to reconstruct table rows
      const lineMap = {};
      for (const item of tc.items) {
        const y = Math.round(item.transform[5] / 4) * 4;
        if (!lineMap[y]) lineMap[y] = [];
        lineMap[y].push({ x: item.transform[4], str: item.str.trim() });
      }
      const ys = Object.keys(lineMap).map(Number).sort((a, b) => b - a);
      for (const y of ys) {
        const cols = lineMap[y].sort((a, b) => a.x - b.x).map(c => c.str).filter(Boolean);
        if (cols.length) {
          allTextLines.push({ page: p, cols, text: cols.join(' ') });
        }
      }
    }

    // If PDF has very little selectable text -> Scanned PDF -> OCR fallback
    if (totalChars < 40 && window.Tesseract) {
      const warnings = ['Scanned/image PDF detected. Extracted via client-side OCR — please verify EVERY date and amount before reconciling.'];
      let ocrLines = [];
      let sumConf = 0;
      let confCount = 0;

      for (let p = 1; p <= totalPages; p++) {
        if (onProgress) onProgress(`Running OCR on scanned PDF page ${p} of ${totalPages} (may take a few seconds)...`);
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale: 2.0 });
        const canvas = document.createElement('canvas');
        canvas.width = vp.width;
        canvas.height = vp.height;
        const ctx = canvas.getContext('2d');
        await page.render({ canvasContext: ctx, viewport: vp }).promise;

        const res = await window.Tesseract.recognize(canvas, 'eng');
        const pageConf = res.data.confidence || 0;
        sumConf += pageConf;
        confCount++;

        const lines = (res.data.text || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
        lines.forEach(line => {
          ocrLines.push({ page: p, text: line, cols: line.split(/\s{2,}/), confidence: Math.round(pageConf) });
        });
      }

      const avgConf = confCount ? Math.round(sumConf / confCount) : 0;
      const rows = BRS.extractTransactionsFromLines(ocrLines);
      if (avgConf < 75) warnings.push(`Low OCR confidence (${avgConf}%). Manual review and editing required.`);

      return {
        sourceType: 'pdf-ocr',
        isScanned: true,
        lowConfidence: avgConf < 75,
        headers: ['Date', 'Narration', 'Withdrawal / Credit', 'Deposit / Debit', 'Balance', 'Ref / UTR'],
        rows,
        warnings
      };
    }

    // Digital PDF extraction with wrapped narration merging & repeated header skipping
    const rows = BRS.extractTransactionsFromLines(allTextLines);
    const warnings = ['Digital PDF extracted. Always verify opening/closing balances and review any flagged rows before running reconciliation.'];
    if (!rows.length) {
      warnings.push('No standard transaction rows detected automatically. Try converting the PDF to Excel/CSV for best accuracy.');
    }

    return {
      sourceType: 'pdf-digital',
      isScanned: false,
      lowConfidence: rows.length === 0,
      headers: ['Date', 'Narration', 'Withdrawal / Credit', 'Deposit / Debit', 'Balance', 'Ref / UTR'],
      rows,
      warnings
    };
  };

  BRS.extractTransactionsFromLines = function (lines) {
    const dateStartRegex = /^(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|\d{1,2}[\s\-][A-Za-z]{3}[\s\-]\d{2,4}|\d{4}-\d{2}-\d{2})\b/;
    // STRICT currency amount regex: requires a decimal part (.XX) so it NEVER grabs UTR/CHQ reference digits
    const amtRegex = /[\(\-]?\d{1,3}(?:,\d{2,3})*\.\d{2}\)?(?:\s?(?:DR|CR))?|[\(\-]?\d+\.\d{2}\)?(?:\s?(?:DR|CR))?/gi;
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

        // Extract standalone UTR/CHQ/REF token cleanly first
        const refMatch = rest.match(/\b(UTR\d+|CHQ\d+|REF\d+|POSSET\d+|RFD\d+|CHG\d+|INT\d+)\b/i);
        const ref = refMatch ? refMatch[0].toUpperCase() : '';

        // Match only true decimal currency amounts (e.g., 29,315.07, 0.00, -267,003.36)
        const nums = rest.match(amtRegex) || [];

        let withdrawal = '', deposit = '', balance = '';
        if (nums.length >= 3) {
          balance = nums[nums.length - 1];
          deposit = nums[nums.length - 2];
          withdrawal = nums[nums.length - 3];
        } else if (nums.length === 2) {
          balance = nums[1];
          withdrawal = nums[0];
        } else if (nums.length === 1) {
          withdrawal = nums[0];
        }

        // Strip trailing amounts & ref from narration
        let nar = rest;
        if (nums.length) {
          const firstAmtIdx = nar.indexOf(nums[0]);
          if (firstAmtIdx > 0) nar = nar.slice(0, firstAmtIdx).trim();
        }

        current = {
          cells: [dm[0], nar || rest, withdrawal, deposit, balance, ref],
          page: ln.page || 1,
          confidence: ln.confidence !== undefined ? ln.confidence : 95,
          uncertain: nums.length < 1
        };
      } else if (current) {
        // Wrapped narration continuation line
        if (text.length < 120 && !/^page\s+\d+/i.test(text)) {
          current.cells[1] = (current.cells[1] + ' ' + text).trim();
        }
      }
    }
    if (current) extracted.push(current);
    return extracted;
  };

  // =========================================================
  // 4. STANDARDIZE TRANSACTIONS
  // =========================================================
  BRS.normalizeTransactions = function (rawRows, mapping, type) {
    return rawRows.map((rowObj, idx) => {
      const r = rowObj.cells;
      const dtRaw = mapping.date >= 0 ? r[mapping.date] : '';
      const dt = BRS.parseIndianDate(dtRaw);
      const narration = mapping.narration >= 0 ? String(r[mapping.narration] || '').trim() : '';
      const refRaw = mapping.ref >= 0 ? String(r[mapping.ref] || '').trim() : '';
      // Also auto-extract UTR/CHQ from narration if ref column blank
      let ref = refRaw.toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (!ref) {
        const m = narration.match(/\b(UTR[A-Z0-9]+|CHQ[0-9]+|REF[A-Z0-9]+)\b/i);
        if (m) ref = m[0].toUpperCase();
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
          if (parsedAmt.indicator === 'CR' || parsedAmt.value < 0) {
            outflow = Math.abs(parsedAmt.value);
          } else {
            inflow = Math.abs(parsedAmt.value);
          }
        }
      } else {
        const wd = mapping.withdrawal >= 0 ? BRS.parseAmount(r[mapping.withdrawal]).value : 0;
        const dp = mapping.deposit >= 0 ? BRS.parseAmount(r[mapping.deposit]).value : 0;
        if (wd >= 0) outflow += wd; else inflow += Math.abs(wd);
        if (dp >= 0) inflow += dp; else outflow += Math.abs(dp);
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
        matchId: null
      };
    }).filter(t => t.inflow !== 0 || t.outflow !== 0 || t.narration !== '');
  };

  // Token overlap (Jaccard) for narration similarity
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

  // =========================================================
  // 5. DETERMINISTIC RECONCILIATION ENGINE
  // =========================================================
  BRS.reconcile = function (bookTxns, bankTxns, options = {}) {
    const dateTol = Number(options.dateToleranceDays || 3);
    const openingBooks = Number(options.openingBooks || 0);
    const openingBank = Number(options.openingBank || 0);

    const bMatched = new Set();
    const sMatched = new Set();
    const matched = [];
    const candidates = []; // Ambiguous 1-to-many / many-to-one requiring user confirmation

    // Detect Potential Duplicates within each file
    const detectDupes = (list) => {
      const seen = {};
      const dupes = [];
      for (const t of list) {
        const key = `${t.dateStr}|${t.paise}`;
        if (!seen[key]) seen[key] = [];
        seen[key].push(t);
      }
      Object.values(seen).forEach(arr => {
        if (arr.length > 1) {
          arr.forEach(item => dupes.push({ ...item, dupGroupSize: arr.length }));
        }
      });
      return dupes;
    };
    const bookDuplicates = detectDupes(bookTxns);
    const bankDuplicates = detectDupes(bankTxns);
    const dupBookIds = new Set(bookDuplicates.map(d => d.id));
    const dupBankIds = new Set(bankDuplicates.map(d => d.id));

    // PASS 1: Exact Match (same signed amount, same date, matching reference where available)
    for (const b of bookTxns) {
      if (bMatched.has(b.id)) continue;
      for (const s of bankTxns) {
        if (sMatched.has(s.id)) continue;
        if (b.paise === s.paise && b.date && s.date && BRS.daysBetween(b.date, s.date) === 0) {
          if (b.ref && s.ref && b.ref === s.ref) {
            bMatched.add(b.id); sMatched.add(s.id);
            matched.push({ type: 'Exact Match', confidence: 100, book: b, bank: s, diffDays: 0, diffAmt: 0 });
            break;
          }
        }
      }
    }

    // PASS 2: Reference-Based Match (matching UTR/cheque/ref, exact amount, any date)
    for (const b of bookTxns) {
      if (bMatched.has(b.id) || !b.ref) continue;
      for (const s of bankTxns) {
        if (sMatched.has(s.id) || !s.ref) continue;
        if (b.ref === s.ref && b.paise === s.paise) {
          const dd = BRS.daysBetween(b.date, s.date);
          bMatched.add(b.id); sMatched.add(s.id);
          matched.push({ type: dd === 0 ? 'Exact Match' : 'Reference Match (Date Diff)', confidence: 98, book: b, bank: s, diffDays: dd === Infinity ? '' : dd, diffAmt: 0 });
          break;
        }
      }
    }

    // PASS 3: Amount + Date Tolerance Match (1 / 3 / 7 days)
    for (const b of bookTxns) {
      if (bMatched.has(b.id)) continue;
      for (const s of bankTxns) {
        if (sMatched.has(s.id)) continue;
        if (b.paise === s.paise && b.date && s.date) {
          const dd = BRS.daysBetween(b.date, s.date);
          if (dd <= dateTol) {
            bMatched.add(b.id); sMatched.add(s.id);
            matched.push({ type: `Amount Match (≤${dateTol}d)`, confidence: dd === 0 ? 92 : 85, book: b, bank: s, diffDays: dd, diffAmt: 0 });
            break;
          }
        }
      }
    }

    // PASS 4: Narration Similarity + Same Amount (within 15 days)
    for (const b of bookTxns) {
      if (bMatched.has(b.id)) continue;
      let bestS = null, bestScore = 0;
      for (const s of bankTxns) {
        if (sMatched.has(s.id)) continue;
        if (b.paise === s.paise) {
          const sim = BRS.narrationSimilarity(b.narNorm, s.narNorm);
          if (sim >= 0.4 && sim > bestScore) { bestScore = sim; bestS = s; }
        }
      }
      if (bestS) {
        const dd = BRS.daysBetween(b.date, bestS.date);
        bMatched.add(b.id); sMatched.add(bestS.id);
        matched.push({ type: 'Narration Match', confidence: Math.round(70 + bestScore * 20), book: b, bank: bestS, diffDays: dd === Infinity ? '' : dd, diffAmt: 0 });
      }
    }

    // PASS 5: Ambiguous Matches (Amount Mismatch on same Ref, OR 1-to-Many / Many-to-1) -> NEVER AUTO-CONFIRMED
    const remBook = bookTxns.filter(b => !bMatched.has(b.id));
    const remBank = bankTxns.filter(s => !sMatched.has(s.id));

    // 5a: Same ref, different amount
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
            accepted: false
          });
        }
      }
    }

    // 5b: Many-to-One (2 or 3 Book entries summing to 1 Bank entry within dateTol)
    for (const s of remBank) {
      const sameSignBooks = remBook.filter(b => Math.sign(b.paise) === Math.sign(s.paise) && b.date && s.date && BRS.daysBetween(b.date, s.date) <= Math.max(dateTol, 5));
      for (let i = 0; i < sameSignBooks.length; i++) {
        for (let j = i + 1; j < sameSignBooks.length; j++) {
          if (sameSignBooks[i].paise + sameSignBooks[j].paise === s.paise) {
            candidates.push({
              id: `CAND-M2O-${sameSignBooks[i].id}-${sameSignBooks[j].id}-${s.id}`,
              type: 'Many-to-One (2 Books = 1 Bank)',
              books: [sameSignBooks[i], sameSignBooks[j]],
              banks: [s],
              diffAmt: 0,
              accepted: false
            });
          }
        }
      }
    }

    // Auto-classify unmatched items
    const classifyBook = (b) => {
      if (dupBookIds.has(b.id)) return 'Duplicate entries';
      const n = b.narNorm;
      const hasRefMatch = remBank.some(s => s.ref && b.ref && s.ref === b.ref);
      if (hasRefMatch) return 'Amount mismatch';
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
      const n = s.narNorm;
      const hasRefMatch = remBook.some(b => b.ref && s.ref && b.ref === s.ref);
      if (hasRefMatch) return 'Amount mismatch';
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

    // Calculate Balances & KPIs
    const sumBookSigned = bookTxns.reduce((acc, t) => acc + t.paise, 0) / 100;
    const sumBankSigned = bankTxns.reduce((acc, t) => acc + t.paise, 0) / 100;
    const closingBooks = BRS.round2(openingBooks + sumBookSigned);
    const closingBank = BRS.round2(openingBank + sumBankSigned);

    const unmatchedDebitAmt = BRS.round2(
      unmatchedBook.reduce((a, b) => a + b.inflow, 0) + unmatchedBank.reduce((a, s) => a + s.outflow, 0)
    );
    const unmatchedCreditAmt = BRS.round2(
      unmatchedBook.reduce((a, b) => a + b.outflow, 0) + unmatchedBank.reduce((a, s) => a + s.inflow, 0)
    );

    const reconPct = bookTxns.length ? BRS.round2((bMatched.size / bookTxns.length) * 100) : 0;

    return {
      summary: {
        totalBook: bookTxns.length,
        totalBank: bankTxns.length,
        matchedCount: matched.length,
        unmatchedBookCount: unmatchedBook.length,
        unmatchedBankCount: unmatchedBank.length,
        duplicateCount: bookDuplicates.length + bankDuplicates.length,
        unmatchedDebitAmt,
        unmatchedCreditAmt,
        reconPct,
        openingBooks,
        openingBank,
        closingBooks,
        closingBank,
        variance: BRS.round2(closingBank - closingBooks)
      },
      matched,
      unmatchedBook,
      unmatchedBank,
      candidates,
      duplicates: { book: bookDuplicates, bank: bankDuplicates }
    };
  };

  // =========================================================
  // 6. EXPORT 7-SHEET EXCEL BRS WORKBOOK
  // =========================================================
  BRS.exportExcelReport = function (result) {
    if (!window.XLSX) return alert('SheetJS library not loaded.');
    const wb = XLSX.utils.book_new();
    const s = result.summary;

    // Sheet 1: Reconciliation Summary
    const sumRows = [
      ['EXCEL READY BY CA READY - BANK RECONCILIATION SUMMARY'],
      ['Generated On', new Date().toLocaleString('en-IN')],
      [],
      ['Metric', 'Value'],
      ['Total Bank Book Transactions', s.totalBook],
      ['Total Bank Statement Transactions', s.totalBank],
      ['Matched Transactions', s.matchedCount],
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

    // Sheet 2: Matched Transactions
    const mRows = result.matched.map(m => ({
      'Match Type': m.type,
      'Confidence %': m.confidence,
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

    // Sheet 3: Unmatched Bank Book
    const ubRows = result.unmatchedBook.map(b => ({
      'ID': b.id,
      'Date': b.dateStr,
      'Narration': b.narration,
      'Ref / Cheque': b.refRaw,
      'Debit / Inflow (₹)': b.inflow,
      'Credit / Outflow (₹)': b.outflow,
      'Net Signed (₹)': b.signed,
      'Category': b.category
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ubRows.length ? ubRows : [{ Note: 'Nil' }]), 'Unmatched Bank Book');

    // Sheet 4: Unmatched Bank Statement
    const usRows = result.unmatchedBank.map(t => ({
      'ID': t.id,
      'Date': t.dateStr,
      'Narration': t.narration,
      'UTR / Ref': t.refRaw,
      'Withdrawal (₹)': t.outflow,
      'Deposit (₹)': t.inflow,
      'Net Signed (₹)': t.signed,
      'Category': t.category
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(usRows.length ? usRows : [{ Note: 'Nil' }]), 'Unmatched Bank Statement');

    // Sheet 5: Potential Duplicates
    const dRows = [
      ...result.duplicates.book.map(d => ({ Source: 'Bank Book', ID: d.id, Date: d.dateStr, Narration: d.narration, Amount: d.signed, Ref: d.refRaw })),
      ...result.duplicates.bank.map(d => ({ Source: 'Bank Statement', ID: d.id, Date: d.dateStr, Narration: d.narration, Amount: d.signed, Ref: d.refRaw }))
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(dRows.length ? dRows : [{ Note: 'No duplicates detected' }]), 'Potential Duplicates');

    // Sheet 6: Exception Report (Pending Ambiguous Matches)
    const eRows = result.candidates.map(c => ({
      'Exception Type': c.type,
      'Status': c.accepted ? 'Confirmed by User' : 'Pending Review',
      'Book Entry IDs': c.books.map(x => x.id).join(', '),
      'Bank Entry IDs': c.banks.map(x => x.id).join(', '),
      'Difference (₹)': c.diffAmt
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(eRows.length ? eRows : [{ Note: 'No exceptions' }]), 'Exception Report');

    // Sheet 7: Final Bank Reconciliation Statement (BRS)
    const chqIssuedNotPresented = BRS.round2(result.unmatchedBook.filter(b => b.outflow > 0).reduce((a, b) => a + b.outflow, 0));
    const chqDepositedNotCleared = BRS.round2(result.unmatchedBook.filter(b => b.inflow > 0).reduce((a, b) => a + b.inflow, 0));
    const directCreditsInBank = BRS.round2(result.unmatchedBank.filter(t => t.inflow > 0).reduce((a, t) => a + t.inflow, 0));
    const directDebitsInBank = BRS.round2(result.unmatchedBank.filter(t => t.outflow > 0).reduce((a, t) => a + t.outflow, 0));
    const calculatedBankBal = BRS.round2(s.closingBooks + chqIssuedNotPresented - chqDepositedNotCleared + directCreditsInBank - directDebitsInBank);
    const unexplainedDiff = BRS.round2(s.closingBank - calculatedBankBal);

    const brsRows = [
      ['FINAL BANK RECONCILIATION STATEMENT (BRS)'],
      ['Particulars', 'Amount (₹)'],
      ['Balance as per Bank Book (Closing)', s.closingBooks],
      ['Add: Cheques issued / Payments in Books not yet in Bank', chqIssuedNotPresented],
      ['Add: Direct Credits / Interest in Bank not yet in Books', directCreditsInBank],
      ['Less: Cheques deposited / Receipts in Books not yet cleared in Bank', -chqDepositedNotCleared],
      ['Less: Direct Debits / Bank Charges not yet recorded in Books', -directDebitsInBank],
      ['Calculated Balance as per Bank Statement', calculatedBankBal],
      ['Actual Balance as per Bank Statement', s.closingBank],
      ['Unexplained Difference (Should be 0.00)', unexplainedDiff]
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(brsRows), 'Final BRS');

    XLSX.writeFile(wb, `ExcelReady_BRS_Report_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  window.BRSEngine = BRS;
})(window);
