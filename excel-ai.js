// api/excel-ai.js
// Zero-dependency Vercel Serverless Function for Excel Ready (by CA Ready)

export default async function handler(req, res) {
  // Handle CORS preflight if needed
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed. Use POST.' });
  }

  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    return res.status(500).json({
      error: 'Server configuration error: GEMINI_API_KEY environment variable is missing.'
    });
  }

  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    const { mode, payload } = body || {};

    if (!mode || !payload) {
      return res.status(400).json({ error: 'Missing required fields: mode and payload.' });
    }

    const systemInstruction = `You are Excel Ready, an expert AI Excel, VBA, and Power Query assistant built specifically for Chartered Accountants (CAs), finance teams, and SME owners in India.
You understand Indian accounting contexts deeply: GST (GSTR-2B vs Purchase Register reconciliation, HSN/SAC, IGST/CGST/SGST), TDS sections, PAN/GSTIN formats (regex/pattern extraction), Indian Financial Year (FY April 1 to March 31, e.g., FY 2025-26), Tally exports, bank narrations, and ageing buckets (0-30, 31-60, 61-90, 90+ days).
Always return a strictly valid JSON object matching the exact schema requested for the active mode. Never include markdown code fences outside the JSON string values.`;

    let prompt = '';

    if (mode === 'generate') {
      const { description, excelVersion } = payload;
      if (!description) return res.status(400).json({ error: 'Please describe the formula you need.' });

      prompt = `Mode: Formula Generator
User Request: "${description}"
Target Excel Version: "${excelVersion || 'Excel 365 / Dynamic Arrays'}"

Return a JSON object with EXACTLY these keys:
{
  "formula": "Exact primary Excel formula starting with =",
  "legacyFallback": "Compatible formula for Excel 2016/2019 (without XLOOKUP/FILTER/LET/TEXTSPLIT) starting with =",
  "explanation": ["Step 1 concise explanation", "Step 2 concise explanation", "Step 3 concise explanation"],
  "testTip": "One practical tip to verify this formula on real Indian accounting data (e.g., handling spaces, text-formatted dates, or blank cells)."
}`;
    } else if (mode === 'explain') {
      const { formula, errorType } = payload;
      if (!formula) return res.status(400).json({ error: 'Please paste an Excel formula to explain or debug.' });

      prompt = `Mode: Formula Explainer & Debugger
Formula: "${formula}"
Reported Error: "${errorType || 'Unknown / Explain Only'}"

Return a JSON object with EXACTLY these keys:
{
  "summary": "Plain English explanation of what this formula is trying to do.",
  "rootCause": "Likely root cause of the reported error (or common pitfall if no error reported).",
  "correctedFormula": "Fixed, safer Excel formula starting with = (e.g., wrapped in IFERROR/TRIM where appropriate).",
  "prevention": "Actionable advice on how to prevent this error in future sheets."
}`;
    } else if (mode === 'inspect') {
      const { sheetName, schema, sampleRows, question } = payload;
      if (!question || !schema) {
        return res.status(400).json({ error: 'Please upload a sheet and enter your question.' });
      }

      prompt = `Mode: Sheet Inspector (Client-Side Schema Analysis)
Sheet Name: "${sheetName || 'Sheet1'}"
Columns Schema: ${JSON.stringify(schema)}
First 3 Sample Rows (for type/format inference only): ${JSON.stringify(sampleRows || [])}
User Goal: "${question}"

Write exact Excel formulas referencing the REAL column letters provided above (assume data starts at Row 2 if Row 1 has headers).

Return a JSON object with EXACTLY these keys:
{
  "formula": "Exact Excel formula referencing the real column letters (e.g., A2, B2, etc.) starting with =",
  "legacyFallback": "Legacy Excel 2016/2019 fallback formula if different, otherwise same formula starting with =",
  "targetColumnHint": "Suggested new column header name and where to paste the formula (e.g., 'Paste in cell F2 and drag down').",
  "explanation": ["Brief step explaining how the column letters map to the user's sheet", "Brief step explaining the logic"],
  "testTip": "Practical tip based on the sample data format observed."
}`;
    } else if (mode === 'automation') {
      const { codeType, taskDescription } = payload;
      if (!taskDescription) return res.status(400).json({ error: 'Please describe the repetitive task to automate.' });

      prompt = `Mode: VBA & Power Query (M) Builder
Requested Language: "${codeType || 'VBA Macro'}"
Task Description: "${taskDescription}"

Return a JSON object with EXACTLY these keys:
{
  "title": "Short title for this automation script",
  "code": "Complete, ready-to-paste, commented code block (no markdown backticks)",
  "steps": [
    "Step 1: Exact instruction on where to open the editor in Excel",
    "Step 2: Exact instruction on where to paste the code",
    "Step 3: Exact instruction on how to run or save the macro/query"
  ],
  "warning": "One short safety tip (e.g., test on a copy of the workbook first, or save as .xlsm)."
}`;
    } else {
      return res.status(400).json({ error: 'Invalid mode provided.' });
    }

    const geminiUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(apiKey)}`;

    const response = await fetch(geminiUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        systemInstruction: {
          parts: [{ text: systemInstruction }]
        },
        contents: [
          {
            role: 'user',
            parts: [{ text: prompt }]
          }
        ],
        generationConfig: {
          temperature: 0.2,
          responseMimeType: 'application/json'
        }
      })
    });

    if (!response.ok) {
      const errorText = await response.text();
      console.error('Gemini API Error:', response.status, errorText);
      return res.status(502).json({
        error: 'AI service returned an error. Please try again in a moment.'
      });
    }

    const data = await response.json();
    const rawText = data?.candidates?.[0]?.content?.parts?.[0]?.text;

    if (!rawText) {
      return res.status(502).json({ error: 'Empty response received from AI.' });
    }

    // Parse and clean JSON safely
    const cleaned = rawText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
    const parsedResult = JSON.parse(cleaned);

    return res.status(200).json({
      success: true,
      mode,
      data: parsedResult
    });
  } catch (error) {
    console.error('Serverless Handler Error:', error);
    return res.status(500).json({
      error: 'Something went wrong while processing your request. Please check your input and try again.'
    });
  }
}
