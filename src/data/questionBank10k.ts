import type { CellValue, QuestionItem } from '../types/excel';

export const TOTAL_10K_QUESTIONS = 10000;

export const QUESTION_CATEGORIES = [
  'Dynamic Arrays & Excel 365',
  'Financial Modeling & Valuation',
  'Lookup & Reference Engineering',
  'Conditional Aggregation',
  'Text Parsing & Normalization',
  'Date, Time & Payroll Schedules',
  'Statistical & Cohort Analysis',
  'Inventory & Supply Chain',
  'Lambda & Functional Composition',
  'Error Handling & Data Auditing',
  'Sales & Commission Tiers',
  'Matrix & Multi-Criteria Logic',
] as const;

const CURATED_FLAGSHIP_QUESTIONS: QuestionItem[] = [
  {
    id: 1,
    category: 'Lookup & Reference Engineering',
    difficulty: 'Intermediate',
    topic: 'Exact Two-Way XLOOKUP with Not-Found Fallback',
    prompt: 'Look up the Unit Price for SKU "SKU-204" from column A and return column C, defaulting to 0 if not found.',
    sampleHeaders: ['SKU', 'Product', 'Unit Price', 'Stock'],
    sampleRows: [
      ['SKU-101', 'Router Pro', 240, 18],
      ['SKU-204', 'Switch 24P', 490, 9],
      ['SKU-309', 'Patch Cable', 18, 120],
    ],
    modernFormula: '=XLOOKUP("SKU-204", A2:A4, C2:C4, 0)',
    legacyFormula: '=IFERROR(INDEX(C2:C4, MATCH("SKU-204", A2:A4, 0)), 0)',
    explanation: 'XLOOKUP searches column A directly for "SKU-204" and returns the aligned value from column C with an integrated not-found fallback.',
  },
  {
    id: 2,
    category: 'Conditional Aggregation',
    difficulty: 'Intermediate',
    topic: 'Multi-Criteria Revenue Summation',
    prompt: 'Calculate total Revenue (Column D) for Region "EMEA" (Column B) where Status (Column C) is "Closed".',
    sampleHeaders: ['Deal', 'Region', 'Status', 'Revenue'],
    sampleRows: [
      ['D-01', 'EMEA', 'Closed', 42000],
      ['D-02', 'APAC', 'Closed', 31000],
      ['D-03', 'EMEA', 'Pipeline', 19000],
      ['D-04', 'EMEA', 'Closed', 28500],
    ],
    modernFormula: '=SUMIFS(D2:D5, B2:B5, "EMEA", C2:C5, "Closed")',
    legacyFormula: '=SUMIFS(D2:D5, B2:B5, "EMEA", C2:C5, "Closed")',
    explanation: 'SUMIFS evaluates multiple criteria ranges simultaneously and sums matching rows in column D.',
  },
  {
    id: 3,
    category: 'Dynamic Arrays & Excel 365',
    difficulty: 'Advanced',
    topic: 'Sorted Unique Active Categories via FILTER + SORT + UNIQUE',
    prompt: 'Extract a sorted unique list of Categories (Column B) where Revenue (Column C) exceeds 25,000.',
    sampleHeaders: ['Account', 'Category', 'Revenue'],
    sampleRows: [
      ['Acme', 'Enterprise', 48000],
      ['Beta', 'SMB', 12000],
      ['Gamma', 'Mid-Market', 29000],
      ['Delta', 'Enterprise', 54000],
    ],
    modernFormula: '=SORT(UNIQUE(FILTER(B2:B5, C2:C5>25000)))',
    legacyFormula: '=COUNTIFS(C2:C5, ">25000")',
    explanation: 'FILTER isolates rows above 25,000, UNIQUE deduplicates categories, and SORT orders them alphabetically. Legacy Excel lacks native spilling arrays so a count summary or helper column is used.',
  },
  {
    id: 4,
    category: 'Lambda & Functional Composition',
    difficulty: 'Master',
    topic: 'LET Variable Binding for Margin & Tier Evaluation',
    prompt: 'Compute net margin from Revenue (B2:B5) and Cost (C2:C5) using LET and classify >= 35% as "High Margin".',
    sampleHeaders: ['Quarter', 'Revenue', 'Cost'],
    sampleRows: [
      ['Q1', 150000, 90000],
      ['Q2', 180000, 110000],
      ['Q3', 210000, 125000],
      ['Q4', 240000, 148000],
    ],
    modernFormula: '=LET(rev, SUM(B2:B5), cost, SUM(C2:C5), margin, (rev-cost)/rev, IF(margin>=0.35, "High Margin", "Standard Margin"))',
    legacyFormula: '=IF((SUM(B2:B5)-SUM(C2:C5))/SUM(B2:B5)>=0.35, "High Margin", "Standard Margin")',
    explanation: 'LET binds intermediate totals once, avoiding repeated SUM evaluations and improving formula readability.',
  },
  {
    id: 5,
    category: 'Text Parsing & Normalization',
    difficulty: 'Intermediate',
    topic: 'Extract Domain Name from Corporate Email',
    prompt: 'Extract the domain portion after "@" from the email in A2.',
    sampleHeaders: ['Email', 'Department'],
    sampleRows: [
      ['elena.rostova@sheetcraft.io', 'Engineering'],
      ['marcus.vance@acme-corp.com', 'Finance'],
    ],
    modernFormula: '=TEXTAFTER(A2, "@")',
    legacyFormula: '=MID(A2, FIND("@", A2)+1, LEN(A2)-FIND("@", A2))',
    explanation: 'TEXTAFTER cleanly returns the substring after the "@" delimiter; legacy Excel uses MID + FIND + LEN.',
  },
  {
    id: 6,
    category: 'Financial Modeling & Valuation',
    difficulty: 'Advanced',
    topic: 'Net Present Value (NPV) of Irregular Cash Flows',
    prompt: 'Calculate Net Present Value at a 9.5% discount rate for initial outlay B2 and future cash flows B3:B6.',
    sampleHeaders: ['Period', 'Cash Flow'],
    sampleRows: [
      ['Year 0', -250000],
      ['Year 1', 75000],
      ['Year 2', 92000],
      ['Year 3', 115000],
      ['Year 4', 130000],
    ],
    modernFormula: '=NPV(0.095, B3:B6) + B2',
    legacyFormula: '=NPV(0.095, B3:B6) + B2',
    explanation: 'Excel NPV discounts cash flows starting at Period 1, so Period 0 initial investment (B2) is added outside NPV.',
  },
  {
    id: 7,
    category: 'Statistical & Cohort Analysis',
    difficulty: 'Intermediate',
    topic: 'Weighted Average Price via SUMPRODUCT',
    prompt: 'Compute the volume-weighted average unit price using Units (B2:B5) and Price (C2:C5).',
    sampleHeaders: ['SKU', 'Units', 'Price'],
    sampleRows: [
      ['A', 120, 45],
      ['B', 340, 32],
      ['C', 85, 78],
      ['D', 210, 54],
    ],
    modernFormula: '=SUMPRODUCT(B2:B5, C2:C5) / SUM(B2:B5)',
    legacyFormula: '=SUMPRODUCT(B2:B5, C2:C5) / SUM(B2:B5)',
    explanation: 'SUMPRODUCT multiplies paired arrays of quantities and prices, then divides by total units.',
  },
  {
    id: 8,
    category: 'Error Handling & Data Auditing',
    difficulty: 'Foundational',
    topic: 'Safe Division with Zero-Denominator Guard',
    prompt: 'Divide Gross Profit (B2) by Revenue (C2) safely, returning 0 if Revenue is zero or produces an error.',
    sampleHeaders: ['Account', 'Gross Profit', 'Revenue'],
    sampleRows: [
      ['NewCo', 0, 0],
      ['Core', 84000, 140000],
    ],
    modernFormula: '=IFERROR(B2/C2, 0)',
    legacyFormula: '=IF(C2=0, 0, B2/C2)',
    explanation: 'IFERROR catches #DIV/0! and returns 0 cleanly; explicit zero checking also prevents division errors.',
  },
];

const REGIONS = ['North America', 'EMEA', 'APAC', 'LATAM', 'DACH', 'Nordics'];
const DEPTS = ['Engineering', 'Finance', 'Sales', 'Operations', 'Marketing', 'Support'];
const PRODUCTS = ['Cloud Suite', 'Analytics Pro', 'Data Connector', 'Enterprise Seat', 'Audit Add-on', 'API Tier'];

// Deterministic O(1) indexed generator for all 10,000 Excel engineering questions
export function getQuestionByIndex(indexZeroBased: number): QuestionItem {
  if (indexZeroBased < CURATED_FLAGSHIP_QUESTIONS.length) {
    return CURATED_FLAGSHIP_QUESTIONS[indexZeroBased];
  }

  const id = indexZeroBased + 1;
  const catIdx = indexZeroBased % QUESTION_CATEGORIES.length;
  const category = QUESTION_CATEGORIES[catIdx];
  const difficulties: QuestionItem['difficulty'][] = ['Foundational', 'Intermediate', 'Advanced', 'Master'];
  const difficulty = difficulties[(indexZeroBased >> 2) % difficulties.length];

  const region = REGIONS[indexZeroBased % REGIONS.length];
  const dept = DEPTS[(indexZeroBased * 3) % DEPTS.length];
  const product = PRODUCTS[(indexZeroBased * 5) % PRODUCTS.length];
  const threshold = 1000 + ((indexZeroBased * 137) % 45000);
  const ratePct = 5 + ((indexZeroBased * 7) % 25);
  const v1 = 12000 + ((indexZeroBased * 521) % 38000);
  const v2 = 8000 + ((indexZeroBased * 313) % 42000);
  const v3 = 15000 + ((indexZeroBased * 719) % 55000);
  const v4 = 5000 + ((indexZeroBased * 197) % 29000);

  const pattern = indexZeroBased % 6;

  if (pattern === 0) {
    return {
      id,
      category,
      difficulty,
      topic: `Multi-Condition Sum for ${region} (${product})`,
      prompt: `Q#${id}: Sum Amount (D2:D5) where Region (B2:B5) equals "${region}" and Amount exceeds ${threshold}.`,
      sampleHeaders: ['Order', 'Region', 'Product', 'Amount'],
      sampleRows: [
        [`ORD-${id}A`, region, product, v1],
        [`ORD-${id}B`, REGIONS[(indexZeroBased + 1) % REGIONS.length], product, v2],
        [`ORD-${id}C`, region, PRODUCTS[(indexZeroBased + 1) % PRODUCTS.length], v3],
        [`ORD-${id}D`, region, product, v4],
      ],
      modernFormula: `=SUMIFS(D2:D5, B2:B5, "${region}", D2:D5, ">${threshold}")`,
      legacyFormula: `=SUMIFS(D2:D5, B2:B5, "${region}", D2:D5, ">${threshold}")`,
      explanation: `Applies dual criteria on Region ("${region}") and numeric threshold (>${threshold}) across D2:D5.`,
    };
  }

  if (pattern === 1) {
    return {
      id,
      category,
      difficulty,
      topic: `XLOOKUP vs INDEX/MATCH for ${dept} Cost Center`,
      prompt: `Q#${id}: Look up Budget (C2:C5) for Department "${dept}" in A2:A5 with fallback 0.`,
      sampleHeaders: ['Department', 'Headcount', 'Budget'],
      sampleRows: [
        [DEPTS[0], 14, v1],
        [dept, 22, v3],
        [DEPTS[(indexZeroBased + 2) % DEPTS.length], 9, v2],
        [DEPTS[(indexZeroBased + 4) % DEPTS.length], 16, v4],
      ],
      modernFormula: `=XLOOKUP("${dept}", A2:A5, C2:C5, 0)`,
      legacyFormula: `=IFERROR(INDEX(C2:C5, MATCH("${dept}", A2:A5, 0)), 0)`,
      explanation: `Finds "${dept}" in A2:A5 and returns its aligned budget from C2:C5 safely.`,
    };
  }

  if (pattern === 2) {
    return {
      id,
      category,
      difficulty,
      topic: `LET-Based Margin & ${ratePct}% Tax Adjustment`,
      prompt: `Q#${id}: Sum Gross Revenue (B2:B5), deduct ${ratePct}% tax reserve, and verify net value via LET.`,
      sampleHeaders: ['Period', 'Gross Revenue', 'Units'],
      sampleRows: [
        ['M1', v1, 40],
        ['M2', v2, 35],
        ['M3', v3, 52],
        ['M4', v4, 28],
      ],
      modernFormula: `=LET(gross, SUM(B2:B5), tax, gross*${(ratePct / 100).toFixed(2)}, gross - tax)`,
      legacyFormula: `=SUM(B2:B5)*(1-${(ratePct / 100).toFixed(2)})`,
      explanation: `Computes total gross revenue and subtracts the ${ratePct}% reserve cleanly.`,
    };
  }

  if (pattern === 3) {
    return {
      id,
      category,
      difficulty,
      topic: `Weighted Average & Unit Economics (${product})`,
      prompt: `Q#${id}: Compute weighted average revenue per unit across B2:B5 (Units) and C2:C5 (Price).`,
      sampleHeaders: ['Channel', 'Units', 'Unit Price'],
      sampleRows: [
        ['Direct', 45 + (indexZeroBased % 30), 120 + (indexZeroBased % 40)],
        ['Partner', 28 + (indexZeroBased % 20), 105 + (indexZeroBased % 35)],
        ['Online', 64 + (indexZeroBased % 25), 98 + (indexZeroBased % 30)],
        ['Enterprise', 18 + (indexZeroBased % 15), 210 + (indexZeroBased % 50)],
      ],
      modernFormula: '=IFERROR(SUMPRODUCT(B2:B5, C2:C5)/SUM(B2:B5), 0)',
      legacyFormula: '=IF(SUM(B2:B5)=0, 0, SUMPRODUCT(B2:B5, C2:C5)/SUM(B2:B5))',
      explanation: 'Uses SUMPRODUCT divided by total units with zero-denominator protection.',
    };
  }

  if (pattern === 4) {
    return {
      id,
      category,
      difficulty,
      topic: `Dynamic FILTER & Count Threshold (>${threshold})`,
      prompt: `Q#${id}: Filter records in A2:C5 where Value (C2:C5) is greater than ${threshold}, or count qualifying rows.`,
      sampleHeaders: ['Item', 'Region', 'Value'],
      sampleRows: [
        [`Item-${id}-1`, region, v1],
        [`Item-${id}-2`, region, v2],
        [`Item-${id}-3`, region, v3],
        [`Item-${id}-4`, region, v4],
      ],
      modernFormula: `=FILTER(A2:C5, C2:C5>${threshold}, "None")`,
      legacyFormula: `=COUNTIF(C2:C5, ">${threshold}")`,
      explanation: `FILTER returns matching rows dynamically in Excel 365; COUNTIF counts qualifying rows in all Excel versions.`,
    };
  }

  return {
    id,
    category,
    difficulty,
    topic: `Text Delimiter Extraction & Normalization #${id}`,
    prompt: `Q#${id}: Extract the identifier prefix before "-" from cell A2 and uppercase it.`,
    sampleHeaders: ['Record Code', 'Department'],
    sampleRows: [
      [`${region.slice(0, 3).toLowerCase()}-${id}-ops`, dept],
      [`emea-${id + 1}-fin`, 'Finance'],
    ],
    modernFormula: '=UPPER(TEXTBEFORE(A2, "-"))',
    legacyFormula: '=UPPER(LEFT(A2, FIND("-", A2)-1))',
    explanation: 'TEXTBEFORE extracts the prefix before the first hyphen; legacy Excel pairs LEFT with FIND.',
  };
}

export function queryQuestions(options: {
  search?: string;
  category?: string;
  difficulty?: string;
  offset?: number;
  limit?: number;
}): { items: QuestionItem[]; totalMatched: number } {
  const { search = '', category = 'All', difficulty = 'All', offset = 0, limit = 50 } = options;
  const q = search.trim().toLowerCase();

  // Fast path when no filters
  if (!q && category === 'All' && difficulty === 'All') {
    const slice: QuestionItem[] = [];
    const end = Math.min(offset + limit, TOTAL_10K_QUESTIONS);
    for (let i = offset; i < end; i++) {
      slice.push(getQuestionByIndex(i));
    }
    return { items: slice, totalMatched: TOTAL_10K_QUESTIONS };
  }

  const matched: QuestionItem[] = [];
  for (let i = 0; i < TOTAL_10K_QUESTIONS; i++) {
    const item = getQuestionByIndex(i);
    if (category !== 'All' && item.category !== category) continue;
    if (difficulty !== 'All' && item.difficulty !== difficulty) continue;
    if (q) {
      const hay = `${item.id} ${item.topic} ${item.prompt} ${item.modernFormula} ${item.category}`.toLowerCase();
      if (!hay.includes(q)) continue;
    }
    matched.push(item);
  }

  return {
    items: matched.slice(offset, offset + limit),
    totalMatched: matched.length,
  };
}
