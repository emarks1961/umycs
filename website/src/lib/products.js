import raw from '../data/portfolio.raw.json' with { type: 'json' };

// Industries that exist in the PDM for internal use and are never shown on the site.
const HIDDEN_INDUSTRY = /^sample list/i;
// Template text left in the PDM for rows that are not finished yet.
const PLACEHOLDER = /^write short .* here$/i;

const first = (v) => {
  const value = Array.isArray(v) ? v[0] : v;
  if (value === undefined || value === null) return '';
  const text = String(value).replace(/\s+/g, ' ').trim();
  return PLACEHOLDER.test(text) ? '' : text;
};

// Supplier references such as "(per <supplier> ... Info Sheet)" stay internal.
const stripSourceNote = (text) => text.replace(/\s*\(per [^)]*\)/gi, '').trim();

export const slugify = (text) =>
  text
    .normalize('NFKD')
    .replace(/®/g, '')
    .replace(/[^\w\s-]/g, '')
    .trim()
    .toLowerCase()
    .replace(/[\s_]+/g, '-')
    .replace(/-+/g, '-');

export const products = raw
  .map((row) => {
    const name = first(row['Product name']);
    const industry = first(row.Industry);
    return {
      id: row.ID,
      name,
      slug: slugify(name),
      industry,
      industrySlug: slugify(industry),
      sequence: Number(row.Sequence) || 0,
      type: first(row['Product Type']),
      application: first(row.Application),
      description: first(row.Description),
      gmStatus: first(row['GM Status']),
      form: first(row['Physical form']),
      activity: first(row.Activity),
      shelfLife: first(row['Shelf Life (Months)']),
      storage: first(row['Storage Conditions']),
      dietary: first(row['Dietary Information']),
      allergens: stripSourceNote(first(row.Allergens)),
      packSize: first(row['Pack Size (kg)']),
    };
  })
  .filter((p) => p.name && p.industry && !HIDDEN_INDUSTRY.test(p.industry))
  .sort((a, b) => a.industry.localeCompare(b.industry) || a.sequence - b.sequence);

// Presentation order for the industries; anything new in the PDM is appended.
const ORDER = ['Baking', 'Dairy', 'Brewing', 'Wine', 'Fruit Juice', 'Alcohol Production', 'Olive Oil', 'Vegetable Processing', 'Food & Beverage'];

export const industries = [...new Set(products.map((p) => p.industry))]
  .sort((a, b) => {
    const ia = ORDER.indexOf(a), ib = ORDER.indexOf(b);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib) || a.localeCompare(b);
  })
  .map((name) => ({
    name,
    slug: slugify(name),
    products: products.filter((p) => p.industry === name),
  }));

export const INDUSTRY_TEXT = {
  Baking: 'Enzymes for dough conditioning, softening and strengthening, fermentation and freshkeeping.',
  Dairy: 'Coagulants, preservatives and enhancers for cheese, lactose-free and other dairy products.',
  Brewing: 'Enzyme solutions for mashing, filtration and flavour control in beer production.',
  Wine: 'Pectolytic enzymes for clarification, maceration and extraction in winemaking.',
  'Fruit Juice': 'Enzymes for depectinisation, clarification, starch removal and filtration of juices.',
  'Alcohol Production': 'Liquefaction and saccharification enzymes for potable and fuel alcohol.',
  'Olive Oil': 'Enzyme complexes that improve oil extraction yield.',
  'Vegetable Processing': 'Enzyme complexes for vegetable maceration and processing.',
  'Food & Beverage': 'Enzymes for a wide range of food and beverage applications.',
};

export const INDUSTRY_IMAGE = {
  Baking: '/img/ind-baking.jpg',
  Dairy: '/img/ind-dairy.jpg',
};
