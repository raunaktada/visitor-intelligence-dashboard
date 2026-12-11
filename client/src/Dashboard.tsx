import React, { useState, useEffect, useMemo, useCallback } from 'react';
import * as XLSX from 'xlsx';
import './Dashboard.css';

const MONTH_KEYS = ['Feb 2026', 'Mar 2026', 'Apr 2026', 'May 2026', 'Jun 2026', 'Jul 2026', 'Aug 2026', 'Sep 2026'];

type TabId = 'all' | 'customers' | 'defense' | 'datacenter' | 'manufacturing' | 'healthcare' | 'cpg' | 'under1b';

interface MonthData { users: number; sessions: number; views: number; }
interface Contact { name: string; title: string; email: string; linkedin: string; pageViewed: string; }
interface Company {
  name: string;
  revenue: string;
  category?: string;
  source?: string;
  months: Record<string, MonthData>;
  contacts: Contact[];
}
interface Individual {
  firstName: string; lastName: string; email: string; company: string;
  title: string; website: string; lastSeenAt: string; pageViews: number; linkedin: string;
}

// Parse "DD-MM-YYYY HH:MM" → "Mon YYYY" matching MONTH_KEYS format e.g. "Feb 2026"
function artisanMonth(lastSeenAt: string): string {
  const [datePart] = lastSeenAt.split(' ');
  const [, mm, yyyy] = datePart.split('-');
  const month = new Date(Number(yyyy), Number(mm) - 1).toLocaleString('en-US', { month: 'short' });
  return `${month} ${yyyy}`;
}

const SEP_PLACEHOLDER_DATE = '28-09-2026 12:00';

// "28-09-2026 12:00" → "28 Sep 2026"
function fmtVisitDate(lastSeenAt: string): string {
  // 28-09-2026 12:00 is a placeholder (Artisan export date), not a real visit date: keeps the row in Sep 2026 but shows no date
  if (lastSeenAt === SEP_PLACEHOLDER_DATE) return '';
  const [dd, mm, yyyy] = (lastSeenAt.split(' ')[0] ?? '').split('-');
  if (!dd || !mm || !yyyy) return '';
  const month = new Date(Number(yyyy), Number(mm) - 1).toLocaleString('en-US', { month: 'short' });
  return `${Number(dd)} ${month} ${yyyy}`;
}

const TABS: { id: TabId; label: string; sheet: string }[] = [
  { id: 'all',           label: 'All Companies',        sheet: '' },
  { id: 'customers',     label: 'Customers & Partners', sheet: 'Customers & Partners' },
  { id: 'defense',       label: 'Defense',              sheet: 'Defense Manufacturers - 1B+' },
  { id: 'datacenter',    label: 'Data Center',          sheet: 'Data Center Mfg - 1B+' },
  { id: 'manufacturing', label: 'Manufacturing',        sheet: 'Manufacturing - 1B+' },
  { id: 'healthcare',    label: 'Healthcare / MedTech', sheet: 'Healthcare_MedTech - 1B+' },
  { id: 'cpg',           label: 'CPG',                  sheet: 'CPG - 1B+' },
  { id: 'under1b',       label: 'Under $1B',            sheet: 'Under $1B (250M-1B)' },
];

// Strip legal suffixes for fuzzy dedup (mirrors sharepoint normalizeName)
function normalizeName(n: string): string {
  return n.toLowerCase()
    .replace(/[',]/g, '')
    .replace(/\b(inc|llc|corp|corporation|ltd|plc|co|company|systems?|group|holdings|international|global|enterprises|industries)\b/g, '')
    .replace(/[^a-z0-9]/g, '')
    .trim();
}

// Hardcoded categories for Under $1B companies missing Category in the sheet
const UNDER1B_CATEGORIES: Record<string, string> = {
  // Healthcare / MedTech
  'hnl lab medicine':                          'Healthcare / MedTech',
  'ocli vision':                               'Healthcare / MedTech',
  'blanchard valley health system':            'Healthcare / MedTech',
  'texoma medical center':                     'Healthcare / MedTech',
  'hurley medical center':                     'Healthcare / MedTech',
  'palos health':                              'Healthcare / MedTech',
  "children's hospital of the king's daughters": 'Healthcare / MedTech',
  'crouse health':                             'Healthcare / MedTech',
  'springfield clinic':                        'Healthcare / MedTech',
  'senderra rx specialty pharmacy':            'Healthcare / MedTech',
  'brightstar care':                           'Healthcare / MedTech',
  'owensboro health':                          'Healthcare / MedTech',
  "nicklaus children's health system":         'Healthcare / MedTech',
  'starkey hearing':                           'Healthcare / MedTech',
  'lifehealthcare':                            'Healthcare / MedTech',
  'mary washington healthcare':                'Healthcare / MedTech',
  'hillcrest healthcare system':               'Healthcare / MedTech',
  'piedmont':                                  'Healthcare / MedTech',
  // CPG
  "stella & chewy's":                         'CPG',
  'varsity spirit':                            'CPG',
  "papa murphy's international":               'CPG',
  'rodan + fields':                            'CPG',
  // Defense
  'draper':                                    'Defense',
  'janicki industries':                        'Defense',
  // Manufacturing
  "d'addario & company, inc.":                 'Manufacturing',
  'camco manufacturing inc.':                  'Manufacturing',
  'warn industries':                           'Manufacturing',
  'kamco supply corp.':                        'Manufacturing',
  'giesecke & devrient america, inc':          'Manufacturing',
  'aaf international':                         'Manufacturing',
  'core molding technologies':                 'Manufacturing',
  'piedmont plastics':                         'Manufacturing',
  'heatcraft worldwide refrigeration':         'Manufacturing',
  'techniplas':                                'Manufacturing',
  'carolina cat':                              'Manufacturing',
  'douglas dynamics, inc.':                    'Manufacturing',
  'onesource distributors':                    'Manufacturing',
  'cognex corporation':                        'Manufacturing',
  'crane chempharma & energy':                 'Manufacturing',
  'kamax':                                     'Manufacturing',
  'oregon tool, inc':                          'Manufacturing',
  'infineum':                                  'Manufacturing',
  'ogcc behavioral service center inc':        'Healthcare / MedTech',
  // Revenue-overflow companies that land in Under $1B
  'peloton interactive':                       'Manufacturing',
  'lozier corporation':                        'Manufacturing',
  'trimedx':                                   'Healthcare / MedTech',
  'solar turbines':                            'Manufacturing',
  'parker lord':                               'Manufacturing',
  'adentra group':                             'Manufacturing',
  'pratt industries':                          'Manufacturing',
  'wabtec corporation':                        'Manufacturing',
  'coorstek, inc.':                            'Manufacturing',
};

// Sub-categories for Manufacturing tab companies
const MFG_CATEGORIES: Record<string, string> = {
  // Automotive & Mobility
  'general motors':                   'Automotive & Mobility',
  'tesla, inc.':                      'Automotive & Mobility',
  'nissan motor corporation':         'Automotive & Mobility',
  'daimler truck holding':            'Automotive & Mobility',
  'volkswagen of america, inc':       'Automotive & Mobility',
  'american honda motor co., inc.':   'Automotive & Mobility',
  'adient':                           'Automotive & Mobility',
  'dana limited':                     'Automotive & Mobility',
  'mahle gmbh':                       'Automotive & Mobility',
  'clarios':                          'Automotive & Mobility',
  'inteva products':                  'Automotive & Mobility',
  'maxxis international':             'Automotive & Mobility',
  'goodyear tire & rubber':           'Automotive & Mobility',
  'cnh industrial':                   'Automotive & Mobility',
  'embraco':                          'Automotive & Mobility',
  'hutchinson industries, inc':       'Automotive & Mobility',
  // Electronics, Electrical & Technology
  'apple inc.':                       'Electronics, Electrical & Technology',
  'foxconn':                          'Electronics, Electrical & Technology',
  'panasonic':                        'Electronics, Electrical & Technology',
  'honeywell':                        'Electronics, Electrical & Technology',
  'general electric':                 'Electronics, Electrical & Technology',
  'eaton':                            'Electronics, Electrical & Technology',
  'samsung':                          'Electronics, Electrical & Technology',
  'motorola mobility llc':            'Electronics, Electrical & Technology',
  'superior essex':                   'Electronics, Electrical & Technology',
  't3 automation':                    'Electronics, Electrical & Technology',
  'julian electric inc.':             'Electronics, Electrical & Technology',
  'acuity brands, inc':               'Electronics, Electrical & Technology',
  'signify':                          'Electronics, Electrical & Technology',
  'sensata technologies, inc':        'Electronics, Electrical & Technology',
  'nidec':                            'Electronics, Electrical & Technology',
  'kuka':                             'Electronics, Electrical & Technology',
  'wavetronix':                       'Electronics, Electrical & Technology',
  'coorsTek, inc.':                   'Electronics, Electrical & Technology',
  // Industrial Machinery & Equipment
  'johnson controls':                 'Industrial Machinery & Equipment',
  'heatcraft worldwide refrigeration':'Industrial Machinery & Equipment',
  'stanley black & decker':           'Industrial Machinery & Equipment',
  'kress corporation':                'Industrial Machinery & Equipment',
  'agrinautics, inc.':                'Industrial Machinery & Equipment',
  'metso':                            'Industrial Machinery & Equipment',
  'lennox international inc':         'Industrial Machinery & Equipment',
  'konecranes':                       'Industrial Machinery & Equipment',
  'donaldson company, inc':           'Industrial Machinery & Equipment',
  'solar turbines':                   'Industrial Machinery & Equipment',
  'nordson':                          'Industrial Machinery & Equipment',
  'regal rexnord corporation':        'Industrial Machinery & Equipment',
  'oregon tool, inc':                 'Industrial Machinery & Equipment',
  'thermax limited':                  'Industrial Machinery & Equipment',
  'hillenbrand, inc':                 'Industrial Machinery & Equipment',
  'applied industrial technologies, inc.': 'Industrial Machinery & Equipment',
  'micropulse':                       'Industrial Machinery & Equipment',
  // Chemical & Specialty Chemical
  'bp p.l.c.':                        'Chemical & Specialty Chemical',
  'akzo nobel':                       'Chemical & Specialty Chemical',
  'the lebermuth company':            'Chemical & Specialty Chemical',
  'chevron phillips chemical company':'Chemical & Specialty Chemical',
  'huntsman international llc':       'Chemical & Specialty Chemical',
  'axalta':                           'Chemical & Specialty Chemical',
  'dow':                              'Chemical & Specialty Chemical',
  'the lubrizol corporation':         'Chemical & Specialty Chemical',
  'stepan company':                   'Chemical & Specialty Chemical',
  'wacker chemical corporation usa':  'Chemical & Specialty Chemical',
  'element solutions inc':            'Chemical & Specialty Chemical',
  'sea-land chemical company':        'Chemical & Specialty Chemical',
  // Packaging, Paper & Printing
  'international paper':              'Packaging, Paper & Printing',
  'crown holdings, inc':              'Packaging, Paper & Printing',
  'amcor':                            'Packaging, Paper & Printing',
  'avery dennison corporation':       'Packaging, Paper & Printing',
  'tetra pak':                        'Packaging, Paper & Printing',
  'domtar':                           'Packaging, Paper & Printing',
  'sun chemical':                     'Packaging, Paper & Printing',
  'wendel printing':                  'Packaging, Paper & Printing',
  'coloring book solutions':          'Packaging, Paper & Printing',
  // Building Materials, Construction & Industrial Materials
  'the sherwin-williams company':     'Building Materials & Construction',
  'holcim':                           'Building Materials & Construction',
  'ufp industries, inc':              'Building Materials & Construction',
  'clayton homes':                    'Building Materials & Construction',
  's.h. chooi fasteners':             'Building Materials & Construction',
  'superior essex':                   'Building Materials & Construction',
  // Food & Beverage
  'ab inbev':                         'Food & Beverage',
  'mccormick fona':                   'Food & Beverage',
  // Consumer Products & Appliances
  'whirlpool':                        'Consumer Products & Appliances',
  'ge appliances':                    'Consumer Products & Appliances',
};

const HEALTHCARE_CATEGORIES: Record<string, string> = {
  // Hospitals & Health Systems
  'adventhealth':                                        'Hospitals & Health Systems',
  'piedmont':                                            'Hospitals & Health Systems',
  'ssm health':                                          'Hospitals & Health Systems',
  'commonspirit':                                        'Hospitals & Health Systems',
  'advocate health care':                                'Hospitals & Health Systems',
  'ochsner health':                                      'Hospitals & Health Systems',
  'memorial hermann':                                    'Hospitals & Health Systems',
  'bon secours mercy':                                   'Hospitals & Health Systems',
  'carilion clinic':                                     'Hospitals & Health Systems',
  'henry ford health':                                   'Hospitals & Health Systems',
  'tenet healthcare':                                    'Hospitals & Health Systems',
  'lifepoint health':                                    'Hospitals & Health Systems',
  'hca healthcare':                                      'Hospitals & Health Systems',
  'ascension':                                           'Hospitals & Health Systems',
  'providence':                                          'Hospitals & Health Systems',
  'sutter health':                                       'Hospitals & Health Systems',
  'banner health':                                       'Hospitals & Health Systems',
  'davita inc':                                          'Hospitals & Health Systems',
  'community health systems':                            'Hospitals & Health Systems',
  'johns hopkins medicine':                              'Hospitals & Health Systems',
  'newyork-presbyterian hospital':                       'Hospitals & Health Systems',
  'christus health':                                     'Hospitals & Health Systems',
  'hackensack meridian health':                          'Hospitals & Health Systems',
  'vanderbilt university medical center':                'Hospitals & Health Systems',
  'md anderson cancer center':                           'Hospitals & Health Systems',
  'northwestern medicine':                               'Hospitals & Health Systems',
  'encompass health corporation':                        'Hospitals & Health Systems',
  'endeavor health':                                     'Hospitals & Health Systems',
  'baptist health':                                      'Hospitals & Health Systems',
  'carle health':                                        'Hospitals & Health Systems',
  'texas children\'s hospital':                          'Hospitals & Health Systems',
  'yale new haven hospital':                             'Hospitals & Health Systems',
  'froedtert health':                                    'Hospitals & Health Systems',
  'oak street health':                                   'Hospitals & Health Systems',
  'brown university health':                             'Hospitals & Health Systems',
  'franciscan missionaries of our lady health system':   'Hospitals & Health Systems',
  'catholic health':                                     'Hospitals & Health Systems',
  'christianacare':                                      'Hospitals & Health Systems',
  'cone health':                                         'Hospitals & Health Systems',
  'jackson health system':                               'Hospitals & Health Systems',
  'sca health':                                          'Hospitals & Health Systems',
  'children\'s healthcare of atlanta':                   'Hospitals & Health Systems',
  'university health':                                   'Hospitals & Health Systems',
  'tower health':                                        'Hospitals & Health Systems',
  'advent health medical group':                         'Hospitals & Health Systems',
  'children\'s hospital colorado':                       'Hospitals & Health Systems',
  'hca midwest health':                                  'Hospitals & Health Systems',
  'moffitt cancer center':                               'Hospitals & Health Systems',
  'children\'s minnesota':                               'Hospitals & Health Systems',
  'atlanticare':                                         'Hospitals & Health Systems',
  'bronson healthcare':                                  'Hospitals & Health Systems',
  'sunnybrook':                                          'Hospitals & Health Systems',
  // Medical Devices & Equipment
  'bd (becton dickinson)':                               'Medical Devices & Equipment',
  'baxter':                                              'Medical Devices & Equipment',
  'zimmer biomet':                                       'Medical Devices & Equipment',
  'endologix llc':                                       'Medical Devices & Equipment',
  'sciex':                                               'Medical Devices & Equipment',
  'aed essentials':                                      'Medical Devices & Equipment',
  'trimedx':                                             'Medical Devices & Equipment',
  'medtronic':                                           'Medical Devices & Equipment',
  'stryker':                                             'Medical Devices & Equipment',
  'fresenius medical care':                              'Medical Devices & Equipment',
  'edwards lifesciences corporation':                    'Medical Devices & Equipment',
  'hologic':                                             'Medical Devices & Equipment',
  'icu medical':                                         'Medical Devices & Equipment',
  'bracco':                                              'Medical Devices & Equipment',
  'teleflex':                                            'Medical Devices & Equipment',
  'natera':                                              'Medical Devices & Equipment',
  'siemens healthineers':                                'Medical Devices & Equipment',
  // Pharma & Life Sciences
  'abbvie inc':                                          'Pharma & Life Sciences',
  'pfizer inc':                                          'Pharma & Life Sciences',
  'bristol myers squibb':                                'Pharma & Life Sciences',
  'sanofi':                                              'Pharma & Life Sciences',
  'abbott':                                              'Pharma & Life Sciences',
  'boehringer ingelheim international gmbh':             'Pharma & Life Sciences',
  'csl':                                                 'Pharma & Life Sciences',
  'icon plc':                                            'Pharma & Life Sciences',
  'dr. reddy\'s laboratories':                           'Pharma & Life Sciences',
  'parexel international':                               'Pharma & Life Sciences',
  'radiology partners':                                  'Pharma & Life Sciences',
  'endo international plc':                              'Pharma & Life Sciences',
  'jubilant':                                            'Pharma & Life Sciences',
  'biopharmaceutical':                                   'Pharma & Life Sciences',
  // Health Insurance & Benefits
  'unitedhealth group':                                  'Health Insurance & Benefits',
  'cvs health':                                          'Health Insurance & Benefits',
  'united healthcare services, inc.':                    'Health Insurance & Benefits',
  'optum':                                               'Health Insurance & Benefits',
  'elevance health':                                     'Health Insurance & Benefits',
  'walgreen co':                                         'Health Insurance & Benefits',
  // Healthcare IT & Services
  'onco360 oncology pharmacy':                           'Healthcare IT & Services',
  'biopharmaceutical':                                   'Healthcare IT & Services',
};

const CPG_CATEGORIES: Record<string, string> = {
  'ab inbev':       'Food & Beverage',
  'mccormick fona': 'Food & Beverage',
};

// Map industry tab id → human-readable label for "All Companies" category column
const TAB_LABELS: Record<string, string> = {
  customers: 'Customers & Partners',
  defense: 'Defense',
  datacenter: 'Data Center',
  manufacturing: 'Manufacturing',
  healthcare: 'Healthcare / MedTech',
  cpg: 'CPG',
  under1b: 'Under $1B',
};

// Specific industry per company (falls back to MFG/HEALTHCARE/CPG/UNDER1B maps below)
const INDUSTRY_OVERRIDES: Record<string, string> = {
  'caterpillar':                                 'Industrial Machinery & Equipment',
  'cummins inc.':                                'Industrial Machinery & Equipment',
  'pointcore':                                   'Industrial Machinery & Equipment',
  'rockwell automation':                         'Industrial Machinery & Equipment',
  'john deere':                                  'Industrial Machinery & Equipment',
  '3m':                                          'Industrial Machinery & Equipment',
  'parker hannifin':                             'Industrial Machinery & Equipment',
  'ge healthcare':                               'Medical Devices & Equipment',
  'steris':                                      'Medical Devices & Equipment',
  'boston scientific corporation':               'Medical Devices & Equipment',
  'osf healthcare system':                       'Hospitals & Health Systems',
  "children's minnesota":                       'Hospitals & Health Systems',
  "children's healthcare of atlanta":           'Hospitals & Health Systems',
  "children's hospital colorado":               'Hospitals & Health Systems',
  "texas children's hospital":                  'Hospitals & Health Systems',
  'ohiohealth':                                  'Hospitals & Health Systems',
  'kaiser permanente':                           'Hospitals & Health Systems',
  'lifebridge health':                           'Hospitals & Health Systems',
  'northshore university healthsystem':          'Hospitals & Health Systems',
  "st. luke's university health network":       'Hospitals & Health Systems',
  'park nicollet health services':               'Hospitals & Health Systems',
  'mayo clinic':                                 'Hospitals & Health Systems',
  'ucla health':                                 'Hospitals & Health Systems',
  'oshkosh':                                     'Automotive & Mobility',
  'the wheel group':                             'Automotive & Mobility',
  'ford motor company':                          'Automotive & Mobility',
  'bridgestone americas inc.':                   'Automotive & Mobility',
  'steelscape':                                  'Building Materials & Construction',
  'oshkosh defense':                             'Aerospace & Defense',
  'boeing':                                      'Aerospace & Defense',
  'collins aerospace':                           'Aerospace & Defense',
  'general dynamics mission systems, inc.':      'Aerospace & Defense',
  'moog inc':                                    'Aerospace & Defense',
  'lockheed martin':                             'Aerospace & Defense',
  'kbr inc.':                                    'Aerospace & Defense',
  'y-12 national security complex':              'Aerospace & Defense',
  'l3harris geospatial':                         'Aerospace & Defense',
  'intel corporation':                           'Semiconductors',
  'lam research corporation':                    'Semiconductors',
  'nvidia corporation':                          'Semiconductors',
  'tsmc':                                        'Semiconductors',
  'stmicroelectronics':                          'Semiconductors',
  'teradyne inc':                                'Semiconductors',
  'texas instruments':                           'Semiconductors',
  'panduit':                                     'Electronics, Electrical & Technology',
  'trimble inc':                                 'Electronics, Electrical & Technology',
  'vishay intertechnology':                      'Electronics, Electrical & Technology',
  'first solar':                                 'Electronics, Electrical & Technology',
  'zeiss industrial quality solutions':          'Electronics, Electrical & Technology',
  'hexagon ab':                                  'Electronics, Electrical & Technology',
  'murata manufacturing':                        'Electronics, Electrical & Technology',
  'resideo technologies inc':                    'Electronics, Electrical & Technology',
  'cargill':                                     'Food & Beverage',
  'ferrero asia limited':                        'Food & Beverage',
  'general mills inc':                           'Food & Beverage',
  'mars':                                        'Food & Beverage',
  'nestle':                                      'Food & Beverage',
  'pepsico':                                     'Food & Beverage',
  'rich products corporation':                   'Food & Beverage',
  'flowers foods':                               'Food & Beverage',
  'ben e. keith foods':                          'Food & Beverage',
  'adm':                                         'Food & Beverage',
  'sysco corporation':                           'Food & Beverage',
  'r.j. reynolds tobacco company':               'Tobacco',
  'canadian tire corporation':                   'Retail',
  "kohl's":                                     'Retail',
  "lowe's":                                     'Retail',
  "macy's":                                     'Retail',
  "macy's, inc":                                'Retail',
  'petsmart':                                    'Retail',
  'staples':                                     'Retail',
  'target brands, inc':                          'Retail',
  'the tjx companies, inc':                      'Retail',
  'wayfair llc':                                 'Retail',
  'ulta beauty':                                 'Retail',
  'nordstrom':                                   'Retail',
  'home depot':                                  'Retail',
  "bj's wholesale club, inc":                   'Retail',
  'walmart':                                     'Retail',
  'boot barn':                                   'Retail',
  'dollar general corporation':                  'Retail',
  "sam's club":                                 'Retail',
  'h-e-b':                                       'Retail & Grocery',
  'southeastern grocers':                        'Retail & Grocery',
  'colgate-palmolive company':                   'Personal Care & Household',
  'kenvue':                                      'Personal Care & Household',
  'procter & gamble':                            'Personal Care & Household',
  'reckitt benckiser group plc':                 'Personal Care & Household',
  'unilever':                                    'Personal Care & Household',
  'estee lauder companies':                      'Personal Care & Beauty',
  'the avon company':                            'Personal Care & Beauty',
  'coty inc':                                    'Personal Care & Beauty',
  'crocs':                                       'Apparel & Footwear',
  'under armour':                                'Apparel & Footwear',
  'vf':                                          'Apparel & Footwear',
  'converse':                                    'Apparel & Footwear',
  'kellwood company':                            'Apparel & Footwear',
  'coach':                                       'Apparel & Accessories',
  'tiffany & co.':                               'Apparel & Accessories',
  'tory burch':                                  'Apparel & Accessories',
  'amerigas propane, inc.':                      'Energy & Utilities',
  'taylor corporation':                          'Packaging, Paper & Printing',
  'pactiv evergreen inc.':                       'Packaging, Paper & Printing',
  'fxi':                                         'Consumer Products & Appliances',
  'mattel':                                      'Consumer Products & Appliances',
  "dr. reddy's laboratories":                   'Pharma & Life Sciences',
  'merck & co., inc':                            'Pharma & Life Sciences',
  'takeda':                                      'Pharma & Life Sciences',
  'aspen dental management':                     'Healthcare IT & Services',
  'labcorp':                                     'Healthcare IT & Services',
  'wipro':                                       'IT Services',
};

function industryFor(name: string): string {
  const k = name.toLowerCase();
  return INDUSTRY_OVERRIDES[k] || MFG_CATEGORIES[k] || HEALTHCARE_CATEGORIES[k] || CPG_CATEGORIES[k] || UNDER1B_CATEGORIES[k] || '';
}

const API_URL = import.meta.env.PROD ? '' : ((import.meta.env.VITE_API_URL as string) || 'http://localhost:5001');

function revenueInBillions(cleaned: string): number {
  if (!cleaned) return Infinity; // unknown — don't filter out
  const n = parseFloat(cleaned.replace(/[^0-9.]/g, ''));
  return isNaN(n) ? Infinity : n;
}

// Clean revenue: strip ranges, ensure $X.XB format
function cleanRevenue(raw: string): string {
  if (!raw) return '';
  let s = raw.trim().replace(/^[~≈]/g, '').trim();
  // Take only first value if range (e.g. "$41.9B – $43.5B" → "$41.9B")
  s = s.split(/\s*[–\-]\s*\$[\d]/)[0].trim();
  // Ensure $ prefix
  if (s && !s.startsWith('$')) s = '$' + s;
  // Remove spaces: "$ 0.9 B" → "$0.9B"
  s = s.replace(/\$\s+/, '$').replace(/\s*B$/i, '');
  return s;
}

// Classify a company/domain into a tab
const CUSTOMER_DOMAINS = new Set(['caterpillar.com','cummins.com','gehealthcare.com','oshkoshcorp.com','defense.oshkoshcorp.com','osfhealthcare.org','steelscape.com','pointcore.com','thewheelgroup.com']);
const DEFENSE_DOMAINS = new Set(['boeing.com','gdmissionsystems.com','collinsaerospace.com','lockheedmartin.com','raytheon.com','northropgrumman.com','l3harris.com','baesystems.com','draper.com','zistos.com','tlgaerospace.com','gdls.com','textron.com','lmco.com']);
const DEFENSE_KW = ['defense','aerospace','military','naval','weapons','armament'];
const DATACENTER_DOMAINS = new Set(['nvidia.com','intel.com','amd.com','tsmc.com','st.com','teradyne.com','lamresearch.com','appliedmaterials.com','broadcom.com','qualcomm.com','micron.com']);
const DATACENTER_KW = ['semiconductor','microelectronics','data center','datacenter'];
const HEALTH_KW = ['health','medical','hospital','clinic','care','pharma','biotech','therapeutics','dental','vision','orthopedic','surgical','diagnostics','radiology','oncology','hospice','rehabilitation','nursing','physician','medicines','drug'];
const CPG_KW = ['food','beverage','grocery','retail','beauty','cosmetic','household','cleaning','snack','tobacco','apparel','clothing','fashion','shoe','footwear'];

function classifyDomain(name: string, domain: string): TabId {
  const d = domain.toLowerCase(), n = name.toLowerCase();
  if (CUSTOMER_DOMAINS.has(d)) return 'customers';
  if (DEFENSE_DOMAINS.has(d) || DEFENSE_KW.some(k => n.includes(k))) return 'defense';
  if (DATACENTER_DOMAINS.has(d) || DATACENTER_KW.some(k => n.includes(k))) return 'datacenter';
  if (HEALTH_KW.some(k => n.includes(k) || d.includes(k))) return 'healthcare';
  if (CPG_KW.some(k => n.includes(k))) return 'cpg';
  return 'manufacturing';
}

// Strip credentials/suffixes from names for dedup (e.g. "John Smith, CPA" → "john smith")
function contactNameKey(n: string): string {
  return n.toLowerCase()
    .replace(/,?\s*(cpa|ctp|mba|md|ms|phd|pe|pmp|jr|sr|ii|iii|iv|cfa|facr|jd|ctp|mpa)\b.*/i, '')
    .replace(/[^a-z0-9 ]/g, '')
    .replace(/\s+/g, ' ').trim();
}

// Typos in contact names from SharePoint source data
// Keys must be in contactNameKey() format (lowercased, punctuation stripped)
const EXCLUDED_CONTACT_COMPANIES = new Set([
  'accenture', 'barclays', 'charles schwab', 'deloitte', 'merrill lynch',
  'northwestern mutual', 'wells fargo advisors', 'ameriprise financial services, inc.',
  'qlik', 'sap', 'pendo.io', 'paylocity', 'insperity', 'sedgwick', 'trinet',
  'transplace', 'fedex logistics', 'echo global logistics', 'norfolk southern railroad',
  'tadanow', 'tada now', 'stealth startup', '13 on your side',
  'tpg', 'wisdomtree asset management', 'xfinity', 'uniti group inc.',
  // Schools & government
  'baltimore city public schools', 'greenville county schools', 'frisco isd',
  'richland school district one', 'arizona state university',
  'california state assembly', 'city of fontana',
  'office of maricopa county school superintendent steve watson',
  'u.s. department of veterans affairs', 'va tennessee valley healthcare system',
  // Nonprofits & associations
  'ms society', 'the tb alliance', 'oakland livingston human service agency',
  'united policyholders (up)', 'u.s. energy foundation', 'the virginia bar association',
  'wtvp pbs',
  // Small financial & PE
  'union square advisors', 'frisch financial group, inc.', 'first analysis',
  'plexus financial services, llc', 'eam (equality asset management)',
  'invictus growth partners', 'denali growth partners', 'plymouth growth',
  'wingman growth partners', 'tsg wealth management', 'turn/river capital',
  'northwest bank', 'fhlb pittsburgh', 'granite insurance brokers',
  'central bank of the bahamas',
  // Small agencies, consulting & media
  'mcallister & quinn', 'metric creative', 'studio v design', 'hks, inc.',
  'improving', 'independent consultant', 'quadrant planning', 'c&s companies',
  'clinch', 'emergence software', 'pricebook digital', 'posted social',
  'pylon', 'xlr8 ai', 'xodus international group', 'skv group, llc',
  '160over90', 'secretly group', 'abingdon press', 'rampart america',
  // Small real estate & other
  'mid-america real estate', 'continental properties', 'daniel communities',
  'fitness u', 'hutson, inc.', 'j.t. blankinship, inc.',
  'pearl engineering corporation', 'pearl technology', 'geerpres',
  'supreme machined products', 'insulectro', 'faac parking solutions',
  'ambius', 'agewave solutions, inc.', 'a&m biomedical inc.',
  'nguyen\'s bookkeeping & income tax services', 'genex services, inc.',
  'schnellecke logistics usa', 'loft',
]);

const CONTACT_NAME_FIXES: Record<string, string> = {
  'john essen':    'John Bessen',
  'gariel grimes': 'Gabriel Grimes',
  'gabriel g':     'Gabriel Grimes',
};

// Typos in contact titles from SharePoint source data
const CONTACT_TITLE_FIXES: Record<string, string> = {
  'senior uyer':                                    'Senior Buyer',
  'senior expert - environmental sustainaility':    'Senior Expert - Environmental Sustainability',
};

const RELEVANT_TITLE_KW = [
  'vp', 'vice president', 'president', 'director', 'manager', 'chief',
  'founder', 'owner', 'head of', 'partner', 'principal', 'executive',
  'ceo', 'cfo', 'cto', 'coo', 'cio', 'cmo', 'managing',
  'general manager', 'superintendent', 'buyer', 'analyst',
  'consultant', 'specialist', 'coordinator', 'lead', 'leader', 'strategist',
  'architect', 'scientist', 'researcher', 'planner', 'advisor', 'expert',
  'officer', 'representative', 'account', 'procurement', 'supply chain',
  'operations', 'product', 'project', 'program', 'business', 'commercial',
];

// Roles that are clearly not decision-makers or relevant contacts for TADA.
// Checked before RELEVANT_TITLE_KW, so these win even if a title also contains
// a relevant word (e.g. "Neurology Account Manager" still contains "manager").
// Per Prashant: trim these out; list will grow over time as more show up.
const IRRELEVANT_TITLE_KW = [
  'technician', 'tech ', 'floor tech', 'nurse', 'rn ', 'staff nurse',
  'paint ', 'janitor', 'custodian', 'security guard', 'receptionist',
  'cashier', 'clerk', 'driver', 'delivery', 'assembler', 'operator',
  'machine operator', 'laborer', 'forklift', 'housekeeper',
  'engineer', 'corporate audit', 'records examiner', 'on-site specialist',
  'on site specialist', 'onsite specialist', 'neurology account manager',
];

function isRelevantContact(title: string): boolean {
  if (!title?.trim()) return false;
  const t = title.toLowerCase();
  if (t.includes('@')) return false;
  if (IRRELEVANT_TITLE_KW.some(w => t.includes(w))) return false;
  return RELEVANT_TITLE_KW.some(w => t.includes(w));
}

function domainFromUrl(url: string): string {
  try { return new URL(url.startsWith('http') ? url : `https://${url}`).hostname.replace(/^www\./, '').toLowerCase(); }
  catch { return url.toLowerCase().replace(/^www\./, ''); }
}

function parseIndividuals(text: string): Individual[] {
  const lines = text.trim().split('\n');
  return lines.slice(1).flatMap(line => {
    const fields: string[] = []; let cur = '', inQ = false;
    for (const ch of line) {
      if (ch === '"') inQ = !inQ;
      else if (ch === ',' && !inQ) { fields.push(cur); cur = ''; }
      else cur += ch;
    }
    fields.push(cur);
    if (fields.length < 11) return [];
    return [{ firstName: fields[0].trim(), lastName: fields[1].trim(), email: fields[2].trim(),
      company: fields[3].trim(), title: fields[4].trim(), website: fields[5].trim(),
      lastSeenAt: fields[6].trim(), pageViews: parseInt(fields[7]) || 0, linkedin: fields[10].trim() }];
  });
}

type FilterOp = 'gt' | 'lt' | 'between';
type FilterableCol = 'revenue' | 'users' | 'sessions' | 'views';
interface ColumnFilterState { op: FilterOp; value: string; value2: string; }

function getColumnValue(c: any, col: FilterableCol): number {
  if (col === 'revenue') return revenueInBillions(cleanRevenue(c.revenue || ''));
  return c[col] ?? 0;
}

function passesColumnFilter(value: number, f: ColumnFilterState | undefined): boolean {
  if (!f) return true;
  const v1 = parseFloat(f.value);
  const v2 = parseFloat(f.value2);
  if (f.op === 'gt') return isNaN(v1) ? true : value > v1;
  if (f.op === 'lt') return isNaN(v1) ? true : value < v1;
  // between
  const lo = isNaN(v1) ? -Infinity : v1;
  const hi = isNaN(v2) ? Infinity : v2;
  if (lo === -Infinity && hi === Infinity) return true;
  return value >= lo && value <= hi;
}

// Small "funnel" popover for numeric column filtering (>, <, between). Self-contained:
// manages its own open/edit state, only reports committed filters up via onChange.
function ColumnFilterPopover({ label, filter, onChange }: {
  label: string;
  filter?: ColumnFilterState;
  onChange: (f: ColumnFilterState | undefined) => void;
}) {
  const [open, setOpen] = useState(false);
  const [op, setOp] = useState<FilterOp>(filter?.op ?? 'gt');
  const [value, setValue] = useState(filter?.value ?? '');
  const [value2, setValue2] = useState(filter?.value2 ?? '');

  const openPanel = () => {
    setOp(filter?.op ?? 'gt');
    setValue(filter?.value ?? '');
    setValue2(filter?.value2 ?? '');
    setOpen(o => !o);
  };
  const apply = () => {
    if (!value.trim() && !value2.trim()) { onChange(undefined); setOpen(false); return; }
    onChange({ op, value, value2 });
    setOpen(false);
  };
  const clear = () => {
    setOp('gt'); setValue(''); setValue2('');
    onChange(undefined);
    setOpen(false);
  };

  return (
    <span className="col-filter">
      <button type="button" className={`col-filter-btn${filter ? ' active' : ''}`}
        onClick={openPanel} aria-label={`Filter ${label}`}>▾</button>
      {open && (
        <>
          <div className="col-filter-backdrop" onClick={() => setOpen(false)} />
          <div className="col-filter-panel" onClick={e => e.stopPropagation()}>
            <div className="col-filter-ops">
              <button type="button" className={op === 'gt' ? 'active' : ''} onClick={() => setOp('gt')}>&gt;</button>
              <button type="button" className={op === 'lt' ? 'active' : ''} onClick={() => setOp('lt')}>&lt;</button>
              <button type="button" className={op === 'between' ? 'active' : ''} onClick={() => setOp('between')}>Between</button>
            </div>
            {op === 'between' ? (
              <div className="col-filter-inputs">
                <input type="number" placeholder="Min" value={value} onChange={e => setValue(e.target.value)} />
                <input type="number" placeholder="Max" value={value2} onChange={e => setValue2(e.target.value)} />
              </div>
            ) : (
              <div className="col-filter-inputs">
                <input type="number" placeholder="Value" value={value} onChange={e => setValue(e.target.value)} autoFocus />
              </div>
            )}
            <div className="col-filter-actions">
              <button type="button" className="col-filter-clear" onClick={clear}>Clear</button>
              <button type="button" className="col-filter-apply" onClick={apply}>Apply</button>
            </div>
          </div>
        </>
      )}
    </span>
  );
}

export default function Dashboard() {
  const [allData,       setAllData]       = useState<Record<string, Company[]>>({});
  const [individuals,   setIndividuals]   = useState<Individual[]>([]);
  // industry + revenue range for contact companies that are not in the dashboard tabs (from Artisan exports)
  const [contactInfo,   setContactInfo]   = useState<Record<string, { industry: string; revenue: string; small?: boolean }>>({});
  const [loading,       setLoading]       = useState(true);
  const [error,         setError]         = useState('');
  const [selectedMonth, setSelectedMonth] = useState<string>('all');
  const [activeTab,     setActiveTab]     = useState<TabId>('customers');
  const [viewMode,      setViewMode]      = useState<'companies' | 'contacts'>('companies');
  const [search,        setSearch]        = useState('');
  const [toast,         setToast]         = useState('');
  const [columnFilters, setColumnFilters] = useState<Partial<Record<FilterableCol, ColumnFilterState>>>({});

  const showToast = useCallback((msg: string) => {
    setToast(msg); setTimeout(() => setToast(''), 3000);
  }, []);

  useEffect(() => {
    Promise.all([
      fetch(`${API_URL}/api/visitors`).then(r => r.json()),
      fetch('/data/individuals-all.csv').then(r => r.text()).then(parseIndividuals).catch(() => []),
      fetch('/data/contact-company-info.json').then(r => r.json()).catch(() => ({})),
    ]).then(([data, inds, info]) => {
      setAllData(data);
      setIndividuals(inds);
      setContactInfo(info);
      setLoading(false);
    }).catch(() => { setError('Failed to load data.'); setLoading(false); });
  }, []);

  // Deduplicate companies across sheets: if a company appears in multiple sheets,
  // keep it only in the highest-priority tab (CPG/Healthcare/Defense over Manufacturing)
  const SHEET_PRIORITY = [
    'Customers & Partners',
    'Defense Manufacturers - 1B+',
    'Data Center Mfg - 1B+',
    'Healthcare_MedTech - 1B+',
    'CPG - 1B+',
    'Manufacturing - 1B+',
    'Under $1B (250M-1B)',
  ];
  // Companies that appear in the wrong sheet in SharePoint — force them to the right tab
  const FORCE_TO_SHEET: Record<string, string> = {
    'endologix llc':                'Healthcare_MedTech - 1B+',
    'varsity spirit':               'CPG - 1B+',
    'stein mart, inc':              'CPG - 1B+',
    'aed essentials':               'Healthcare_MedTech - 1B+',
    'piedmont':                     'Healthcare_MedTech - 1B+',
    'ab inbev':                     'CPG - 1B+',
    'mccormick fona':               'CPG - 1B+',
    'lozier corporation':           'Under $1B (250M-1B)',
    'trimedx':                      'Under $1B (250M-1B)',
    'coorstek, inc.':               'Under $1B (250M-1B)',
    'heatcraft worldwide refrigeration': 'Under $1B (250M-1B)',
    'oregon tool, inc':             'Under $1B (250M-1B)',
    'parker hannifin':              'Defense Manufacturers - 1B+',
    'cargill':                      'Manufacturing - 1B+',
  };

  const dedupedData = useMemo(() => {
    const claimed = new Set<string>();
    const result: Record<string, Company[]> = {};
    for (const sheet of SHEET_PRIORITY) result[sheet] = [];

    // First pass: assign each company to its forced sheet (if any), else its natural sheet
    for (const sheet of SHEET_PRIORITY) {
      for (const c of (allData[sheet] ?? [])) {
        const key = normalizeName(c.name);
        if (claimed.has(key)) continue;
        claimed.add(key);
        const targetSheet = FORCE_TO_SHEET[c.name.toLowerCase()] ?? sheet;
        result[targetSheet].push(c);
      }
    }
    return result;
  }, [allData]);

  const activeSheet = TABS.find(t => t.id === activeTab)!.sheet;
  const sheetCompanies: Company[] = useMemo(() => {
    if (activeTab === 'all') {
      // Combine all sheets in priority order, tagging each company with its industry
      const seen = new Set<string>();
      const result: Company[] = [];
      for (const tab of TABS.filter(t => t.id !== 'all')) {
        for (const c of (dedupedData[tab.sheet] ?? [])) {
          const key = normalizeName(c.name);
          if (seen.has(key)) continue;
          seen.add(key);
          result.push({ ...c, category: TAB_LABELS[tab.id] ?? tab.label });
        }
      }
      return result;
    }
    return dedupedData[activeSheet] ?? [];
  }, [dedupedData, activeSheet, activeTab]);

  // Source rule: a company with employee/contact details in the selected period is Artisan,
  // a company with only its name and visit counts is Sales Intel
  const artisanCompanyNames = useMemo(() => {
    const set = new Set<string>();
    for (const p of individuals) {
      if (!p.company.trim() || p.company === '—') continue;
      if (selectedMonth === 'all' || artisanMonth(p.lastSeenAt) === selectedMonth) set.add(normalizeName(p.company));
    }
    if (selectedMonth === 'all') {
      for (const list of Object.values(dedupedData)) for (const c of list) if (c.contacts.length) set.add(normalizeName(c.name));
    }
    return set;
  }, [individuals, dedupedData, selectedMonth]);

  // Company view: sorted by users, sessions, views
  const addTotals = useCallback((c: Company) => {
    const source = artisanCompanyNames.has(normalizeName(c.name)) ? 'Artisan' : 'Sales Intel';
    const category = c.category || UNDER1B_CATEGORIES[c.name.toLowerCase()] || MFG_CATEGORIES[c.name.toLowerCase()] || CPG_CATEGORIES[c.name.toLowerCase()] || HEALTHCARE_CATEGORIES[c.name.toLowerCase()] || '';
    const industry = industryFor(c.name) || category;
    if (selectedMonth === 'all') {
      const t = Object.values(c.months).reduce(
        (a, m) => ({ users: a.users + m.users, sessions: a.sessions + m.sessions, views: a.views + m.views }),
        { users: 0, sessions: 0, views: 0 }
      );
      return { ...c, category, industry, source, revenue: cleanRevenue(c.revenue), ...t };
    }
    const m = c.months[selectedMonth] ?? { users: 0, sessions: 0, views: 0 };
    return { ...c, category, industry, source, revenue: cleanRevenue(c.revenue), ...m };
  }, [selectedMonth, artisanCompanyNames]);

  const companiesWithTotals = useMemo(() => {
    let base: Company[];
    if (activeTab === 'all') {
      base = sheetCompanies; // already merged + deduped in sheetCompanies memo
    } else if (activeTab === 'under1b') {
      // Include the under1b sheet + overflow from other sheets where revenue < $1B
      const under1bNames = new Set((dedupedData['Under $1B (250M-1B)'] ?? []).map(c => c.name.toLowerCase()));
      const overflow: Company[] = [];
      for (const tab of TABS) {
        if (tab.id === 'under1b' || tab.id === 'customers') continue;
        for (const c of (dedupedData[tab.sheet] ?? [])) {
          const rev = revenueInBillions(cleanRevenue(c.revenue));
          if (rev < 1 && !under1bNames.has(c.name.toLowerCase())) overflow.push(c);
        }
      }
      base = [...sheetCompanies, ...overflow];
    } else {
      // Exclude companies with known revenue < $1B (but never filter Customers & Partners)
      base = activeTab === 'customers'
        ? sheetCompanies
        : sheetCompanies.filter(c => revenueInBillions(cleanRevenue(c.revenue)) >= 1);
    }

    let result = base
      .filter(c => activeTab === 'customers' || c.category === 'Customers & Partners' || revenueInBillions(cleanRevenue(c.revenue)) >= 0.25)
      .map(addTotals)
      .filter(c => selectedMonth === 'all' || (c as any).sessions > 0 || (c as any).users > 0);

    // For a specific month, add companies that appear in Artisan contacts but not yet in the list
    if (selectedMonth !== 'all') {
      const resultNames = new Set(result.map(c => normalizeName(c.name)));

      // Build all-sheets company lookup for tab/revenue info
      const allCompanyInfo = new Map<string, Company & { sheet: string }>();
      for (const tab of TABS.filter(t => t.id !== 'all')) {
        for (const c of (dedupedData[tab.sheet] ?? [])) {
          const key = normalizeName(c.name);
          if (!allCompanyInfo.has(key)) allCompanyInfo.set(key, { ...c, sheet: tab.sheet });
        }
      }

      // Group Artisan contacts for the selected month by company
      const artisanByCompany = new Map<string, { name: string; users: number; views: number }>();
      for (const p of individuals) {
        if (!p.company.trim() || p.company === '—') continue;
        if (EXCLUDED_CONTACT_COMPANIES.has(p.company.toLowerCase())) continue;
        if (artisanMonth(p.lastSeenAt) !== selectedMonth) continue;
        const key = normalizeName(p.company);
        if (resultNames.has(key)) continue; // already in the list
        const existing = artisanByCompany.get(key);
        if (existing) { existing.users++; existing.views += p.pageViews || 1; }
        else artisanByCompany.set(key, { name: p.company, users: 1, views: p.pageViews || 1 });
      }

      for (const [key, { name, users, views }] of artisanByCompany) {
        const known = allCompanyInfo.get(key);
        if (!known) continue; // only add companies already in the dashboard
        const knownTabId = TABS.find(t => t.sheet === known.sheet)?.id ?? '';
        if (activeTab !== 'all' && knownTabId !== activeTab) continue; // wrong tab
        const category = known
          ? (TAB_LABELS[knownTabId] ?? '')
          : '';
        result.push(addTotals({
          name: known?.name ?? name,
          revenue: known?.revenue ?? '',
          months: { [selectedMonth]: { users, sessions: users, views } },
          contacts: [],
          category,
          source: 'Artisan',
        }));
      }
    }

    return result.sort((a, b) => {
      const au = (a as any).users ?? 0, bu = (b as any).users ?? 0;
      if (bu !== au) return bu - au;
      const asess = (a as any).sessions ?? 0, bsess = (b as any).sessions ?? 0;
      if (bsess !== asess) return bsess - asess;
      const av = (a as any).views ?? 0, bv = (b as any).views ?? 0;
      return bv - av;
    });
  }, [sheetCompanies, dedupedData, allData, individuals, selectedMonth, activeTab, addTotals]);

  const filtered = useMemo(() => {
    let list = companiesWithTotals;
    if (search) {
      const q = search.toLowerCase();
      list = list.filter(c =>
        c.name.toLowerCase().includes(q) || (c.category ?? '').toLowerCase().includes(q) || ((c as any).industry ?? '').toLowerCase().includes(q)
      );
    }
    const activeCols = (Object.keys(columnFilters) as FilterableCol[]).filter(k => columnFilters[k]);
    if (activeCols.length > 0) {
      list = list.filter(c => activeCols.every(col => passesColumnFilter(getColumnValue(c, col), columnFilters[col])));
    }
    return list;
  }, [companiesWithTotals, search, columnFilters]);

  // Contacts view: SharePoint contacts + Artisan individuals, classified to active tab
  // Only includes companies that had activity in the selected month
  const contactsForTab = (tabId: TabId) => {
    // Same company list the tab itself shows (All = merged, others = their own sheet)
    const sheetCos: Company[] = tabId === 'all'
      ? (() => {
          const seenCo = new Set<string>(); const out: Company[] = [];
          for (const t of TABS.filter(x => x.id !== 'all')) for (const c of (dedupedData[t.sheet] ?? [])) {
            const k = normalizeName(c.name); if (seenCo.has(k)) continue; seenCo.add(k); out.push(c);
          }
          return out;
        })()
      : (dedupedData[TABS.find(t => t.id === tabId)!.sheet] ?? []);
    // Build set of company names that were active in the selected month
    const activeCompanyNames = new Set<string>();
    // Build set of ALL companies in this tab (regardless of month activity)
    const tabCompanyNames = new Set<string>();
    for (const c of sheetCos) {
      tabCompanyNames.add(normalizeName(c.name));
      const active = selectedMonth === 'all'
        ? Object.keys(c.months).length > 0
        : !!(c.months[selectedMonth]?.users || c.months[selectedMonth]?.sessions);
      if (active) {
        activeCompanyNames.add(normalizeName(c.name));
      }
    }

    // company → industry + revenue, across every tab
    const companyLookup = new Map<string, { industry: string; revenue: string }>();
    for (const tab of TABS.filter(t => t.id !== 'all')) {
      for (const c of (dedupedData[tab.sheet] ?? [])) {
        const key = normalizeName(c.name);
        if (companyLookup.has(key)) continue;
        const lc = c.name.toLowerCase();
        const industry = industryFor(c.name) || c.category || TAB_LABELS[tab.id] || '';
        companyLookup.set(key, { industry, revenue: cleanRevenue(c.revenue) });
      }
    }
    const extra = (company: string) => {
      const k = normalizeName(company);
      return companyLookup.get(k) ?? contactInfo[k] ?? { industry: '', revenue: '' };
    };

    const contacts: { name: string; title: string; company: string; email: string; linkedin: string; pageViewed: string; source: string; visitDate: string; industry: string; revenue: string }[] = [];
    const seen = new Set<string>();

    // SharePoint contacts — only in All Time (no per-person visit dates available)
    if (selectedMonth === 'all') {
      for (const c of sheetCos) {
        for (const p of c.contacts) {
          const rawName = CONTACT_NAME_FIXES[contactNameKey(p.name)] ?? p.name;
          const rawTitle = CONTACT_TITLE_FIXES[p.title.toLowerCase()] ?? p.title;
          if (!isRelevantContact(rawTitle)) continue;
          if (!extra(c.name).revenue) continue;
          const key = contactNameKey(rawName);
          if (seen.has(key)) continue;
          seen.add(key);
          contacts.push({ ...p, name: rawName, title: rawTitle, pageViewed: String(p.pageViewed ?? ''), company: c.name, source: 'sharepoint', visitDate: '', ...extra(c.name) });
        }
      }
    }

    // All known company names across every tab (for routing unknown-company contacts to "All")
    const allKnownCompanyNames = new Set<string>();
    for (const companies of Object.values(allData)) {
      for (const c of companies) allKnownCompanyNames.add(normalizeName(c.name));
    }

    // Artisan individuals: filter by month, then route to the correct tab.
    // Known company → show only in that company's tab (or All Companies).
    // Unknown company → show only in "All Companies" tab.
    for (const p of individuals) {
      if (!p.company.trim() || p.company === '—') continue;
      if (p.company.toLowerCase() === 'tada') continue;
      if (EXCLUDED_CONTACT_COMPANIES.has(p.company.toLowerCase())) continue;
      // Companies outside the dashboard tabs: drop unidentified ones and anything under $250M
      const ck = normalizeName(p.company);
      if (!companyLookup.has(ck)) {
        const ci = contactInfo[ck];
        if (!ci || !ci.industry || ci.small) continue;
        const nums = (ci.revenue.match(/[\d.]+/g) ?? []).map(Number);
        if (nums.length && Math.max(...nums) < 0.25) continue;
      }
      if (!extra(p.company).revenue) continue; // no revenue on record → not shown
      if (selectedMonth !== 'all' && artisanMonth(p.lastSeenAt) !== selectedMonth) continue;
      if (tabId !== 'all') {
        const knownInThisTab = tabCompanyNames.has(normalizeName(p.company));
        const knownInAnyTab = allKnownCompanyNames.has(normalizeName(p.company));
        if (!knownInThisTab && knownInAnyTab) continue; // belongs to a different tab
        if (!knownInThisTab && !knownInAnyTab) continue; // unknown — only show in All Companies
      }
      if (!isRelevantContact(p.title)) continue;
      const rawFullName = `${p.firstName} ${p.lastName}`.trim();
      const fullName = CONTACT_NAME_FIXES[contactNameKey(rawFullName)] ?? rawFullName;
      if (seen.has(contactNameKey(fullName))) continue;
      seen.add(contactNameKey(fullName));
      contacts.push({
        name: fullName, title: p.title, company: p.company, email: p.email,
        linkedin: p.linkedin, pageViewed: String(p.pageViews || ''), source: 'artisan',
        visitDate: fmtVisitDate(p.lastSeenAt), ...extra(p.company),
      });
    }

    // Sort by company name so contacts from the same company are grouped together
    contacts.sort((a, b) => a.company.localeCompare(b.company));
    return contacts;
  };

  const tabContacts = useMemo(() => contactsForTab(activeTab), [sheetCompanies, allData, dedupedData, individuals, contactInfo, activeTab, selectedMonth]);

  const filteredContacts = useMemo(() => {
    if (!search) return tabContacts;
    const q = search.toLowerCase();
    return tabContacts.filter(p =>
      p.name.toLowerCase().includes(q) ||
      p.company.toLowerCase().includes(q) ||
      p.title.toLowerCase().includes(q)
    );
  }, [tabContacts, search]);

  const tabCounts = useMemo(() => {
    const counts = {} as Record<TabId, number>;
    // Pre-compute under1b overflow (companies in industry tabs with rev < $1B)
    const under1bNames = new Set((dedupedData['Under $1B (250M-1B)'] ?? []).map(c => c.name.toLowerCase()));
    const under1bOverflow: Company[] = [];
    for (const tab of TABS) {
      if (tab.id === 'under1b' || tab.id === 'customers' || tab.id === 'all') continue;
      for (const c of (dedupedData[tab.sheet] ?? [])) {
        const rev = revenueInBillions(cleanRevenue(c.revenue));
        if (rev < 1 && !under1bNames.has(c.name.toLowerCase())) under1bOverflow.push(c);
      }
    }
    for (const tab of TABS) {
      if (tab.id === 'all') continue;
      const minRev = tab.id === 'customers' ? 0 : tab.id === 'under1b' ? 0.25 : 1;
      const base = tab.id === 'under1b'
        ? [...(dedupedData[tab.sheet] ?? []), ...under1bOverflow]
        : (dedupedData[tab.sheet] ?? []);
      const companies = base.filter(
        c => revenueInBillions(cleanRevenue(c.revenue)) >= minRev
      );
      counts[tab.id] = selectedMonth === 'all'
        ? companies.length
        : companies.filter(c => {
            const m = c.months[selectedMonth];
            return m && (m.users > 0 || m.sessions > 0);
          }).length;
    }
    const seen = new Set<string>();
    let allCount = 0;
    for (const tab of TABS.filter(t => t.id !== 'all')) {
      for (const c of (dedupedData[tab.sheet] ?? [])) {
        const key = normalizeName(c.name);
        if (seen.has(key)) continue;
        seen.add(key);
        if (revenueInBillions(cleanRevenue(c.revenue)) < 0.25) continue;
        if (selectedMonth !== 'all') {
          const m = c.months[selectedMonth];
          if (!m || (m.users === 0 && m.sessions === 0)) continue;
        }
        allCount++;
      }
    }
    counts['all'] = allCount;
    return counts;
  }, [dedupedData, selectedMonth]);

  const currentMonthLabel = selectedMonth === 'all' ? 'All_Time' : selectedMonth.replace(' ', '_');
  const currentTabLabel   = TABS.find(t => t.id === activeTab)!.label;

  const exportTab = () => {
    const wb = XLSX.utils.book_new();
    if (viewMode === 'contacts') {
      if (!filteredContacts.length) return;
      const rows = filteredContacts.map(c => ({
        'Name': c.name, 'Title': c.title, 'Company': c.company, 'Source': 'Artisan',
        'Industry': c.industry, 'Revenue (Billions)': c.revenue, 'Visit Date': c.visitDate,
        'Email': c.email, 'LinkedIn': c.linkedin,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), currentTabLabel.substring(0, 31));
      XLSX.writeFile(wb, `TADA_Contacts_${currentMonthLabel}_${currentTabLabel}.xlsx`);
      showToast(`Exported ${rows.length} contact${rows.length === 1 ? '' : 's'}`);
    } else {
      if (!filtered.length) return;
      const rows = filtered.map(c => ({
        'Company Name': c.name, 'Source': (c as any).source, 'Industry': (c as any).industry, 'Revenue (Billions)': c.revenue,
        Users: (c as any).users, Sessions: (c as any).sessions, Views: (c as any).views,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), currentTabLabel.substring(0, 31));
      XLSX.writeFile(wb, `TADA_Visitors_${currentMonthLabel}_${currentTabLabel}.xlsx`);
      showToast(`Exported ${rows.length} ${rows.length === 1 ? 'company' : 'companies'}`);
    }
  };

  const exportAll = () => {
    try {
      const wb = XLSX.utils.book_new();
      let total = 0;
      if (viewMode === 'contacts') {
        // Same lists the screen shows for each tab (all filters applied)
        for (const tab of TABS) {
          const list = contactsForTab(tab.id);
          if (!list.length) continue;
          const rows = list.map(c => ({
            'Name': c.name, 'Title': c.title, 'Company': c.company, 'Source': 'Artisan',
            'Industry': c.industry, 'Revenue (Billions)': c.revenue, 'Visit Date': c.visitDate,
            'Email': c.email, 'LinkedIn': c.linkedin,
          }));
          const sheetName = tab.label.replace(/[:\\/?*[\]]/g, '-').substring(0, 31);
          XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), sheetName);
          total += rows.length;
        }
        if (!total) { showToast('No contacts to export'); return; }
        XLSX.writeFile(wb, `TADA_Contacts_${currentMonthLabel}_All.xlsx`);
        showToast(`Exported ${wb.SheetNames.length} sheet${wb.SheetNames.length === 1 ? '' : 's'} of contacts (one per tab)`);
      } else {
        for (const tab of TABS) {
          if (tab.id === 'all') continue;
          const companies = (dedupedData[tab.sheet] ?? [])
            .filter(c => tab.id === 'customers' || revenueInBillions(cleanRevenue(c.revenue)) >= 0.25)
            .map(addTotals);
          if (!companies.length) continue;
          const rows = companies.map(c => ({
            'Company Name': c.name,
            'Source': (c as any).source,
            'Industry': (c as any).industry,
            'Revenue (Billions)': c.revenue,
            Users: (c as any).users,
            Sessions: (c as any).sessions,
            Views: (c as any).views,
          }));
          const sheetName = tab.label.replace(/[:\\/?*[\]]/g, '-').substring(0, 31);
          XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), sheetName);
          total += rows.length;
        }
        if (!total) { showToast('No data to export — please wait for data to load'); return; }
        XLSX.writeFile(wb, `TADA_Visitors_${currentMonthLabel}_All.xlsx`);
        showToast(`Exported ${total} ${total === 1 ? 'company' : 'companies'} across all tabs`);
      }
    } catch (err) {
      console.error('Export All failed:', err);
      showToast(`Export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const showCategory = activeTab === 'under1b' || activeTab === 'all';
  const colSpan = showCategory ? 8 : 7;

  return (
    <div className="dashboard">
      {toast && <div className="toast">{toast}</div>}

      <header className="dashboard-header">
        <div className="header-left">
          <img src="/tada-logo.png" alt="TADA" className="tada-logo" />
          <h1>Website Visitors</h1>
        </div>
        <div className="header-right">
          <button className="btn btn-secondary" onClick={exportTab} disabled={!filtered.length}>↓ Export Tab</button>
          <button className="btn btn-secondary" onClick={exportAll} disabled={loading}>↓ Export All</button>
        </div>
      </header>

      <div className="month-bar">
        <button className={`month-btn${selectedMonth === 'all' ? ' month-btn-active' : ''}`} onClick={() => setSelectedMonth('all')}>All Time</button>
        {MONTH_KEYS.map(m => (
          <button key={m} className={`month-btn${selectedMonth === m ? ' month-btn-active' : ''}`} onClick={() => setSelectedMonth(m)}>{m}</button>
        ))}
      </div>

      <div className="tabs">
        {TABS.map(tab => (
          <button key={tab.id} className={`tab${activeTab === tab.id ? ' tab-active' : ''}`}
            onClick={() => { setActiveTab(tab.id); setSearch(''); setViewMode('companies'); }}>
            {tab.label}
          </button>
        ))}
      </div>

      <div className="view-toggle-bar">
        <div className="view-toggle">
          <button className={`toggle-btn${viewMode === 'companies' ? ' toggle-active' : ''}`} onClick={() => setViewMode('companies')}>Companies</button>
          <button className={`toggle-btn${viewMode === 'contacts'  ? ' toggle-active' : ''}`} onClick={() => setViewMode('contacts')}>Contacts</button>
        </div>
        <div className="filters-right">
          <input className="search-input"
            placeholder={viewMode === 'contacts' ? 'Search contacts…' : 'Search companies…'}
            value={search} onChange={e => setSearch(e.target.value)} />
          <span className="result-count">
            {viewMode === 'contacts'
              ? `${filteredContacts.length} ${filteredContacts.length === 1 ? 'contact' : 'contacts'}`
              : `${filtered.length} ${filtered.length === 1 ? 'company' : 'companies'}`}
          </span>
        </div>
      </div>

      {loading ? (
        <div className="loading">Loading visitor data…</div>
      ) : error ? (
        <div className="placeholder-state"><div className="placeholder-icon">⚠️</div><p>{error}</p></div>
      ) : viewMode === 'contacts' ? (
        <div className="table-wrapper">
          <table className="visitors-table">
            <thead>
              <tr>
                <th>Name</th><th>Title</th><th>Company</th><th>Source</th><th>Industry</th><th className="num-col">Revenue (B)</th><th>Visit Date</th><th>Email</th><th className="num-col">Page Views</th><th>LinkedIn</th>
              </tr>
            </thead>
            <tbody>
              {filteredContacts.length === 0 ? (
                <tr><td colSpan={10} className="empty-state">No contacts found</td></tr>
              ) : filteredContacts.map((p, i) => (
                <tr key={i}>
                  <td>{p.name}</td>
                  <td className="secondary-text">{p.title}</td>
                  <td>{p.company}</td>
                  <td className="secondary-text">Artisan</td>
                  <td className="secondary-text">{p.industry}</td>
                  <td className="num-col">{p.revenue}</td>
                  <td className="secondary-text">{p.visitDate}</td>
                  <td className="secondary-text">{p.email}</td>
                  <td className="num-col">
                    {p.pageViewed?.startsWith('http')
                      ? <a href={p.pageViewed} target="_blank" rel="noopener noreferrer" className="linkedin-link">View ↗</a>
                      : (p.pageViewed || '')}
                  </td>
                  <td>{p.linkedin && <a href={p.linkedin} target="_blank" rel="noopener noreferrer" className="linkedin-link">View ↗</a>}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ) : (
        <div className="table-wrapper">
          <table className="visitors-table">
            <thead>
              <tr>
                <th>Company</th>
                <th>
                  <div className="th-content">
                    <span>Revenue (Billions)</span>
                    <ColumnFilterPopover label="Revenue" filter={columnFilters.revenue}
                      onChange={f => setColumnFilters(prev => ({ ...prev, revenue: f }))} />
                  </div>
                </th>
                {showCategory && <th>Category</th>}
                <th>Source</th>
                <th>Industry</th>
                <th className="num-col">
                  <div className="th-content">
                    <span>Users</span>
                    <ColumnFilterPopover label="Users" filter={columnFilters.users}
                      onChange={f => setColumnFilters(prev => ({ ...prev, users: f }))} />
                  </div>
                </th>
                <th className="num-col">
                  <div className="th-content">
                    <span>Sessions</span>
                    <ColumnFilterPopover label="Sessions" filter={columnFilters.sessions}
                      onChange={f => setColumnFilters(prev => ({ ...prev, sessions: f }))} />
                  </div>
                </th>
                <th className="num-col">
                  <div className="th-content">
                    <span>Views</span>
                    <ColumnFilterPopover label="Views" filter={columnFilters.views}
                      onChange={f => setColumnFilters(prev => ({ ...prev, views: f }))} />
                  </div>
                </th>
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 ? (
                <tr><td colSpan={colSpan} className="empty-state">No companies match your search</td></tr>
              ) : filtered.map((c, i) => (
                <tr key={i}>
                  <td>{c.name}</td>
                  <td className="secondary-text">{c.revenue}</td>
                  {showCategory && <td className="secondary-text">{c.category}</td>}
                  <td className="secondary-text">{(c as any).source}</td>
                  <td className="secondary-text">{(c as any).industry}</td>
                  <td className="num-col">{(c as any).users || 0}</td>
                  <td className="num-col">{(c as any).sessions || 0}</td>
                  <td className="num-col">{(c as any).views || 0}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
