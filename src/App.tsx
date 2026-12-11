import { useEffect, useMemo, useRef, useState } from 'react';
import { api, auth } from '@appdeploy/client';
import * as XLSX from 'xlsx';
import {
  CircleDollarSign,
  LayoutDashboard,
  Plus,
  FileSpreadsheet,
  Pencil,
  Download,
  Upload,
  Trash2,
  Search,
  LogOut,
  UserRound,
  Menu,
  Check,
  ArrowRight,
  Utensils, House, Car, ShoppingBag, HeartPulse, ReceiptText, GraduationCap, Gift,
  Beef, Coffee, Zap, Bus, Shirt, Smartphone, Pill, Stethoscope, BookOpen, Plane,
  Package, Fuel, Wifi, WalletCards, Train, Bike, Wrench, Film, PawPrint,
  Trophy, Dumbbell, Medal, Candy, Cookie, CakeSlice, IceCreamCone, Apple, Banana,
  Cherry, Pizza, Sandwich, Fish, Milk, Egg, Salad, Croissant, Soup, Footprints,
  Gamepad2, Music, Camera, Laptop, Monitor, Hammer, Scissors, Paintbrush,
  BriefcaseBusiness, Tent, Mountain, Trees, Flower2, Baby, Dog, Cat, Bird,
  CalendarDays, Clock, Banknote, Coins, CreditCard, Landmark, PiggyBank,
  ShieldCheck, Star, Heart, Armchair, Bed, Bath, KeyRound, LockKeyhole,
  SmartphoneNfc, Headphones, Printer, Truck, Ship, MapPin, Umbrella, Sun,
  CloudRain, Snowflake, Flame, Leaf, Sprout, Recycle, Earth, Languages,
  GraduationCap as SchoolIcon,
} from 'lucide-react';
type User = { userId: string; name?: string; email?: string };
type Expense = {
  id: string;
  date: string;
  time?: string;
  category: string;
  subCategory: string;
  amount: number;
  currency?: string;
  remarks: string;
  createdAt?: string;
  type?: 'expense' | 'income';
};
type Page = 'dashboard' | 'record' | 'show' | 'modify' | 'reports' | 'quickview' | 'profile';
const currentTime = () => { const d = new Date(); return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
type BatchEntry = { date: string; time: string; category: string; subCategory: string; amount: string; remarks: string; currency?: string };
const newBatchEntry = (date = today()): BatchEntry => ({ date, time: currentTime(), category: 'Food', subCategory: 'Groceries', amount: '', remarks: '' });
const DEFAULT_CATS: Record<string, string[]> = {
  Food: ['Groceries', 'Restaurants', 'Coffee'],
  Housing: ['Rent', 'Utilities'],
  Transport: ['Fuel', 'Public transport', 'Cab'],
  Shopping: ['Clothing', 'Electronics'],
  Health: ['Medicine', 'Doctor'],
  Bills: ['Mobile recharge', 'Internet'],
  Education: ['Course fees', 'Books'],
  Other: ['Gifts', 'Travel', 'Entertainment', 'Pets', 'Repairs', 'Other'],
};
const categoryIcons: Record<string, React.ComponentType<{size?: number}>> = {
  Food: Utensils, Housing: House, Transport: Car, Shopping: ShoppingBag,
  Health: HeartPulse, Bills: ReceiptText, Education: GraduationCap, Other: Package,
  Sport: Trophy, Sports: Trophy,
};
const subcategoryIcons: Record<string, React.ComponentType<{size?: number}>> = {
  Groceries: Beef, Restaurants: Utensils, Coffee, Rent: House, Utilities: Zap,
  Fuel, 'Public transport': Bus, Cab: Car, Clothing: Shirt, Electronics: Smartphone,
  Medicine: Pill, Doctor: Stethoscope, 'Mobile recharge': Smartphone, Internet: Wifi,
  'Course fees': GraduationCap, Books: BookOpen, Gifts: Gift, Travel: Plane,
  Entertainment: Film, Pets: PawPrint, Repairs: Wrench, Other: WalletCards,
  Chocolate: Candy, Chocolates: Candy, Candy, CakeSlice, IceCreamCone,
  Sport: Trophy, Sports: Trophy,
};
const iconChoices: Record<string, React.ComponentType<{size?: number}>> = {
  Package, Utensils, House, Car, ShoppingBag, HeartPulse, ReceiptText,
  GraduationCap, Gift, Coffee, Zap, Bus, Shirt, Smartphone, Pill,
  Stethoscope, BookOpen, Plane, Fuel, Wifi, WalletCards, Train, Bike,
  Wrench, Film, PawPrint, Beef, Trophy, Dumbbell, Medal, Candy, Cookie,
  CakeSlice, IceCreamCone, Apple, Banana, Cherry, Pizza, Sandwich, Fish,
  Milk, Egg, Salad, Croissant, Soup, Footprints, Gamepad2, Music, Camera,
  Laptop, Monitor, Hammer, Scissors, Paintbrush, BriefcaseBusiness, Tent,
  Mountain, Trees, Flower2, Baby, Dog, Cat, Bird, CalendarDays, Clock,
  Banknote, Coins, CreditCard, Landmark, PiggyBank, ShieldCheck, Star, Heart,
  Armchair, Bed, Bath, KeyRound, LockKeyhole, SmartphoneNfc, Headphones,
  Printer, Truck, Ship, MapPin, Umbrella, Sun, CloudRain, Snowflake, Flame,
  Leaf, Sprout, Recycle, Earth, Languages, SchoolIcon,
};
function suggestedIconName(label: string): string {
  const value = label.toLowerCase();
  if (/sport|gym|fitness|workout|football|cricket|tennis|badminton|basketball|swim/.test(value)) return 'Trophy';
  if (/chocolate|candy|sweet|dessert|cookie|cake|ice cream/.test(value)) return 'Candy';
  if (/grocery|groceries|food|fruit|vegetable|produce/.test(value)) return 'Apple';
  if (/coffee|cafe|tea/.test(value)) return 'Coffee';
  if (/restaurant|dining|meal|pizza|burger|sandwich/.test(value)) return 'Utensils';
  if (/rent|house|home|housing|mortgage/.test(value)) return 'House';
  if (/travel|holiday|flight|trip/.test(value)) return 'Plane';
  if (/car|cab|taxi|transport|fuel|petrol|vehicle/.test(value)) return 'Car';
  if (/book|education|course|school|college|tuition/.test(value)) return 'BookOpen';
  if (/health|doctor|medical|medicine|pharmacy/.test(value)) return 'HeartPulse';
  if (/clothes|clothing|fashion|shopping|shoes/.test(value)) return 'ShoppingBag';
  if (/phone|mobile|recharge|internet|wifi|bill/.test(value)) return 'Smartphone';
  if (/pet|dog|cat|animal/.test(value)) return 'PawPrint';
  if (/music|concert/.test(value)) return 'Music';
  if (/game|gaming/.test(value)) return 'Gamepad2';
  if (/garden|plant|flower/.test(value)) return 'Flower2';
  if (/computer|laptop|software|technology/.test(value)) return 'Laptop';
  if (/gift|present/.test(value)) return 'Gift';
  if (/repair|tool|maintenance/.test(value)) return 'Wrench';
  if (/saving|bank|investment|money|finance/.test(value)) return 'Coins';
  return 'Package';
}
const today = () => { const d = new Date(); const y = d.getFullYear(); const m = String(d.getMonth() + 1).padStart(2, '0'); const day = String(d.getDate()).padStart(2, '0'); return `${y}-${m}-${day}`; };
const isValidPastDate = (value: string) => { const parts = value.split('-').map(Number); if (parts.length !== 3 || !parts.every(Number.isInteger)) return false; const [y, m, d] = parts; const parsed = new Date(y, m - 1, d); return parsed.getFullYear() === y && parsed.getMonth() === m - 1 && parsed.getDate() === d && value <= today(); };
const WORLD_CURRENCIES = 'AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BRL BSD BTN BWP BYN BZD CAD CDF CHF CLF CLP CNY CNH COP CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS GIP GMD GNF GTQ GYD HKD HNL HTG HRK HUF IDR ILS INR IQD IRR ISK JMD JOD JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD LSL LTL LVL LYD MAD MDL MGA MKD MMK MNT MOP MRO MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO NOK NPR NZD OMR PAB PEN PGK PHP PKR PLN PYG QAR RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP SLL SLE SOS SRD SSP STD STN SVC SIT SYP SZL THB TJS TMT TND TOP TRY TTD TWD TZS UAH UGX USD UYU UZS VEF VES VND VUV WST XAF XAG XAU XCD XDR XOF XPD XPF XPT YER ZAR ZMW ZWG BOV CHE CHW COU CYP GRD MXV USN UYI UYW VED BYR'.split(' ');
const blank = () => ({
  date: today(),
  time: currentTime(),
  category: 'Food',
  subCategory: 'Groceries',
  amount: '',
  remarks: '',
});
export default function App() {
  const [user, setUser] = useState<User | null>(null),
    [items, setItems] = useState<Expense[]>([]),
    [page, setPage] = useState<Page>('dashboard'),
    [form, setForm] = useState(blank()),
    [editId, setEditId] = useState(''),
    [batchDate, setBatchDate] = useState(today()),
    [batchRows, setBatchRows] = useState<BatchEntry[]>([newBatchEntry()]),
    batchEndRef = useRef<HTMLDivElement | null>(null),
    [profileName, setProfileName] = useState(''),
    [contactEmail, setContactEmail] = useState(''),
    [profileDob, setProfileDob] = useState(''),
    [profileSaving, setProfileSaving] = useState(false),
    [loading, setLoading] = useState(true),
    [saving, setSaving] = useState(false),
    [notice, setNotice] = useState(''),
    [err, setErr] = useState(''),
    [query, setQuery] = useState(''),
    [selectedCategories, setSelectedCategories] = useState<string[]>([]),
    [categoryFilterOpen, setCategoryFilterOpen] = useState(false),
    [from, setFrom] = useState(''),
    [to, setTo] = useState(''),
    [menu, setMenu] = useState(false),
    [picker, setPicker] = useState<'category' | 'subcategory' | null>(null);
  const [fetchPage, setFetchPage] = useState(1);
  const fetchPageSize = 20;
  const [reportDate, setReportDate] = useState(today());
  const [currency, setCurrency] = useState(() => {
    const saved = window.localStorage.getItem('tracker-currency');
    return saved && WORLD_CURRENCIES.includes(saved) ? saved : 'INR';
  });
  const [exchangeRates, setExchangeRates] = useState<Record<string, number>>({ USD: 1, INR: 95.16 });
  const convertAmount = (amount: number, fromCurrency = 'INR', toCurrency = currency) => {
    const fromRate = exchangeRates[fromCurrency] || (fromCurrency === 'INR' ? 95.16 : fromCurrency === 'USD' ? 1 : 0);
    const toRate = exchangeRates[toCurrency] || (toCurrency === 'INR' ? 95.16 : toCurrency === 'USD' ? 1 : 0);
    if (!fromRate || !toRate) return amount;
    return amount / fromRate * toRate;
  };
  const currencyOptions = WORLD_CURRENCIES;
  const [reportViewBy, setReportViewBy] = useState<'Day' | 'Month' | 'Quarter' | 'Year'>('Month');
  const [reportMonth, setReportMonth] = useState(today().slice(0, 7));
  const [reportYear, setReportYear] = useState(String(new Date().getFullYear()));
  const [reportQuarter, setReportQuarter] = useState('1');
  const [reportChartType, setReportChartType] = useState<'Pie' | 'Doughnut' | 'Bar' | 'Line'>('Pie');
  const [quickViewBy, setQuickViewBy] = useState<'Month' | 'Quarter' | 'Half-Year' | 'Year'>('Month');
  const [quickViewMonth, setQuickViewMonth] = useState(today().slice(0, 7));
  const [quickViewYear, setQuickViewYear] = useState(String(new Date().getFullYear()));
  const [quickViewQuarter, setQuickViewQuarter] = useState('1');
  const [quickViewHalf, setQuickViewHalf] = useState('1');
  const money = (amount: number) => new Intl.NumberFormat(undefined, { style: 'currency', currency, maximumFractionDigits: 2 }).format(amount);
  const [cats, setCats] = useState<Record<string, string[]>>(DEFAULT_CATS);
  const [categoryIconNames, setCategoryIconNames] = useState<Record<string, string>>({});
  const [subcategoryIconNames, setSubcategoryIconNames] = useState<Record<string, string>>({});
  const [manageType, setManageType] = useState<'category' | 'subcategory' | null>(null);
  const [batchPicker, setBatchPicker] = useState<{ type: 'category' | 'subcategory'; index: number } | null>(null);
  const [batchManageIndex, setBatchManageIndex] = useState<number | null>(null);
  const [newName, setNewName] = useState('');
  const [newIcon, setNewIcon] = useState('Package');
  const [iconSearch, setIconSearch] = useState('');
  const [categorySaving, setCategorySaving] = useState(false);
  useEffect(() => {
    const pageNames: Page[] = ['dashboard', 'record', 'show', 'modify', 'reports', 'quickview', 'profile'];
    const requested = window.location.hash.slice(1);
    const initialPage: Page = requested === 'edit' ? 'modify' : pageNames.includes(requested as Page) ? requested as Page : 'dashboard';
    setPage(initialPage);
    window.history.replaceState({ trackerPage: initialPage }, '', window.location.href);
    const handleBack = (event: PopStateEvent) => {
      const statePage = (event.state as { trackerPage?: string } | null)?.trackerPage;
      const hashPage = window.location.hash.slice(1);
      const target: Page = statePage === 'edit' || hashPage === 'edit' ? 'modify' : pageNames.includes(statePage as Page) ? statePage as Page : pageNames.includes(hashPage as Page) ? hashPage as Page : 'dashboard';
      setPage(target);
      setMenu(false);
      setErr('');
    };
    window.addEventListener('popstate', handleBack);
    return () => window.removeEventListener('popstate', handleBack);
  }, []);

  useEffect(() => {
    if (page === 'record' && batchRows.length > 1) {
      batchEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
    }
  }, [batchRows.length, page]);

  async function purgeLegacyIncome(): Promise<number> {
    let nextToken: string | undefined;
    let removed = 0;
    do {
      const response = await api.get('/api/expenses', { params: { purgeIncome: '1', ...(nextToken ? { nextToken } : {}) } });
      removed += Number(response.data.removed || 0);
      nextToken = response.data.nextToken || undefined;
    } while (nextToken);
    return removed;
  }
  async function load() {
    const r = await api.get('/api/expenses');
    setItems(r.data.expenses || []);
    const saved = await api.get('/api/categories');
    if (saved.data.categories && Object.keys(saved.data.categories).length) {
      setCats(saved.data.categories);
    }
    setCategoryIconNames(saved.data.categoryIcons || {});
    setSubcategoryIconNames(saved.data.subcategoryIcons || {});
  }
  async function persistCategories(
    nextCats: Record<string, string[]>,
    nextCategoryIcons: Record<string, string>,
    nextSubcategoryIcons: Record<string, string>
  ) {
    await api.put('/api/categories', {
      categories: nextCats,
      categoryIcons: nextCategoryIcons,
      subcategoryIcons: nextSubcategoryIcons,
    });
    setCats(nextCats);
    setCategoryIconNames(nextCategoryIcons);
    setSubcategoryIconNames(nextSubcategoryIcons);
  }
  async function editCategory(label: string) {
    const nextName = window.prompt('Edit category name', label)?.trim();
    if (!nextName || nextName === label) return;
    if (nextName.length > 50) { setErr('Names must be 50 characters or fewer.'); return; }
    if (Object.keys(cats).some(name => name.toLowerCase() === nextName.toLowerCase())) { setErr('That category already exists.'); return; }
    const nextCats = Object.fromEntries(Object.entries(cats).map(([name, subs]) => name === label ? [nextName, subs] : [name, subs]));
    const nextIcons = { ...categoryIconNames };
    if (nextIcons[label]) { nextIcons[nextName] = nextIcons[label]; delete nextIcons[label]; }
    try {
      await persistCategories(nextCats, nextIcons, subcategoryIconNames);
      setForm(current => current.category === label ? { ...current, category: nextName } : current);
      setBatchRows(rows => rows.map(row => row.category === label ? { ...row, category: nextName } : row));
      setNotice('');
      setErr('');
    } catch { setErr('Could not rename this category. Please try again.'); }
  }
  async function deleteCategory(label: string) {
    if (Object.keys(cats).length <= 1) { setErr('At least one category must remain.'); return; }
    if (!window.confirm(`Delete the category “${label}” from your category list? Existing expense records will be kept.`)) return;
    const nextCats = { ...cats }; delete nextCats[label];
    const nextIcons = { ...categoryIconNames }; delete nextIcons[label];
    const fallback = Object.keys(nextCats)[0];
    try {
      await persistCategories(nextCats, nextIcons, subcategoryIconNames);
      setForm(current => current.category === label ? { ...current, category: fallback, subCategory: (nextCats[fallback] || ['Other'])[0] } : current);
      setBatchRows(rows => rows.map(row => row.category === label ? { ...row, category: fallback, subCategory: (nextCats[fallback] || ['Other'])[0] } : row));
      setNotice('');
      setErr('');
    } catch { setErr('Could not delete this category. Please try again.'); }
  }
  async function editSubcategory(label: string, parentCategory: string) {
    const nextName = window.prompt('Edit sub-category name', label)?.trim();
    if (!nextName || nextName === label) return;
    if (nextName.length > 50) { setErr('Names must be 50 characters or fewer.'); return; }
    const current = cats[parentCategory] || [];
    if (current.some(name => name.toLowerCase() === nextName.toLowerCase())) { setErr('That sub-category already exists in this category.'); return; }
    const nextCats = { ...cats, [parentCategory]: current.map(name => name === label ? nextName : name) };
    const nextIcons = { ...subcategoryIconNames };
    if (nextIcons[label]) { nextIcons[nextName] = nextIcons[label]; delete nextIcons[label]; }
    try {
      await persistCategories(nextCats, categoryIconNames, nextIcons);
      setForm(value => value.category === parentCategory && value.subCategory === label ? { ...value, subCategory: nextName } : value);
      setBatchRows(rows => rows.map(row => row.category === parentCategory && row.subCategory === label ? { ...row, subCategory: nextName } : row));
      setErr('');
    } catch { setErr('Could not rename this sub-category. Please try again.'); }
  }
  async function deleteSubcategory(label: string, parentCategory: string) {
    const current = cats[parentCategory] || [];
    if (current.length <= 1) { setErr('At least one sub-category must remain in each category.'); return; }
    if (!window.confirm('Delete "' + label + '" from ' + parentCategory + '? Existing expense records will be kept.')) return;
    const nextCats = { ...cats, [parentCategory]: current.filter(name => name !== label) };
    const nextIcons = { ...subcategoryIconNames }; delete nextIcons[label];
    const fallback = nextCats[parentCategory][0];
    try {
      await persistCategories(nextCats, categoryIconNames, nextIcons);
      setForm(value => value.category === parentCategory && value.subCategory === label ? { ...value, subCategory: fallback } : value);
      setBatchRows(rows => rows.map(row => row.category === parentCategory && row.subCategory === label ? { ...row, subCategory: fallback } : row));
      setErr('');
    } catch { setErr('Could not delete this sub-category. Please try again.'); }
  }
  async function addCustomItem() {
    const label = newName.trim();
    if (!label) {
      setErr('Enter a name first.');
      return;
    }
    if (label.length > 50) {
      setErr('Names must be 50 characters or fewer.');
      return;
    }
    const duplicate = (values: string[]) => values.some(v => v.toLowerCase() === label.toLowerCase());
    setErr('');
    setCategorySaving(true);
    try {
      if (batchManageIndex !== null && manageType === 'category') {
        if (duplicate(Object.keys(cats))) { setErr('That category already exists.'); return; }
        const nextCats = { ...cats, [label]: ['Other'] };
        const nextIcons = { ...categoryIconNames, [label]: newIcon };
        await persistCategories(nextCats, nextIcons, subcategoryIconNames);
        setBatchRows(rows => rows.map((row, i) => i === batchManageIndex ? { ...row, category: label, subCategory: 'Other' } : row));
        setNotice('Category added.');
      } else if (batchManageIndex !== null && manageType === 'subcategory') {
        const current = cats[batchRows[batchManageIndex]?.category] || [];
        if (duplicate(current)) { setErr('That sub-category already exists in this category.'); return; }
        const rowCategory = batchRows[batchManageIndex].category;
        const nextCats = { ...cats, [rowCategory]: [...current, label] };
        const nextIcons = { ...subcategoryIconNames, [label]: newIcon };
        await persistCategories(nextCats, categoryIconNames, nextIcons);
        setBatchRows(rows => rows.map((row, i) => i === batchManageIndex ? { ...row, subCategory: label } : row));
        setNotice('Sub-category added.');
      } else if (manageType === 'category') {
        if (duplicate(Object.keys(cats))) {
          setErr('That category already exists.');
          return;
        }
        const nextCats = { ...cats, [label]: ['Other'] };
        const nextIcons = { ...categoryIconNames, [label]: newIcon };
        await persistCategories(nextCats, nextIcons, subcategoryIconNames);
        setForm({ ...form, category: label, subCategory: 'Other' });
        setNotice('Category added.');
      } else if (manageType === 'subcategory') {
        const current = cats[form.category] || [];
        if (duplicate(current)) {
          setErr('That sub-category already exists in this category.');
          return;
        }
        const nextCats = { ...cats, [form.category]: [...current, label] };
        const nextIcons = { ...subcategoryIconNames, [label]: newIcon };
        await persistCategories(nextCats, categoryIconNames, nextIcons);
        setForm({ ...form, subCategory: label });
        setNotice('Sub-category added.');
      }
      setManageType(null);
      setPicker(null);
      setBatchPicker(null);
      setBatchManageIndex(null);
      setNewName('');
      setNewIcon('Package');
    } catch {
      setErr('Could not save your category changes. Try again.');
    } finally {
      setCategorySaving(false);
    }
  }
  useEffect(() => {
    let live = true;
    auth
      .getUser()
      .then(async u => {
        if (!live) return;
        if (u) {
          setUser(u);
          try {
            const profile = await api.get('/api/profile');
            setProfileName(profile.data.profile?.displayName || u.name || u.email?.split('@')[0] || '');
            setContactEmail(profile.data.profile?.contactEmail || u.email || '');
            setProfileDob(profile.data.profile?.dateOfBirth || '');
            await load();
          } catch {
            if (live) setErr('Unable to load records. Try again.');
          }
        }
        if (live) setLoading(false);
      })
      .catch(() => setLoading(false));
    return () => {
      live = false;
    };
  }, []);
  const shown = useMemo(
    () =>
      items
        .filter(
          e =>
            (
              e.category +
              ' ' +
              e.subCategory +
              ' ' +
              e.remarks +
              ' ' +
              e.amount +
              ' ' +
              e.date
            )
              .toLowerCase()
              .includes(query.toLowerCase()) &&
            (!selectedCategories.length || selectedCategories.includes(e.category)) &&
            (!from || e.date >= from) &&
            (!to || e.date <= to)
        )
        .sort((a, b) => {
          const aDateTime = `${a.date}T${resolveExpenseTime(a) || '00:00'}`;
          const bDateTime = `${b.date}T${resolveExpenseTime(b) || '00:00'}`;
          return bDateTime.localeCompare(aDateTime);
        }),
    [items, query, selectedCategories, from, to]
  );
  useEffect(() => { setFetchPage(1); }, [query, selectedCategories, from, to]);
  const totalFetchPages = Math.max(1, Math.ceil(shown.length / fetchPageSize));
  const pageShown = shown.slice((fetchPage - 1) * fetchPageSize, fetchPage * fetchPageSize);
  const firstVisibleRecord = shown.length ? (fetchPage - 1) * fetchPageSize + 1 : 0;
  const lastVisibleRecord = Math.min(fetchPage * fetchPageSize, shown.length);
  const expenseItems = items;
  const total = expenseItems.reduce((s, e) => s + convertAmount(e.amount, e.currency || 'INR'), 0);
  const month = expenseItems.filter(e => e.date.startsWith(today().slice(0, 7))).reduce((s, e) => s + convertAmount(e.amount, e.currency || 'INR'), 0);
  const name = profileName || user?.name || user?.email?.split('@')[0] || 'there';
  const viewRange = useMemo(() => {
    let start: Date;
    let end: Date;
    if (reportViewBy === 'Day') {
      start = new Date(reportDate + 'T00:00:00');
      end = new Date(start);
    } else if (reportViewBy === 'Month') {
      const [y, m] = reportMonth.split('-').map(Number);
      start = new Date(y, m - 1, 1);
      end = new Date(y, m, 0);
    } else if (reportViewBy === 'Quarter') {
      const y = Number(reportYear);
      const firstMonth = (Number(reportQuarter) - 1) * 3;
      start = new Date(y, firstMonth, 1);
      end = new Date(y, firstMonth + 3, 0);
    } else {
      const y = Number(reportYear);
      start = new Date(y, 0, 1);
      end = new Date(y, 11, 31);
    }
    const key = (date: Date) => [date.getFullYear(), String(date.getMonth() + 1).padStart(2, '0'), String(date.getDate()).padStart(2, '0')].join('-');
    return { from: key(start), to: key(end) };
  }, [reportViewBy, reportDate, reportMonth, reportQuarter, reportYear]);
  const viewItems = useMemo(() => expenseItems.filter(item => item.date >= viewRange.from && item.date <= viewRange.to), [expenseItems, viewRange]);
  const viewTotal = viewItems.reduce((sum, item) => sum + convertAmount(item.amount, item.currency || 'INR'), 0);
  const viewCategoryTotals = useMemo(() => Object.entries(viewItems.reduce<Record<string, number>>((totals, item) => { totals[item.category] = (totals[item.category] || 0) + convertAmount(item.amount, item.currency || 'INR'); return totals; }, {})).sort((a, b) => b[1] - a[1]), [viewItems, currency, exchangeRates]);
  const viewSubcategoryTotals = useMemo(() => Object.entries(viewItems.reduce<Record<string, number>>((totals, item) => { const key = item.category + '||' + item.subCategory; totals[key] = (totals[key] || 0) + convertAmount(item.amount, item.currency || 'INR'); return totals; }, {})).sort((a, b) => b[1] - a[1]), [viewItems, currency, exchangeRates]);
  const quickViewRange = useMemo(() => {
    const year = Number(quickViewYear);
    let start: Date;
    let end: Date;
    if (quickViewBy === 'Month') {
      const [y, m] = quickViewMonth.split('-').map(Number);
      start = new Date(y, m - 1, 1);
      end = new Date(y, m, 0);
    } else if (quickViewBy === 'Quarter') {
      const firstMonth = (Number(quickViewQuarter) - 1) * 3;
      start = new Date(year, firstMonth, 1);
      end = new Date(year, firstMonth + 3, 0);
    } else if (quickViewBy === 'Half-Year') {
      if (quickViewHalf === '1') { start = new Date(year, 3, 1); end = new Date(year, 9, 0); }
      else { start = new Date(year, 9, 1); end = new Date(year + 1, 3, 0); }
    } else {
      start = new Date(year, 3, 1);
      end = new Date(year + 1, 3, 0);
    }
    const key = (date: Date) => [date.getFullYear(), String(date.getMonth() + 1).padStart(2, '0'), String(date.getDate()).padStart(2, '0')].join('-');
    return { from: key(start), to: key(end) };
  }, [quickViewBy, quickViewMonth, quickViewYear, quickViewQuarter, quickViewHalf]);
  const quickViewItems = useMemo(() => expenseItems.filter(item => item.date >= quickViewRange.from && item.date <= quickViewRange.to), [expenseItems, quickViewRange]);
  const quickViewTotal = quickViewItems.reduce((sum, item) => sum + convertAmount(item.amount, item.currency || 'INR'), 0);
  const quickViewCategoryTotals = useMemo(() => Object.entries(quickViewItems.reduce<Record<string, number>>((totals, item) => { totals[item.category] = (totals[item.category] || 0) + convertAmount(item.amount, item.currency || 'INR'); return totals; }, {})).sort((a, b) => b[1] - a[1]), [quickViewItems, currency, exchangeRates]);
  useEffect(() => { window.localStorage.setItem('tracker-currency', currency); }, [currency]);
  useEffect(() => {
    let active = true;
    const loadRates = async () => {
      try {
        const response = await fetch('https://open.er-api.com/v6/latest/USD');
        if (!response.ok) throw new Error('Primary exchange-rate source unavailable');
        const data = await response.json();
        if (data.result !== 'success' || !data.rates) throw new Error('No exchange rates returned');
        if (active) {
          setExchangeRates({ USD: 1, ...data.rates, INR: Number(data.rates.INR) || 95.16 });
        }
      } catch {
        try {
          const response = await fetch('https://latest.currency-api.pages.dev/v1/currencies/usd.json');
          if (!response.ok) throw new Error('Backup exchange-rate source unavailable');
          const data = await response.json();
          const raw = data.usd || {};
          const rates: Record<string, number> = { USD: 1 };
          Object.entries(raw).forEach(([code, rate]) => {
            if (typeof rate === 'number' && Number.isFinite(rate) && rate > 0) rates[code.toUpperCase()] = rate;
          });
          if (active) {
            setExchangeRates(rates);
          }
        } catch {
        }
      }
    };
    void loadRates();
    return () => { active = false; };
  }, []);
  
  async function saveProfile(ev: React.FormEvent) {
    ev.preventDefault();
    setErr('');
    setNotice('');
    const displayName = profileName.trim();
    const savedContactEmail = contactEmail.trim();
    if (!displayName || displayName.length > 60) { setErr('Enter a name between 1 and 60 characters.'); return; }
    if (savedContactEmail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(savedContactEmail)) { setErr('Enter a valid contact email address.'); return; }
    if (profileDob && !isValidPastDate(profileDob)) { setErr('Enter a valid date of birth that is not in the future.'); return; }
    setProfileSaving(true);
    try {
      await api.put('/api/profile', { displayName, contactEmail: savedContactEmail, dateOfBirth: profileDob });
      setProfileName(displayName);
      setContactEmail(savedContactEmail);
      setNotice('Profile updated successfully.');
    } catch {
      setErr('Could not update your profile. Check the date and email, then try again.');
    } finally {
      setProfileSaving(false);
    }
  }
    async function signIn() {
    setLoading(true);
    try {
      const r = await auth.signIn();
      setUser(r.user);
      const profile = await api.get('/api/profile');
      setProfileName(profile.data.profile?.displayName || r.user.name || r.user.email?.split('@')[0] || '');
      setContactEmail(profile.data.profile?.contactEmail || r.user.email || '');
      setProfileDob(profile.data.profile?.dateOfBirth || '');
      const migrationKey = 'tracker-expenses-only-' + r.user.userId;
      let removedIncome = 0;
      if (window.localStorage.getItem(migrationKey) !== 'complete') {
        removedIncome = await purgeLegacyIncome();
        window.localStorage.setItem(migrationKey, 'complete');
      }
      await load();
      if (removedIncome) setNotice('Removed ' + removedIncome + ' previous income records. This tracker now stores expenses only.');
    } catch (e) {
      const c = (e as { code?: string }).code;
      setErr(
        c === 'popup_blocked'
          ? 'Allow pop-ups to sign in.'
          : c === 'popup_closed'
            ? 'Sign-in cancelled.'
            : 'Sign-in failed. Try again.'
      );
    } finally {
      setLoading(false);
    }
  }
  function go(p: Page) {
    window.history.pushState({ trackerPage: p }, '', `#${p}`);
    setPage(p);
    setMenu(false);
    setErr('');
    if (p === 'record') {
      setForm(blank());
      setEditId('');
      setBatchDate(today());
      setBatchRows([newBatchEntry()]);
    }
  }
  function edit(e: Expense) {
    setEditId(e.id);
    setForm({
      date: e.date,
      time: resolveExpenseTime(e),
      category: e.category,
      subCategory: e.subCategory,
      amount: String(convertAmount(e.amount, e.currency || 'INR').toFixed(2)),
      remarks: e.remarks || '',
    });
    go('modify');
    setErr('');
  }
  async function importSpreadsheet(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    setErr('');
    setNotice('');
    let savedCount = 0;
    let totalToSave = 0;
    let incomeRowsSkipped = 0;
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      if (!sheet) throw new Error('No worksheet found.');
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '', raw: true });
      const normalize = (value: string) => value.toLowerCase().replace(/[^a-z0-9]/g, '');
      const read = (row: Record<string, unknown>, aliases: string[]) => {
        const found = Object.entries(row).find(([key]) => aliases.includes(normalize(key)));
        return found?.[1] ?? '';
      };
      const nonEmptyRows = rows.filter(row =>
        Object.values(row).some(value => String(value ?? '').trim() !== '')
      );
      const parseDate = (value: unknown) => {
        if (value instanceof Date && !Number.isNaN(value.getTime())) {
          return [value.getFullYear(), String(value.getMonth() + 1).padStart(2, '0'), String(value.getDate()).padStart(2, '0')].join('-');
        }
        if (typeof value === 'number') {
          const parts = XLSX.SSF.parse_date_code(value);
          if (parts) return [parts.y, String(parts.m).padStart(2, '0'), String(parts.d).padStart(2, '0')].join('-');
        }
        const text = String(value ?? '').trim();
        if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
        const parts = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
        return parts ? [parts[3], parts[2].padStart(2, '0'), parts[1].padStart(2, '0')].join('-') : '';
      };
      const isIncomeRow = (row: Record<string, unknown>) => {
        const rawType = normalize(String(read(row, ['type', 'recordtype', 'transactiontype']) || 'expense'));
        return rawType.startsWith('inc') || rawType === 'credit' || rawType === 'deposit';
      };
      incomeRowsSkipped = nonEmptyRows.filter(isIncomeRow).length;
      const imported = nonEmptyRows.filter(row => !isIncomeRow(row)).map(row => {
        const rawAmount = String(read(row, ['amount', 'value', 'total']) ?? '').replace(/,/g, '').trim();
        const rawCurrency = String(read(row, ['currency', 'currencycode']) || '').trim().toUpperCase();
        const rawTime = read(row, ['time', 'entrytime']);
        const time = rawTime instanceof Date
          ? rawTime.toTimeString().slice(0, 5)
          : typeof rawTime === 'number' && rawTime >= 0 && rawTime < 1
            ? [String(Math.floor(rawTime * 24)).padStart(2, '0'), String(Math.floor(rawTime * 1440) % 60).padStart(2, '0')].join(':')
            : String(rawTime || currentTime()).trim().slice(0, 5);
        return {
          date: parseDate(read(row, ['date', 'entrydate', 'transactiondate'])),
          time,
          category: String(read(row, ['category', 'group']) || '').trim(),
          subCategory: String(read(row, ['subcategory', 'sourcesubcategory', 'source', 'detail']) || '').trim(),
          amount: Number(rawAmount),
          remarks: String(read(row, ['remarks', 'note', 'description', 'memo']) || '').trim(),
          ...( /^[A-Z]{3}$/.test(rawCurrency) ? { currency: rawCurrency } : {}),
        };
      });
      const invalidRows = imported.filter(row =>
        !/^\d{4}-\d{2}-\d{2}$/.test(row.date) ||
        !/^([01]\d|2[0-3]):[0-5]\d$/.test(row.time) ||
        !row.category ||
        !row.subCategory ||
        !Number.isFinite(row.amount) ||
        row.amount <= 0 ||
        row.amount > 1000000000000 ||
        row.remarks.length > 500
      ).length;
      if (!imported.length) {
        setErr(incomeRowsSkipped
          ? 'No expense rows found. Income rows are not imported into this expenses-only tracker.'
          : 'No expense rows found. Include Date, Category, Source/Sub-category and a positive Amount.');
        return;
      }
      if (invalidRows) {
        setErr(invalidRows + ' expense row' + (invalidRows === 1 ? ' has' : 's have') + ' missing or invalid details. No rows were imported. Correct the sheet and try again.');
        return;
      }
      totalToSave = imported.length;
      setSaving(true);
      for (let start = 0; start < imported.length; start += 100) {
        const entries = imported.slice(start, start + 100).map(row => ({
          date: row.date,
          time: row.time,
          category: row.category,
          subCategory: row.subCategory,
          amount: row.amount,
          currency: row.currency || currency,
          remarks: row.remarks,
        }));
        await api.post('/api/expenses/batch', { currency, entries });
        savedCount += entries.length;
      }
      await load();
      setNotice('Imported and saved ' + savedCount + ' expenses to Fetch Data.' + (incomeRowsSkipped ? ' Skipped ' + incomeRowsSkipped + ' income rows.' : ''));
      go('show');
    } catch {
      if (savedCount) {
        try { await load(); } catch {}
        go('show');
        setErr(savedCount === totalToSave
          ? savedCount + ' expenses were saved, but Fetch Data could not refresh. Reopen Fetch Data to see them.'
          : 'Import stopped after ' + savedCount + ' confirmed expenses. Check Fetch Data before retrying to avoid duplicates.');
      } else {
        setErr('Could not import the spreadsheet. Use an .xlsx or .csv file with a header row, then try again.');
      }
    } finally {
      setSaving(false);
      event.target.value = '';
    }
  }
  async function saveBatch(ev: React.FormEvent) {
    ev.preventDefault();
    setErr('');
    setNotice('');
    const entries = batchRows.map(row => ({ date: row.date, time: row.time, category: row.category, subCategory: row.subCategory, amount: Number(row.amount), currency: row.currency, remarks: row.remarks.trim() }));
    if (entries.length < 1 || entries.length > 100 || entries.some(row => !/^\d{4}-\d{2}-\d{2}$/.test(row.date) || !/^([01]\d|2[0-3]):[0-5]\d$/.test(row.time) || !row.category || !row.subCategory || !Number.isFinite(row.amount) || row.amount <= 0)) {
      setErr('Choose a valid date and time, then enter a category, sub-category, and amount greater than zero for every entry. You can save up to 100 entries at once.');
      return;
    }
    setSaving(true);
    try {
      await api.post('/api/expenses/batch', { currency, entries });
      await load();
      setNotice(entries.length + ' entries saved across the selected dates.');
      setBatchRows([newBatchEntry()]);
      go('show');
    } catch {
      setErr('Could not save the entries. Please try again.');
    } finally {
      setSaving(false);
    }
  }
  async function save(ev: React.FormEvent) {
    ev.preventDefault();
    setErr('');
    setNotice('');
    const amount = Number(form.amount);
    if (
      !form.date ||
      !/^([01]\d|2[0-3]):[0-5]\d$/.test(form.time) ||
      !form.category ||
      !form.subCategory ||
      !Number.isFinite(amount) ||
      amount <= 0
    ) {
      setErr(
        'Enter a valid date and time, category, sub-category, and amount greater than zero.'
      );
      return;
    }
    setSaving(true);
    try {
      const data = { ...form, amount, currency, type: 'expense', remarks: form.remarks.trim() };
      if (page === 'modify' && editId) {
        await api.put('/api/expenses/' + encodeURIComponent(editId), data);
        setNotice('Record updated.');
      } else {        await api.post('/api/expenses', data);
        setNotice('Expense recorded.');
      }
      await load();
      go('show');
      setForm(blank());
      setEditId('');
    } catch {
      setErr('Could not save record. Try again.');
    } finally {
      setSaving(false);
    }
  }
  async function remove(e: Expense) {
    if (!window.confirm('Delete this expense record?')) return;
    try {
      await api.delete('/api/expenses/' + encodeURIComponent(e.id));
      await load();
      setNotice('Record deleted.');
    } catch {
      setErr('Could not delete record.');
    }
  }
  function resolveExpenseTime(item: Expense): string {
    if (item.time && /^([01]\d|2[0-3]):[0-5]\d$/.test(item.time)) return item.time;
    return '';
  }
  function formatExpenseTime(value?: string) {
    if (!value || !/^([01]\d|2[0-3]):[0-5]\d$/.test(value)) return '';
    const [hours, minutes] = value.split(':').map(Number);
    const suffix = hours >= 12 ? 'PM' : 'AM';
    const displayHour = hours % 12 || 12;
    return `${displayHour}:${String(minutes).padStart(2, '0')} ${suffix}`;
  }
  function recordedDateTime(item: Expense) {
    const recordedTime = formatExpenseTime(resolveExpenseTime(item));
    return recordedTime ? `${item.date} ${recordedTime}` : item.date;
  }
  function downloadReport() {
    const quote = (value: string | number) => '"' + String(value).replace(/"/g, '""') + '"';
    const rows: (string | number)[][] = [
      ['View By', reportViewBy],
      ['From', viewRange.from],
      ['To', viewRange.to],
      ['Currency', currency],
      ['Total spending (' + currency + ')', viewTotal.toFixed(2)],
      [],
      ['Category', 'Sub-category', 'Total (' + currency + ')'],
      ...viewSubcategoryTotals.map(([key, amount]) => {
        const [cat, sub] = key.split('||');
        return [cat, sub, amount.toFixed(2)];
      }),
      [],
      ['EXPENSE RECORDS'],
      ['Date & Time', 'Category', 'Sub-category', 'Amount (' + currency + ')', 'Original currency', 'Remarks'],
      ...viewItems.map(item => [recordedDateTime(item), item.category, item.subCategory, convertAmount(item.amount, item.currency || 'INR').toFixed(2), item.currency || 'INR', item.remarks || '']),
    ];
    const csv = rows.map(row => row.map(quote).join(',')).join('\r\n');
    const url = URL.createObjectURL(new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = '$-Tracker-' + reportViewBy.toLowerCase() + '-report-' + viewRange.from + '.csv';
    a.click();
    URL.revokeObjectURL(url);
    setNotice('Report CSV download started.');
  }
  function downloadPeriodEntries(entries: Expense[], label: string, start: string, end: string) {
    const quote = (v: string | number) => '"' + String(v).replace(/"/g, '""') + '"';
    const rows: (string | number)[][] = [
      ['Date & Time', 'Category', 'Sub-category', 'Amount (' + currency + ')', 'Original currency', 'Remarks'],
      ...entries.map(item => [recordedDateTime(item), item.category, item.subCategory, convertAmount(item.amount, item.currency || 'INR').toFixed(2), item.currency || 'INR', item.remarks || '']),
      [], ['Period', label], ['From', start], ['To', end], ['Total (' + currency + ')', entries.reduce((sum, item) => sum + convertAmount(item.amount, item.currency || 'INR'), 0).toFixed(2)]
    ];
    const csv = rows.map(row => row.map(quote).join(',')).join('\r\n');
    const url = URL.createObjectURL(new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' }));
    const a = document.createElement('a'); a.href = url; a.download = '$-Tracker-' + label.toLowerCase().replace(/[^a-z0-9]+/g, '-') + '-' + start + '-to-' + end + '.csv'; a.click(); URL.revokeObjectURL(url);
    setNotice('Excel-compatible expense export started.');
  }
  function download() {
    const quote = (v: string | number) =>
      '"' + String(v).replace(/"/g, '""') + '"';
    const csv = [
      ['Date & Time', 'Category', 'Sub-category', 'Amount (' + currency + ')', 'Remarks'],
      ...shown.map(e => [
        recordedDateTime(e),
        e.category,
        e.subCategory,
        convertAmount(e.amount, e.currency || 'INR').toFixed(2),
        e.remarks,
      ]),
    ]
      .map(row => row.map(quote).join(','))
      .join('\r\n');
    const url = URL.createObjectURL(
      new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' })
    );
    const a = document.createElement('a');
    a.href = url;
    a.download = '$-Tracker-expenses-' + today() + '.csv';
    a.click();
    URL.revokeObjectURL(url);
    setNotice('CSV download started.');
  }
  if (loading)
    return (
      <main className="loading">
        <CircleDollarSign />
        <p>Preparing $-Tracker…</p>
      </main>
    );
  if (!user)
    return (
      <main className="login">
        <section>
          <div className="brand">
            <CircleDollarSign /> $-Tracker
          </div>
          <div>
            <small>PERSONAL FINANCE, MADE CLEAR</small>
            <h1>
              Know where your money <em>goes.</em>
            </h1>
            <p>
              Record spending, review your habits, and keep your finances in
              focus.
            </p>
            <ul>
              <li>✓ Record and organize expenses</li>
              <li>✓ Edit and review anytime</li>
              <li>✓ Download records to CSV</li>
            </ul>
          </div>
          <small>LESS GUESSING. MORE CLARITY.</small>
        </section>
        <article>
          <small>YOUR MONEY, ORGANIZED</small>
          <h2>Welcome to your money space.</h2>
          <p>
            Sign in to keep your expense records private and available whenever
            you need them.
          </p>
          <button className="primary wide" onClick={signIn}>
            Sign in to continue <ArrowRight />
          </button>
          {err && <p className="error">{err}</p>}
          <small>Your records are private to your account.</small>
        </article>
      </main>
    );
  const title =
    page === 'dashboard'
      ? 'Overview'
      : page === 'record'
        ? 'Record Data'
        : page === 'show'
          ? 'Fetch Data'
          : page === 'reports'
            ? 'Reports'
            : page === 'quickview'
              ? 'Expenses Quick View'
              : page === 'profile' ? 'Profile' : 'Modify Data';
  return (
    <div className="app">
      <aside className={'sidebar ' + (menu ? 'open' : '')}>
        <div className="brand">
          <CircleDollarSign /> <span>$-Tracker</span>
        </div>
        <small className="nav-label">WORKSPACE</small>
        <button
          className={page === 'dashboard' ? 'active' : ''}
          onClick={() => go('dashboard')}
        >
          <LayoutDashboard /> Overview
        </button>
        <button
          className={page === 'record' ? 'active' : ''}
          onClick={() => go('record')}
        >
          <Plus /> Record Data
        </button>
        <button
          className={page === 'show' ? 'active' : ''}
          onClick={() => go('show')}
        >
          <FileSpreadsheet /> Fetch Data <b>{items.length}</b>
        </button>
        <button
          className={page === 'modify' ? 'active' : ''}
          onClick={() => (items[0] ? edit(items[0]) : go('show'))}
        >
          <Pencil /> Modify Data
        </button>
        <button className={page === 'reports' ? 'active' : ''} onClick={() => go('reports')}>
          <FileSpreadsheet /> Reports
        </button>
        <button className={page === 'quickview' ? 'active' : ''} onClick={() => go('quickview')}>
          <CircleDollarSign /> Expenses Quick View
        </button>
        <div className="side-tip">
          <WalletIcon />
          <small>A GOOD MONEY HABIT</small>
          <h3>Every rupee has a story.</h3>
          <p>Track it today. Understand it tomorrow.</p>
        </div>
        <div className="account">
          <button className="account-profile-link" onClick={() => { setProfileName(profileName || name); go('profile'); }} aria-label="Open profile"><strong>{profileName || name}</strong><small>View profile</small></button>
          <button
            onClick={async () => {
              await auth.signOut();
              setUser(null);
              setItems([]);
            }}
          >
            <LogOut />
          </button>
        </div>
      </aside>
      {menu && <button type="button" className="sidebar-backdrop" aria-label="Close navigation menu" onClick={() => setMenu(false)} />}
      <main className="main" onClick={() => { if (menu) setMenu(false); }}>
        <header className="topbar">
          <button className="mobile" onClick={e => { e.stopPropagation(); setMenu(!menu); }}>
            <Menu />
          </button>
          <span>
            Workspace　›　<strong>{title}</strong>
          </span>
          <label className="currency-picker">Currency
            <select aria-label="Display currency" value={currency} onChange={e => setCurrency(e.target.value)}>
              {currencyOptions.map(code => <option key={code} value={code} disabled={!exchangeRates[code]}>{code} — {new Intl.DisplayNames(undefined, { type: 'currency' }).of(code) || code}{!exchangeRates[code] ? ' (rate unavailable)' : ''}</option>)}
            </select>
          </label>
        </header>
        <div className="content">
          {notice && (
            <div className="notice">
              <Check />
              {notice}
            </div>
          )}
          {err && <div className="error">{err}</div>}
          {page === 'profile' && (
            <>
              <div className="heading"><div><small>ACCOUNT DETAILS</small><h1>Your profile</h1><p>Manage the personal details shown in your Expense Tracker.</p></div><button className="secondary" onClick={() => go('dashboard')}>← Back to Overview</button></div>
              <form className="panel profile-form" onSubmit={saveProfile}>
                <div className="profile-avatar"><UserRound size={28}/></div>
                <label>Display name *<input type="text" maxLength={60} value={profileName} onChange={e => setProfileName(e.target.value)} placeholder="Enter your name" required /></label>
                <label>Contact email<input type="email" value={contactEmail} onChange={e => setContactEmail(e.target.value)} placeholder="name@example.com" /><small>This can be edited independently. It does not change your sign-in email ({user?.email || 'managed by your sign-in provider'}).</small></label>
                <label>Date of birth <input type="date" max={today()} value={profileDob} onChange={e => setProfileDob(e.target.value)} /><small>Optional. Used only as a profile detail.</small></label>
                <section className="profile-password-note"><strong>Password</strong><p>This app uses AppDeploy sign-in (such as Google, Apple, or email link). It does not store or manage a separate app password, so password changes must be made with your sign-in provider, if that provider supports passwords.</p></section>
                {err && <p className="error" role="alert">{err}</p>}
                <div className="form-actions"><button type="button" className="secondary" onClick={() => go('dashboard')}>Cancel</button><button type="submit" className="primary" disabled={profileSaving}>{profileSaving ? 'Saving…' : 'Save profile'}</button></div>
              </form>
            </>
          )}
          {page === 'dashboard' && (
            <>
              <div className="heading">
                <div>
                  <small>YOUR FINANCIAL SNAPSHOT</small>
                  <h1>
                    Good to see you, <em>{name.split(' ')[0]}.</em>
                  </h1>
                  <p>Your spending at a glance.</p>
                </div>
                <button className="primary" onClick={() => go('record')}>
                  <Plus /> Record an expense
                </button>
              </div>
              <div className="stats dashboard-stats">
                <article className="stat featured">
                  <small>TOTAL RECORDED SPEND</small>
                  <h2>{money(total)}</h2>
                  <p>{expenseItems.length} saved expenses</p>
                </article>
                <article className="stat">
                  <small>THIS MONTH</small>
                  <h2>{money(month)}</h2>
                  <p>
                    {new Date().toLocaleDateString('en-IN', {
                      month: 'long',
                      year: 'numeric',
                    })}
                  </p>
                </article>                <article className="stat">
                </article><article className="stat">
                  <small>AVERAGE EXPENSE</small>
                  <h2>{money(expenseItems.length ? total / expenseItems.length : 0)}</h2>
                  <p>Per saved expense</p>
                </article>
              </div>
              <section className="panel overview-chart-panel">
                <div className="panel-heading overview-chart-heading">
                  <div>
                    <small>SPENDING PATTERN</small>
                    <h2>Where your money goes</h2>
                    <p>Compare spending by category for the selected period.</p>
                  </div>
                  <div className="overview-filters report-controls">
                    <label>View By
                      <select value={reportViewBy} onChange={e => setReportViewBy(e.target.value as 'Day' | 'Month' | 'Quarter' | 'Year')}>
                        <option>Day</option><option>Month</option><option>Quarter</option><option>Year</option>
                      </select>
                    </label>
                    {reportViewBy === 'Day' && <label>Select day from calendar<input type="date" value={reportDate} onChange={e => setReportDate(e.target.value)} /></label>}
                    {reportViewBy === 'Month' && <label>Select month<input type="month" value={reportMonth} onChange={e => setReportMonth(e.target.value)} /></label>}
                    {(reportViewBy === 'Quarter' || reportViewBy === 'Year') && <label>Select year
                      <select value={reportYear} onChange={e => setReportYear(e.target.value)}>{Array.from({length: 21}, (_, i) => new Date().getFullYear() - 10 + i).map(y => <option key={y} value={String(y)}>{y}</option>)}</select>
                    </label>}
                    {reportViewBy === 'Quarter' && <label>Select quarter
                      <select value={reportQuarter} onChange={e => setReportQuarter(e.target.value)}><option value="1">Q1 (Jan–Mar)</option><option value="2">Q2 (Apr–Jun)</option><option value="3">Q3 (Jul–Sep)</option><option value="4">Q4 (Oct–Dec)</option></select>
                    </label>}
                  </div>
                </div>
                <div className="overview-period-summary">
                  <span>{viewRange.from} — {viewRange.to}</span>
                  <strong>{money(viewTotal)} total spending</strong>
                </div>
                {viewCategoryTotals.length ? (
                  <div className="overview-charts">
                    <section className="chart-card" aria-label="Spending by category chart">
                      <div className="chart-title"><h3>Spending by category</h3><label>Chart type
                        <select value={reportChartType} onChange={e => setReportChartType(e.target.value as 'Pie' | 'Doughnut' | 'Bar' | 'Line')}><option>Pie</option><option>Doughnut</option><option>Bar</option><option>Line</option></select>
                      </label></div>
                      {reportChartType === 'Pie' || reportChartType === 'Doughnut' ? <div className="report-pie-layout"><div className={'report-pie ' + (reportChartType === 'Doughnut' ? 'doughnut' : '')} role="img" aria-label="Spending by category pie chart" style={{background: 'conic-gradient(' + viewCategoryTotals.reduce((parts, entry, index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; const prev = viewCategoryTotals.slice(0,index).reduce((sum, item) => sum + item[1],0); const a = viewTotal ? prev / viewTotal * 100 : 0; const b = viewTotal ? (prev + entry[1]) / viewTotal * 100 : 0; return [...parts, colors[index % colors.length] + ' ' + a + '% ' + b + '%']; }, [] as string[]).join(', ') + ')'}} />
                        <div className="report-chart-legend">{viewCategoryTotals.map(([label, amount], index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; return <div className="report-legend-row" key={label}><span style={{background:colors[index % colors.length]}} /><strong>{label}</strong><b>{money(amount)}</b><small>{viewTotal ? Math.round(amount/viewTotal*100) : 0}%</small></div>; })}</div></div>
                      : <div className="report-visual-bars">{viewCategoryTotals.map(([label, amount], index) => <div className="report-visual-bar-row" key={label}><div><strong>{label}</strong><b>{money(amount)}</b></div><div className={reportChartType === 'Bar' ? 'report-bar' : 'report-line-track'}><span style={reportChartType === 'Bar' ? {width:(viewTotal ? amount/viewTotal*100 : 0)+'%', background:['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f'][index%8]} : {left:(viewCategoryTotals.length > 1 ? index/(viewCategoryTotals.length-1)*85 : 42)+'%',bottom:(viewTotal ? amount/viewTotal*85 : 0)+'%'}} /></div></div>)}</div>}
                    </section>
                    <section className="chart-card" aria-label="Bar chart of spending by sub-category">
                      <div className="chart-title"><h3>Top sub-categories</h3><small>BAR CHART</small></div>
                      <div className="bar-chart-list">
                        {viewSubcategoryTotals.slice(0, 8).map(([key, amount], index) => {
                          const [cat, sub] = key.split('||');
                          const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f'];
                          const maxAmount = viewSubcategoryTotals[0]?.[1] || 1;
                          return <div className="spend-bar-row" key={key}>
                            <div className="spend-bar-label"><span>{sub}</span><small>{cat}</small><strong>{money(amount)}</strong></div>
                            <div className="spend-bar-track"><span style={{ width: (amount / maxAmount * 100) + '%', background: colors[index % colors.length] }} /></div>
                          </div>;
                        })}
                      </div>
                    </section>
                  </div>
                ) : (
                  <div className="empty">
                    <h3>No spending in this period yet.</h3>
                    <p>Choose another date or record an expense to see your spending charts.</p>
                    <button className="primary" onClick={() => go('record')}><Plus /> Record an expense</button>
                  </div>
                )}
              </section>
              <section className="panel">
                <div className="panel-heading">
                  <div>
                    <small>LATEST ACTIVITY</small>
                    <h2>Recent records</h2>
                  </div>
                  <button className="link" onClick={() => go('show')}>
                    Show all →
                  </button>
                </div>
                {items.length === 0 ? (
                  <div className="empty">
                    <h3>Your records start here.</h3>
                    <p>Add your first expense to see where your money goes.</p>
                    <button className="primary" onClick={() => go('record')}>
                      <Plus /> Record first expense
                    </button>
                  </div>
                ) : (
                  items
                    .slice()
                    .sort((a, b) => b.date.localeCompare(a.date))
                    .slice(0, 5)
                    .map(e => (
                      <div className="recent" key={e.id}>
                        <span className="cat-icon">{e.category[0]}</span>
                        <div>
                          <strong>{e.subCategory}</strong>
                          <small>
                            {e.category} · {e.date} {e.remarks}
                          </small>
                        </div>
                        <b>−{money(convertAmount(e.amount, e.currency || 'INR'))}</b>
                      </div>
                    ))
                )}
              </section>
              <div className="quick">
                <button onClick={() => go('record')}>
                  <Plus />
                  <span>
                    <strong>Record Data</strong>
                    <small>Add a new expense.</small>
                  </span>
                  →
                </button>
                <button onClick={() => go('show')}>
                  <FileSpreadsheet />
                  <span>
                    <strong>Fetch Data</strong>
                    <small>Review, filter, download.</small>
                  </span>
                  →
                </button>
              </div>
            </>
          )}
          {page === 'record' && (
            <>
              <div className="heading"><div><small>RECORD MULTIPLE TRANSACTIONS</small><h1>Record expenses.</h1><p>Add expenses one by one or import a spreadsheet, then review and save them together.</p></div><button className="secondary" onClick={() => go('show')}>← Back to Fetch Data</button></div>
              <form className="panel form batch-form" onSubmit={saveBatch}>
                <p className="batch-date-help">Set the date separately for each expense below. You can enter records from different days in the same session.</p>
                <div className="batch-title-row"><div><h2>Expense entries</h2><p>Add expenses with a date, category, sub-category, amount and optional remarks.</p></div><span className="batch-entry-count">{batchRows.length}/100 entries</span></div>
                <div className="batch-entry-list">{batchRows.map((row, index) => <section className="batch-entry-card" key={index}><div className="batch-entry-heading"><strong>Entry {index + 1}</strong>{batchRows.length > 1 && <button type="button" className="batch-remove" onClick={() => setBatchRows(rows => rows.filter((_, i) => i !== index))}><Trash2 size={15}/> Remove</button>}</div><div className="batch-entry-grid"><label className="batch-entry-date">Date *<input type="date" value={row.date} onChange={e => setBatchRows(rows => rows.map((item, i) => i === index ? { ...item, date: e.target.value } : item))} required /></label><label>Time *<input type="time" value={row.time} onChange={e => setBatchRows(rows => rows.map((item, i) => i === index ? { ...item, time: e.target.value } : item))} required /></label><label>Category *<button type="button" className="secondary batch-picker-trigger" onClick={() => setBatchPicker({ type: 'category', index })}><span>{(() => { const Icon = (categoryIconNames[row.category] && iconChoices[categoryIconNames[row.category]]) || categoryIcons[row.category] || iconChoices[suggestedIconName(row.category)] || Package; return <Icon size={18}/>; })()} {row.category}</span><span>Choose ▾</span></button></label><label>Sub-category *<button type="button" className="secondary batch-picker-trigger" onClick={() => setBatchPicker({ type: 'subcategory', index })}><span>{(() => { const iconName = subcategoryIconNames[row.subCategory]; const Icon = (iconName && iconChoices[iconName]) || subcategoryIcons[row.subCategory] || iconChoices[suggestedIconName(row.subCategory)] || Package; return <Icon size={18}/>; })()} {row.subCategory}</span><span>Choose ▾</span></button></label><label>Amount ({currency}) *<input type="number" min="0.01" step="0.01" placeholder="0.00" value={row.amount} onChange={e => setBatchRows(rows => rows.map((item, i) => i === index ? { ...item, amount: e.target.value } : item))} required /></label><label>Remarks (optional)<input type="text" maxLength={500} placeholder="What was this expense for?" value={row.remarks} onChange={e => setBatchRows(rows => rows.map((item, i) => i === index ? { ...item, remarks: e.target.value } : item))} /></label></div></section>)}</div>
                <div ref={batchEndRef} className="batch-actions-row">
                  <button type="button" className="batch-add-next" onClick={() => setBatchRows(rows => [...rows, newBatchEntry(rows[rows.length - 1]?.date || today())])} disabled={batchRows.length >= 100}><span className="batch-add-plus"><Plus size={24}/></span><strong>Add another entry</strong><small>{batchRows.length} of 100 entries added</small></button>
                  <label className="import-sheet-control"><input type="file" accept=".xlsx,.csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={importSpreadsheet} disabled={saving} /><span><Upload size={18}/> Import Excel / CSV</span><small>Saves expense rows directly to Fetch Data</small></label>
                </div>
                <div className="batch-summary"><span>{batchRows.length} {batchRows.length === 1 ? 'entry' : 'entries'} · {new Set(batchRows.map(row => row.date).filter(Boolean)).size} {new Set(batchRows.map(row => row.date).filter(Boolean)).size === 1 ? 'date' : 'dates'}</span><strong>Total: {money(batchRows.reduce((sum, row) => sum + (Number(row.amount) > 0 ? Number(row.amount) : 0), 0))}</strong></div>
                {err && <p className="error" role="alert">{err}</p>}
                <div className="form-actions"><button type="button" className="secondary" onClick={() => go('show')}>Cancel</button><button type="submit" className="primary" disabled={saving}>{saving ? 'Saving entries…' : 'Save all entries'}</button></div><p className="batch-footnote">The total is calculated automatically across all entries. Each entry is saved separately under its own selected date.</p>
                {batchPicker && <div className="picker-backdrop" role="presentation" onMouseDown={e => { if (e.target === e.currentTarget) setBatchPicker(null); }}><section className="picker-modal" role="dialog" aria-modal="true" aria-label={batchPicker.type === 'category' ? 'Choose a category' : 'Choose a sub-category'}><div className="picker-head"><div><small>PERSONALIZE YOUR RECORD</small><h3>{batchPicker.type === 'category' ? 'Choose a category' : 'Choose a sub-category'}</h3><p>{batchPicker.type === 'category' ? 'Select an existing category or create a new one.' : 'Select a sub-category for ' + batchRows[batchPicker.index]?.category + '.'}</p></div><button type="button" className="picker-close" onClick={() => setBatchPicker(null)} aria-label="Close">×</button></div><div className="picker-grid">{(batchPicker.type === 'category' ? Object.keys(cats) : (cats[batchRows[batchPicker.index]?.category] || cats.Other || [])).map(label => { const iconName = batchPicker.type === 'category' ? categoryIconNames[label] : subcategoryIconNames[label]; const Icon = (iconName && iconChoices[iconName]) || (batchPicker.type === 'category' ? categoryIcons[label] : subcategoryIcons[label]) || iconChoices[suggestedIconName(label)] || Package; const selected = batchPicker.type === 'category' ? batchRows[batchPicker.index]?.category === label : batchRows[batchPicker.index]?.subCategory === label; return <div key={label} className={'picker-option-wrap ' + (selected ? 'selected' : '')}><button type="button" className={'picker-option ' + (selected ? 'selected' : '')} onClick={() => { setBatchRows(rows => rows.map((item, i) => i === batchPicker.index ? (batchPicker.type === 'category' ? { ...item, category: label, subCategory: (cats[label] || ['Other'])[0] } : { ...item, subCategory: label }) : item)); setBatchPicker(null); }}><span className="picker-icon"><Icon size={23}/></span><strong>{label}</strong>{selected && <Check size={15} className="picker-check"/>}</button><div className="category-card-actions"><button type="button" aria-label={'Edit ' + label} title={batchPicker.type === 'category' ? 'Edit category' : 'Edit sub-category'} onClick={e => { e.stopPropagation(); if (batchPicker.type === 'category') void editCategory(label); else void editSubcategory(label, batchRows[batchPicker.index]?.category || ''); }}><Pencil size={17}/></button><button type="button" aria-label={'Delete ' + label} title={batchPicker.type === 'category' ? 'Delete category' : 'Delete sub-category'} onClick={e => { e.stopPropagation(); if (batchPicker.type === 'category') void deleteCategory(label); else void deleteSubcategory(label, batchRows[batchPicker.index]?.category || ''); }}><Trash2 size={17}/></button></div></div>; })}<button type="button" className="picker-option add-option" onClick={() => { setBatchManageIndex(batchPicker.index); setManageType(batchPicker.type); setNewName(''); setNewIcon('Package'); setIconSearch(''); setErr(''); setBatchPicker(null); }}><span className="picker-icon add-icon"><Plus size={24}/></span><strong>Add {batchPicker.type === 'category' ? 'category' : 'sub-category'}</strong></button></div><div className="picker-footer"><div className="picker-footer-actions"><button type="button" className="secondary" onClick={() => setBatchPicker(null)}>Cancel</button><button type="button" className="primary" onClick={() => setBatchPicker(null)}>Done</button></div></div></section></div>}
                {manageType && batchManageIndex !== null && <div className="picker-backdrop manage-backdrop" role="presentation" onMouseDown={e => { if (e.target === e.currentTarget && !categorySaving) { setManageType(null); setBatchManageIndex(null); } }}><section className="picker-modal manage-modal" role="dialog" aria-modal="true" aria-label={manageType === 'category' ? 'Add category' : 'Add sub-category'}><div className="picker-head"><div><small>MAKE IT YOURS</small><h3>Add {manageType === 'category' ? 'a category' : 'a sub-category'}</h3><p>{manageType === 'category' ? 'Create a new category for your expenses.' : 'Add a sub-category under ' + (batchRows[batchManageIndex]?.category || 'this category') + '.'}</p></div><button type="button" className="picker-close" disabled={categorySaving} onClick={() => { setManageType(null); setBatchManageIndex(null); }} aria-label="Close">×</button></div><label className="manage-label">Name<input autoFocus maxLength={50} value={newName} onChange={e => setNewName(e.target.value)} placeholder={manageType === 'category' ? 'e.g. Personal care' : 'e.g. Haircut'}/></label><small className="icon-picker-label">Choose an icon</small><input className="icon-search" value={iconSearch} onChange={e => setIconSearch(e.target.value)} placeholder="Search icons (e.g. sports, chocolate, groceries)" aria-label="Search icons"/><div className="icon-choice-grid">{Object.entries(iconChoices).filter(([iconName]) => iconName.toLowerCase().includes(iconSearch.trim().toLowerCase())).map(([iconName, Icon]) => <button type="button" key={iconName} className={'icon-choice ' + (newIcon === iconName ? 'selected' : '')} title={iconName} aria-label={iconName} onClick={() => setNewIcon(iconName)}><Icon size={20}/></button>)}</div>{err && <p className="error manage-error">{err}</p>}<div className="picker-footer"><button type="button" className="secondary" disabled={categorySaving} onClick={() => { setManageType(null); setBatchManageIndex(null); }}>Cancel</button><button type="button" className="primary" disabled={categorySaving || !newName.trim()} onClick={addCustomItem}>{categorySaving ? 'Saving…' : <><Plus size={16}/> Add {manageType === 'category' ? 'category' : 'sub-category'}</>}</button></div></section></div>}
              </form>
            </>
          )}
          {page === 'modify' && (
            <>
              <div className="heading">
                <div>
                  <small>
                    {page === 'record'
                      ? 'CAPTURE THE DETAILS'
                      : 'KEEP YOUR RECORDS ACCURATE'}
                  </small>
                  <h1>
                    {page === 'record'
                      ? 'Record an expense.'
                      : 'Modify a record.'}
                  </h1>
                  <p>Keep your spending records clear and up to date.</p>
                </div>
                <button className="secondary" onClick={() => go('show')}>
                  ← Back to Fetch Data
                </button>
              </div>
              <form className="panel form" onSubmit={save}>
                <h2>
                  {page === 'record'
                    ? 'Expense details'
                     : 'Edit expense details'}
                </h2>
                <p>Fields marked * are required.</p>
                {picker && (
                  <div className="picker-backdrop" role="presentation" onMouseDown={e => {
                    if (e.target === e.currentTarget) setPicker(null);
                  }}>
                    <section className="picker-modal" role="dialog" aria-modal="true" aria-label={picker === 'category' ? 'Choose a category' : 'Choose a sub-category'}>
                      <div className="picker-head">
                        <div>
                          <small>PERSONALIZE YOUR RECORD</small>
                          <h3>{picker === 'category' ? 'Choose a category' : 'Choose a sub-category'}</h3>
                          <p>{picker === 'category' ? 'Pick the icon that best describes this expense.' : 'Choose a more specific type of expense.'}</p>
                        </div>
                        <button type="button" className="picker-close" onClick={() => setPicker(null)} aria-label="Close">×</button>
                      </div>
                      <div className="picker-grid">
                        {(picker === 'category' ? Object.keys(cats) : (cats[form.category] || cats.Other || [])).map(label => {
                          const iconName = picker === 'category' ? categoryIconNames[label] : subcategoryIconNames[label];
                          const Icon = (iconName && iconChoices[iconName]) || (picker === 'category' ? categoryIcons[label] : subcategoryIcons[label]) || iconChoices[suggestedIconName(label)] || Package;
                          const selected = picker === 'category' ? form.category === label : form.subCategory === label;
                          return (
                            <div key={label} className={'picker-option-wrap ' + (selected ? 'selected' : '')}>
                            <button type="button" className={'picker-option ' + (selected ? 'selected' : '')} onClick={() => {
                              if (picker === 'category') setForm({ ...form, category: label, subCategory: (cats[label] || ['Other'])[0] });
                              else setForm({ ...form, subCategory: label });
                              setPicker(null);
                            }}>
                              <span className="picker-icon"><Icon size={23} /></span>
                              <strong>{label}</strong>
                              {selected && <Check size={15} className="picker-check" />}
                            </button>
                            <div className="category-card-actions"><button type="button" aria-label={'Edit ' + label} title={picker === 'category' ? 'Edit category' : 'Edit sub-category'} onClick={e => { e.stopPropagation(); if (picker === 'category') void editCategory(label); else void editSubcategory(label, form.category); }}><Pencil size={17}/></button><button type="button" aria-label={'Delete ' + label} title={picker === 'category' ? 'Delete category' : 'Delete sub-category'} onClick={e => { e.stopPropagation(); if (picker === 'category') void deleteCategory(label); else void deleteSubcategory(label, form.category); }}><Trash2 size={17}/></button></div>
                            </div>
                          );
                        })}
                        <button type="button" className="picker-option add-option" onClick={() => {
                          setManageType(picker);
                          setNewName('');
                          setNewIcon('Package');
                          setIconSearch('');
                          setErr('');
                        }}>
                          <span className="picker-icon add-icon"><Plus size={24} /></span>
                          <strong>Add {picker === 'category' ? 'category' : 'sub-category'}</strong>
                        </button>
                      </div>
                      <div className="picker-footer"><div className="picker-footer-actions">{picker === 'subcategory' && <button type="button" className="secondary" onClick={() => setPicker('category')}>← Change category</button>}<button type="button" className="secondary" onClick={() => setPicker(null)}>Cancel</button><button type="button" className="primary" onClick={() => setPicker(null)}>Done</button></div></div>
                    </section>
                  </div>
                )}
                {manageType && (
                  <div className="picker-backdrop manage-backdrop" role="presentation" onMouseDown={e => {
                    if (e.target === e.currentTarget && !categorySaving) setManageType(null);
                  }}>
                    <section className="picker-modal manage-modal" role="dialog" aria-modal="true" aria-label={manageType === 'category' ? 'Add category' : 'Add sub-category'}>
                      <div className="picker-head">
                        <div>
                          <small>MAKE IT YOURS</small>
                          <h3>Add {manageType === 'category' ? 'a category' : 'a sub-category'}</h3>
                          <p>{manageType === 'category' ? 'Create a new category for your expenses.' : 'Add a sub-category under ' + form.category + '.'}</p>
                        </div>
                        <button type="button" className="picker-close" disabled={categorySaving} onClick={() => setManageType(null)} aria-label="Close">×</button>
                      </div>
                      <label className="manage-label">Name
                        <input autoFocus maxLength={50} value={newName} onChange={e => setNewName(e.target.value)} placeholder={manageType === 'category' ? 'e.g. Personal care' : 'e.g. Haircut'} />
                      </label>
                      <small className="icon-picker-label">Choose an icon</small>
                      <input className="icon-search" value={iconSearch} onChange={e => setIconSearch(e.target.value)} placeholder="Search icons (e.g. sports, chocolate, groceries)" aria-label="Search icons" />
                      <div className="icon-choice-grid">
                        {Object.entries(iconChoices).filter(([iconName]) => iconName.toLowerCase().includes(iconSearch.trim().toLowerCase())).map(([iconName, Icon]) => (
                          <button type="button" key={iconName} className={'icon-choice ' + (newIcon === iconName ? 'selected' : '')} title={iconName} aria-label={iconName} onClick={() => setNewIcon(iconName)}>
                            <Icon size={20} />
                          </button>
                        ))}
                      </div>
                      {err && <p className="error manage-error">{err}</p>}
                      <div className="picker-footer">
                        <button type="button" className="secondary" disabled={categorySaving} onClick={() => setManageType(null)}>Cancel</button>
                        <button type="button" className="primary" disabled={categorySaving || !newName.trim()} onClick={addCustomItem}>{categorySaving ? 'Saving…' : <><Plus size={16} /> Add {manageType === 'category' ? 'category' : 'sub-category'}</>}</button>
                      </div>
                    </section>
                  </div>
                )}
                <div className="form-grid">
                  <label>
                    Date *
                    <input type="date" value={form.date} onChange={e => setForm({ ...form, date: e.target.value })} required />
                  </label>
                  <label>
                    Time *
                    <input type="time" value={form.time} onChange={e => setForm({ ...form, time: e.target.value })} required />
                  </label>
                  <label>
                    Amount ({currency}) *
                    <input
                      type="number"
                      min="0.01"
                      step="0.01"
                      placeholder="0.00"
                      value={form.amount}
                      onChange={e =>
                        setForm({ ...form, amount: e.target.value })
                      }
                      required
                    />
                  </label>
                  <label>
                    Category *
                    <button type="button" className="picker-trigger" onClick={() => setPicker('category')}>
                      {(() => { const Icon = (categoryIconNames[form.category] && iconChoices[categoryIconNames[form.category]]) || categoryIcons[form.category] || iconChoices[suggestedIconName(form.category)] || Package; return <Icon size={21} />; })()}
                      <span>{form.category}</span><small>Choose category</small><ArrowRight size={16}/>
                    </button>
                  </label>
                  <label>
                    Sub-category *
                    <button type="button" className="picker-trigger" onClick={() => setPicker('subcategory')}>
                      {(() => { const Icon = (subcategoryIconNames[form.subCategory] && iconChoices[subcategoryIconNames[form.subCategory]]) || subcategoryIcons[form.subCategory] || iconChoices[suggestedIconName(form.subCategory)] || WalletCards; return <Icon size={21} />; })()}
                      <span>{form.subCategory}</span><small>Choose sub-category</small><ArrowRight size={16}/>
                    </button>
                  </label>
                  <label className="full">
                    Remarks (optional)
                    <textarea
                      rows={3}
                      maxLength={500}
                      placeholder="What was this expense for?"
                      value={form.remarks}
                      onChange={e =>
                        setForm({ ...form, remarks: e.target.value })
                      }
                    />
                  </label>
                </div>
                <div className="form-actions">
                  <button
                    type="button"
                    className="secondary"
                    onClick={() => go('show')}
                  >
                    Cancel
                  </button>
                  <button type="submit" className="primary" disabled={saving}>
                    {saving
                      ? 'Saving…'
                      : page === 'record'
                        ? 'Save expense'
                        : 'Save changes'}
                  </button>
                </div>
              </form>
            </>
          )}
          {page === 'show' && (
            <>
              <div className="heading">
                <div>
                  <small>YOUR MONEY, IN BLACK AND WHITE</small>
                  <h1>All your records.</h1>
                  <p>Search, filter, edit, or download records.</p>
                </div>
                <button className="primary" onClick={() => go('record')}>
                  <Plus /> Record Data
                </button>
              </div>
              <div className="download-summary">
                <div>
                  <small>TOTAL EXPENSES SHOWN</small>
                  <strong>
                    {money(shown.reduce((s, e) => s + convertAmount(e.amount, e.currency || 'INR'), 0))}
                  </strong>
                </div>
                <div>
                  <small>RECORDS SHOWN</small>
                  <strong>
                    {shown.length} / {items.length}
                  </strong>
                </div>
                <button
                  className="primary"
                  disabled={!shown.length}
                  onClick={download}
                >
                  <Download /> Download CSV
                </button>
              </div>
              <section className={'panel records ' + (categoryFilterOpen ? 'category-filter-open' : '')}>
                <div className="filters">
                  <label className="search">
                    <Search />
                    <input
                      placeholder="Search records…"                      value={query}
                      onChange={e => setQuery(e.target.value)}
                    />
                  </label>
                  <details className="multi-category-filter" onToggle={e => setCategoryFilterOpen(e.currentTarget.open)}>
                    <summary title={selectedCategories.length ? selectedCategories.join(', ') : 'All categories'}>
                      {selectedCategories.length === 0
                        ? 'All categories'
                        : selectedCategories.length <= 2
                          ? selectedCategories.join(', ')
                          : selectedCategories.length + ' categories selected'}
                    </summary>
                    <div className="multi-category-menu">
                      <div className="multi-category-actions">
                        <button type="button" onClick={() => setSelectedCategories(Object.keys(cats))}>Select all</button>
                        <button type="button" onClick={() => setSelectedCategories([])}>Clear selection</button>
                      </div>
                      <div className="multi-category-options">
                        {Object.keys(cats).map(c => (
                          <label key={c}>
                            <input
                              type="checkbox"
                              checked={selectedCategories.includes(c)}
                              onChange={e => setSelectedCategories(current => e.target.checked
                                ? [...current, c]
                                : current.filter(selected => selected !== c))}
                            />
                            <span>{c}</span>
                          </label>
                        ))}
                      </div>
                    </div>
                  </details>
                  <label>
                    From{' '}
                    <input
                      type="date"
                      value={from}
                      onChange={e => setFrom(e.target.value)}
                    />
                  </label>
                  <label>
                    To{' '}
                    <input
                      type="date"
                      min={from || undefined}
                      value={to}
                      onChange={e => setTo(e.target.value)}
                    />
                  </label>
                  <button
                    className="link"
                    onClick={() => {
                      setQuery('');
                      setSelectedCategories([]);
                      setFrom('');
                      setTo('');
                    }}
                  >
                    Clear
                  </button>
                </div>
                <div className="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>DATE &amp; TIME</th>
                        <th>CATEGORY</th>
                        <th>SUB-CATEGORY / REMARKS</th>
                        <th className="right">AMOUNT</th>
                        <th>ACTIONS</th>
                      </tr>
                    </thead>
                    <tbody>
                      {pageShown.map(e => (
                        <tr key={e.id} className="record-row expense">
                          <td><strong>{e.date}</strong><small className="remark">{formatExpenseTime(resolveExpenseTime(e)) || 'Time not recorded'}</small></td>
                          <td>{e.category}</td>
                          <td>
                            <strong>{e.subCategory}</strong>
                            <small className="remark">{e.remarks || '—'}</small>
                          </td>
                          <td className="right amount">{money(convertAmount(e.amount, e.currency || 'INR'))}</td>
                          <td>
                            <div className="row-actions">
                              <button title="Modify" onClick={() => edit(e)}>
                                <Pencil />
                              </button>
                              <button title="Delete" onClick={() => remove(e)}>
                                <Trash2 />
                              </button>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {!shown.length && (
                    <div className="empty">
                      <h3>
                        {items.length
                          ? 'No matching records.'
                          : 'No records yet.'}
                      </h3>
                      <p>
                        {items.length
                          ? 'Try changing your filters.'
                          : 'Your saved expenses will appear here.'}
                      </p>
                      {!items.length && (
                        <button
                          className="primary"
                          onClick={() => go('record')}
                        >
                          Record first expense
                        </button>
                      )}
                    </div>
                  )}
                </div>
                <div className="table-foot">
                  Showing {firstVisibleRecord}–{lastVisibleRecord} of {shown.length} matching records{' '}
                  <span>· 20 records per page</span>
                </div>
                <nav className="records-pagination" aria-label="Fetch Data pages">
                  <button type="button" className="secondary page-arrow" onClick={() => setFetchPage(page => Math.max(1, page - 1))} disabled={fetchPage <= 1} aria-label="Previous page">←</button>
                  <span>Page <strong>{fetchPage}</strong> of <strong>{totalFetchPages}</strong></span>
                  <button type="button" className="secondary page-arrow" onClick={() => setFetchPage(page => Math.min(totalFetchPages, page + 1))} disabled={fetchPage >= totalFetchPages} aria-label="Next page">→</button>
                </nav>
              </section>
              <div className="export-hint">
                <FileSpreadsheet />
                <span>
                  <strong>Need a copy for Excel or Google Sheets?</strong>
                  <small>
                    CSV downloads the currently filtered records with headers.
                  </small>
                </span>
                <button disabled={!shown.length} onClick={download}>
                  Download →
                </button>
              </div>
            </>
          )}
          {page === 'reports' && (
            <>
              <div className="heading">
                <div>
                  <small>UNDERSTAND YOUR SPENDING</small>
                  <h1>Spending reports.</h1>
                  <p>See where your money goes by day, month, quarter, or year.</p>
                </div>
                <button className="primary" onClick={downloadReport} disabled={!viewItems.length}>
                  <Download /> Download report CSV
                </button>
              </div>
              <section className="panel report-controls">
                <label>View By
                  <select value={reportViewBy} onChange={e => setReportViewBy(e.target.value as 'Day' | 'Month' | 'Quarter' | 'Year')}>
                    <option>Day</option><option>Month</option><option>Quarter</option><option>Year</option>
                  </select>
                </label>
                {reportViewBy === 'Day' && <label>Select day from calendar<input type="date" value={reportDate} onChange={e => setReportDate(e.target.value)} /></label>}
                {reportViewBy === 'Month' && <label>Select month<input type="month" value={reportMonth} onChange={e => setReportMonth(e.target.value)} /></label>}
                {(reportViewBy === 'Quarter' || reportViewBy === 'Year') && <label>Select year
                  <select value={reportYear} onChange={e => setReportYear(e.target.value)}>{Array.from({length: 21}, (_, i) => new Date().getFullYear() - 10 + i).map(y => <option key={y} value={String(y)}>{y}</option>)}</select>
                </label>}
                {reportViewBy === 'Quarter' && <label>Select quarter
                  <select value={reportQuarter} onChange={e => setReportQuarter(e.target.value)}><option value="1">Q1 (Jan–Mar)</option><option value="2">Q2 (Apr–Jun)</option><option value="3">Q3 (Jul–Sep)</option><option value="4">Q4 (Oct–Dec)</option></select>
                </label>}
                <div className="report-range"><small>REPORTING RANGE</small><strong>{viewRange.from} — {viewRange.to}</strong></div>
              </section>
              <div className="stats report-stats">
                <article className="stat featured"><small>TOTAL SPENDING</small><h2>{money(viewTotal)}</h2><p>{viewItems.length} expense records · {currency}</p></article>
                <article className="stat"><small>CATEGORIES</small><h2>{viewCategoryTotals.length}</h2><p>Categories with spending</p></article>
                <article className="stat"><small>SUB-CATEGORIES</small><h2>{viewSubcategoryTotals.length}</h2><p>Spending groups</p></article>
              </div>
              <section className="panel report-panel report-visual-panel">
                <div className="panel-heading"><div><small>VISUAL REPORT</small><h2>Spending by category</h2></div>
                  <label>Chart type<select value={reportChartType} onChange={e => setReportChartType(e.target.value as 'Pie' | 'Doughnut' | 'Bar' | 'Line')}><option>Pie</option><option>Doughnut</option><option>Bar</option><option>Line</option></select></label>
                </div>
                {viewCategoryTotals.length ? (reportChartType === 'Pie' || reportChartType === 'Doughnut' ? <div className="report-pie-layout"><div className={'report-pie ' + (reportChartType === 'Doughnut' ? 'doughnut' : '')} role="img" aria-label="Spending by category pie chart" style={{background: 'conic-gradient(' + viewCategoryTotals.reduce((parts, entry, index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; const prev = viewCategoryTotals.slice(0,index).reduce((sum, item) => sum + item[1],0); const a = viewTotal ? prev / viewTotal * 100 : 0; const b = viewTotal ? (prev + entry[1]) / viewTotal * 100 : 0; return [...parts, colors[index % colors.length] + ' ' + a + '% ' + b + '%']; }, [] as string[]).join(', ') + ')'}} />
                  <div className="report-chart-legend">{viewCategoryTotals.map(([label, amount], index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; return <div className="report-legend-row" key={label}><span style={{background:colors[index % colors.length]}} /><strong>{label}</strong><b>{money(amount)}</b><small>{viewTotal ? Math.round(amount/viewTotal*100) : 0}%</small></div>; })}</div></div>
                  : reportChartType === 'Bar' ? <div className="report-visual-bars">{viewCategoryTotals.map(([label, amount], index) => <div className="report-visual-bar-row" key={label}><div><strong>{label}</strong><b>{money(amount)}</b></div><div className="report-bar"><span style={{width:(viewTotal ? amount/viewTotal*100 : 0)+'%', background:['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f'][index%8]}} /></div></div>)}</div>
                  : <div className="report-visual-bars">{viewCategoryTotals.map(([label, amount], index) => <div className="report-visual-bar-row" key={label}><div><strong>{label}</strong><b>{money(amount)}</b></div><div className="report-line-track"><span style={{left:(viewCategoryTotals.length > 1 ? index/(viewCategoryTotals.length-1)*85 : 42)+'%',bottom:(viewTotal ? amount/viewTotal*85 : 0)+'%'}} /></div></div>)}</div>
                ) : <div className="empty"><h3>No spending in this period.</h3><p>Choose a different day, month, quarter, or year.</p></div>}
              </section>
              <div className="report-grid">
                <section className="panel report-panel">
                  <div className="panel-heading"><div><small>WHERE IT GOES</small><h2>By category</h2></div></div>
                  {viewCategoryTotals.length ? viewCategoryTotals.map(([label, amount]) => (
                    <div className="report-row" key={label}><div className="report-row-label"><strong>{label}</strong><small>{viewTotal ? Math.round(amount / viewTotal * 100) : 0}% of spending</small></div><strong>{money(amount)}</strong><div className="report-bar"><span style={{ width: (viewTotal ? amount / viewTotal * 100 : 0) + '%' }} /></div></div>
                  )) : <div className="empty"><p>No category totals to show.</p></div>}
                </section>
                <section className="panel report-panel">
                  <div className="panel-heading"><div><small>MORE DETAIL</small><h2>By sub-category</h2></div></div>
                  {viewSubcategoryTotals.length ? <div className="table-wrap"><table><thead><tr><th>CATEGORY</th><th>SUB-CATEGORY</th><th className="right">TOTAL ({currency})</th></tr></thead><tbody>{viewSubcategoryTotals.map(([key, amount]) => { const [cat, sub] = key.split('||'); return <tr key={key}><td>{cat}</td><td>{sub}</td><td className="right amount">{money(amount)}</td></tr>; })}</tbody></table></div> : <div className="empty"><p>No sub-category totals to show yet.</p></div>}
                </section>
              </div>
              <p className="report-note">Amounts are stored in the currency used when recorded. Display totals, charts, and CSV exports use the selected display currency and available exchange rates. Quarter labels follow the calendar year: Q1 January–March through Q4 October–December.</p>
            </>
          )}
          {page === 'quickview' && (
            <>
              <div className="heading quickview-heading">
                <div>
                  <small>YOUR EXPENSES, AT A GLANCE</small>
                  <h1>Expenses <em>Quick View.</em></h1>
                  <p>Explore your spending by month, fiscal quarter, half-year, or financial year.</p>
                </div>
                <div className="quickview-actions"><button className="secondary" onClick={() => go('reports')}><FileSpreadsheet /> Open detailed Reports</button><button className="primary" onClick={() => downloadPeriodEntries(quickViewItems, quickViewBy, quickViewRange.from, quickViewRange.to)} disabled={!quickViewItems.length}><Download /> Download Excel-compatible CSV</button></div>
              </div>
              <section className="panel quickview-controls">
                <label>View By
                  <select value={quickViewBy} onChange={e => setQuickViewBy(e.target.value as 'Month' | 'Quarter' | 'Half-Year' | 'Year')}>
                    <option value="Month">Month-wise</option><option value="Quarter">Quarter-wise</option><option value="Half-Year">Half-year-wise</option><option value="Year">Year-wise</option>
                  </select>
                </label>
                {quickViewBy === 'Month' && <label>Select month<input type="month" value={quickViewMonth} onChange={e => setQuickViewMonth(e.target.value)} /></label>}
                {quickViewBy !== 'Month' && <label>{quickViewBy === 'Quarter' ? 'Select calendar year' : 'Select financial year'}
                  <select value={quickViewYear} onChange={e => setQuickViewYear(e.target.value)}>{Array.from({length: 21}, (_, i) => new Date().getFullYear() - 10 + i).map(y => <option key={y} value={String(y)}>{quickViewBy === 'Quarter' ? y : y + '/' + (y + 1)}</option>)}</select>
                </label>}
                {quickViewBy === 'Quarter' && <label>Select quarter
                  <select value={quickViewQuarter} onChange={e => setQuickViewQuarter(e.target.value)}><option value="1">Q1 (Jan–Mar)</option><option value="2">Q2 (Apr–Jun)</option><option value="3">Q3 (Jul–Sep)</option><option value="4">Q4 (Oct–Dec)</option></select>
                </label>}
                {quickViewBy === 'Half-Year' && <label>Select half-year
                  <select value={quickViewHalf} onChange={e => setQuickViewHalf(e.target.value)}><option value="1">H1 (Apr–Sep)</option><option value="2">H2 (Oct–Mar)</option></select>
                </label>}
                <div className="quickview-range"><small>SELECTED PERIOD</small><strong>{quickViewRange.from} — {quickViewRange.to}</strong></div>
              </section>
              <div className="stats report-stats quickview-stats">
                <article className="stat featured"><small>TOTAL EXPENSES</small><h2>{money(quickViewTotal)}</h2><p>{quickViewItems.length} records · {currency}</p></article>
                <article className="stat"><small>CATEGORIES</small><h2>{quickViewCategoryTotals.length}</h2><p>Categories with spending</p></article>
                <article className="stat"><small>AVERAGE RECORD</small><h2>{money(quickViewItems.length ? quickViewTotal / quickViewItems.length : 0)}</h2><p>For this selected period</p></article>
              </div>
              <section className="panel report-panel report-visual-panel quickview-visual-panel">
                <div className="panel-heading"><div><small>RAINBOW SPENDING VISUAL</small><h2>Spending by category</h2></div>
                  <label>Chart type<select value={reportChartType} onChange={e => setReportChartType(e.target.value as 'Pie' | 'Doughnut' | 'Bar' | 'Line')}><option>Pie</option><option>Doughnut</option><option>Bar</option><option>Line</option></select></label>
                </div>
                {quickViewCategoryTotals.length ? (reportChartType === 'Pie' || reportChartType === 'Doughnut' ? <div className="report-pie-layout"><div className={'report-pie chart-3d ' + (reportChartType === 'Doughnut' ? 'doughnut' : '')} role="img" aria-label="Expenses Quick View pie chart" style={{background: 'conic-gradient(' + quickViewCategoryTotals.reduce((parts, entry, index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; const prev = quickViewCategoryTotals.slice(0,index).reduce((sum, item) => sum + item[1],0); const a = quickViewTotal ? prev / quickViewTotal * 100 : 0; const b = quickViewTotal ? (prev + entry[1]) / quickViewTotal * 100 : 0; return [...parts, colors[index % colors.length] + ' ' + a + '% ' + b + '%']; }, [] as string[]).join(', ') + ')'}} />
                  <div className="report-chart-legend">{quickViewCategoryTotals.map(([label, amount], index) => { const colors = ['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f']; return <div className="report-legend-row" key={label}><span style={{background:colors[index % colors.length]}} /><strong>{label}</strong><b>{money(amount)}</b><small>{quickViewTotal ? Math.round(amount/quickViewTotal*100) : 0}%</small></div>; })}</div></div>
                  : <div className="report-visual-bars rainbow-bars">{quickViewCategoryTotals.map(([label, amount], index) => <div className="report-visual-bar-row" key={label}><div><strong>{label}</strong><b>{money(amount)}</b></div><div className={reportChartType === 'Bar' ? 'report-bar chart-bar-3d' : 'report-line-track chart-line-3d'}><span style={reportChartType === 'Bar' ? {width:(quickViewTotal ? amount/quickViewTotal*100 : 0)+'%', background:['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f'][index%10]} : {left:(quickViewCategoryTotals.length > 1 ? index/(quickViewCategoryTotals.length-1)*85 : 42)+'%',bottom:(quickViewTotal ? amount/quickViewTotal*85 : 0)+'%', background:['#2563eb', '#0f766e', '#d97706', '#64748b', '#7c3aed', '#0891b2', '#be123c', '#4d7c0f'][index%10]}} /></div></div>)}</div>
                ) : <div className="empty"><h3>No expenses in this period yet.</h3><p>Choose another month or financial period, or record an expense to see your chart.</p><button className="primary" onClick={() => go('record')}><Plus /> Record an expense</button></div>}
              </section>
              <p className="report-note">Quarter periods use calendar years (Q4 October–December); half-year and year periods use the financial year (1 April–31 March). Download includes one row per expense.</p>
            </>
          )}
          <footer>
            $-TRACKER · PERSONAL FINANCE, MADE CLEAR · KEEP EVERY RUPEE
            ACCOUNTED FOR
          </footer>
        </div>
      </main>
    </div>
  );
}
function WalletIcon() {
  return <CircleDollarSign />;
}
