import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ArrowDownToLine, ArrowLeft, ArrowUpLeft, BadgePercent, Bell, Boxes,
  Check, ChevronDown, CircleAlert, CircleCheck, ClipboardList, Download,
  ExternalLink, FileSpreadsheet, Heart, LayoutDashboard, Leaf, Menu,
  MessageCircle, Minus, Package, Pencil, Plus, Printer, Search, Settings,
  ShoppingBag, ShoppingBasket, Sparkles, Trash2, TrendingDown, TrendingUp,
  WandSparkles, X,
} from 'lucide-react';

const sampleProducts = [
  { id: 'p-101', name: 'كنافة نابلسية بالجبنة', category: 'الكنافة', price: 38, stock: 8, minStock: 5, image: '/images/kunafa.jpg', description: 'خيوط ذهبية مقرمشة، قلب غني بالجبنة، وقطرنا الخاص.' },
  { id: 'p-102', name: 'كنافة عش البلبل بالفستق', category: 'الكنافة', price: 46, stock: 3, minStock: 6, image: '/images/assorted-kunafa.jpg', description: 'لقيمات صغيرة محشوة بالفستق ومحمّرة بعناية.' },
  { id: 'p-103', name: 'بقلاوة بالفستق الحلبي', category: 'البقلاوة', price: 52, stock: 12, minStock: 5, image: '/images/baklava.jpg', description: 'طبقات رقيقة وهشّة مع فستق حلبي وقطر خفيف.' },
  { id: 'p-104', name: 'بوكس ضيافة شرقية', category: 'بوكسات الهدايا', price: 89, stock: 2, minStock: 4, image: '/images/arabic-sweets.jpg', description: 'تشكيلة من أجمل النكهات في صندوق يليق بالهدية.' },
  { id: 'p-105', name: 'معمول تمر فاخر', category: 'المعمول', price: 32, stock: 0, minStock: 4, image: '/images/arabic-sweets.jpg', description: 'عجينة هشة محشوة بتمر الخلاص الفاخر.' },
  { id: 'p-106', name: 'ماكرون فانيلا وتوت', category: 'الشوكولاتة والماكرون', price: 28, stock: 14, minStock: 6, image: '/images/macarons.jpg', description: 'قشرة خفيفة وحشوة كريمية بنكهة الفانيلا والتوت.' },
  { id: 'p-107', name: 'ترافل شوكولاتة داكنة', category: 'الشوكولاتة والماكرون', price: 36, stock: 7, minStock: 5, image: '/images/chocolate-macarons.jpg', description: 'شوكولاتة بلجيكية بطعم غني ولمسة كاكاو ناعمة.' },
  { id: 'p-108', name: 'صينية بقلاوة مشكلة', category: 'البقلاوة', price: 74, stock: 4, minStock: 4, image: '/images/assorted-kunafa.jpg', description: 'تشكيلة مشاركة تجمع الفستق والكاجو واللوز.' },
];

const categoryArtwork = {
  'الكنافة': '/images/kunafa.jpg',
  'البقلاوة': '/images/baklava.jpg',
  'المعمول': '/images/arabic-sweets.jpg',
  'الشوكولاتة والماكرون': '/images/chocolate-macarons.jpg',
  'بوكسات الهدايا': '/images/arabic-sweets.jpg',
};
const coupons = { SUKKAR10: { rate: 0.1, minimum: 0 }, MARHABA15: { rate: 0.15, minimum: 100 } };
const money = (value) => new Intl.NumberFormat('ar-SA', { style: 'currency', currency: 'SAR', maximumFractionDigits: 0 }).format(value);
const readStore = (key, fallback) => {
  try { const item = localStorage.getItem(key); return item ? JSON.parse(item) : fallback; }
  catch { return fallback; }
};
const localDigits = (phone) => {
  let digits = String(phone || '').replace(/\D/g, '');
  if (digits.startsWith('00')) digits = digits.slice(2);
  if (digits.startsWith('0')) digits = `966${digits.slice(1)}`;
  else if (digits && !digits.startsWith('966')) digits = `966${digits}`;
  return digits;
};
const orderNumber = () => `SK-${String(Date.now()).slice(-7)}`;
const asset = (path) => `${import.meta.env.BASE_URL}${String(path).replace(/^\//, '')}`;

function Brand({ compact = false }) {
  return <span className={`brand ${compact ? 'brand-compact' : ''}`}>
    <span className="brand-mark" aria-hidden="true"><svg viewBox="0 0 40 40"><path d="M20 4c2.8 5.4 9.5 8.8 9.5 16.1a9.5 9.5 0 0 1-19 0C10.5 12.8 17.2 9.4 20 4Z"/><path d="M15.7 20c1.6 2.5 6.1 2.7 8.5 0m-4.2-9.6c.5 2 2.2 3.4 3.8 4.6"/></svg></span>
    <span className="brand-word">سُكّر<span className="brand-period">.</span></span>
    {!compact && <span className="brand-caption">حكاية حلوة</span>}
  </span>;
}

function App() {
  const [products, setProducts] = useState(() => readStore('sukkar-products-v1', sampleProducts));
  const [orders, setOrders] = useState(() => readStore('sukkar-orders-v1', []));
  const [ownerPhone, setOwnerPhone] = useState(() => readStore('sukkar-owner-phone-v1', ''));
  const [view, setView] = useState('shop');
  const [adminTab, setAdminTab] = useState('overview');
  const [category, setCategory] = useState('الكل');
  const [query, setQuery] = useState('');
  const [cart, setCart] = useState({});
  const [cartOpen, setCartOpen] = useState(false);
  const [toast, setToast] = useState('');
  const [couponInput, setCouponInput] = useState('');
  const [couponCode, setCouponCode] = useState('');
  const [invoice, setInvoice] = useState(null);
  const [productForm, setProductForm] = useState({ name: '', category: 'الكنافة', price: '', stock: '', minStock: '5' });
  const [editingProductId, setEditingProductId] = useState(null);
  const [mobileMenu, setMobileMenu] = useState(false);
  const [notificationPermission, setNotificationPermission] = useState(() => typeof Notification === 'undefined' ? 'unsupported' : Notification.permission);

  useEffect(() => { localStorage.setItem('sukkar-products-v1', JSON.stringify(products)); }, [products]);
  useEffect(() => { localStorage.setItem('sukkar-orders-v1', JSON.stringify(orders)); }, [orders]);
  useEffect(() => { localStorage.setItem('sukkar-owner-phone-v1', JSON.stringify(ownerPhone)); }, [ownerPhone]);
  useEffect(() => { if (!toast) return undefined; const timer = window.setTimeout(() => setToast(''), 3500); return () => window.clearTimeout(timer); }, [toast]);

  const categories = useMemo(() => ['الكل', ...new Set(products.map((item) => item.category))], [products]);
  const visibleProducts = useMemo(() => products.filter((item) => (category === 'الكل' || item.category === category) && `${item.name} ${item.category}`.includes(query.trim())), [products, category, query]);
  const lowStock = useMemo(() => products.filter((item) => item.stock <= item.minStock).sort((a, b) => a.stock - b.stock), [products]);
  const stockUnits = products.reduce((sum, item) => sum + Number(item.stock || 0), 0);
  const inventoryValue = products.reduce((sum, item) => sum + Number(item.stock || 0) * Number(item.price || 0), 0);
  const cartItems = Object.entries(cart).map(([id, quantity]) => ({ ...products.find((item) => item.id === id), quantity })).filter((item) => item.id);
  const subtotal = cartItems.reduce((sum, item) => sum + item.price * item.quantity, 0);
  const coupon = coupons[couponCode];
  const discount = coupon && subtotal >= coupon.minimum ? Math.round(subtotal * coupon.rate) : 0;
  const total = subtotal - discount;

  const goShop = () => { setView('shop'); setMobileMenu(false); window.scrollTo({ top: 0, behavior: 'smooth' }); };
  const goAdmin = (tab = 'overview') => { setView('admin'); setAdminTab(tab); setMobileMenu(false); window.scrollTo({ top: 0, behavior: 'smooth' }); };
  const showToast = (message) => setToast(message);
  const setQuantity = (id, amount) => setCart((previous) => {
    const next = { ...previous };
    if (amount <= 0) delete next[id];
    else next[id] = amount;
    return next;
  });
  const addToCart = (item) => {
    const alreadyInCart = cart[item.id] || 0;
    if (alreadyInCart >= item.stock) { showToast('الكمية المتوفرة من هذا الصنف أُضيفت إلى السلة بالفعل.'); return; }
    setQuantity(item.id, alreadyInCart + 1);
    setCartOpen(true);
    showToast('أُضيفت قطعة حلوة إلى سلتك.');
  };
  const applyCoupon = () => {
    const candidate = couponInput.trim().toUpperCase();
    if (!coupons[candidate]) { setCouponCode(''); showToast('الكود غير صحيح. جرّب SUKKAR10 أو MARHABA15.'); return; }
    if (subtotal < coupons[candidate].minimum) { setCouponCode(''); showToast(`يُفعّل ${candidate} للطلبات بقيمة ${money(coupons[candidate].minimum)} فأكثر.`); return; }
    setCouponCode(candidate);
    showToast(`تم تفعيل خصم ${Math.round(coupons[candidate].rate * 100)}٪ بنجاح.`);
  };
  const checkout = () => {
    if (!cartItems.length) { showToast('أضف منتجًا إلى السلة أولًا.'); return; }
    const order = { id: orderNumber(), date: new Date().toISOString(), items: cartItems.map(({ id, name, price, quantity }) => ({ id, name, price, quantity })), subtotal, discount, coupon: couponCode, total, customer: 'عميل المتجر التجريبي' };
    setOrders((previous) => [order, ...previous]);
    setProducts((previous) => previous.map((item) => ({ ...item, stock: Math.max(0, item.stock - (cart[item.id] || 0)) })));
    setInvoice(order);
    setCart({}); setCouponCode(''); setCouponInput(''); setCartOpen(false);
    showToast('تم تسجيل الطلب التجريبي وتحديث المخزون.');
  };
  const addProduct = (event) => {
    event.preventDefault();
    const name = productForm.name.trim();
    const price = Number(productForm.price);
    const stock = Number(productForm.stock);
    const minStock = Number(productForm.minStock);
    if (!name || price <= 0 || stock < 0) { showToast('تأكد من الاسم والسعر والكمية قبل الحفظ.'); return; }
    const product = { id: `p-${Date.now()}`, name, category: productForm.category, price, stock, minStock: Math.max(0, minStock), image: categoryArtwork[productForm.category] || '/images/arabic-sweets.jpg', description: 'صنف جديد أُضيف إلى تشكيلة سُكّر.' };
    setProducts((previous) => [product, ...previous]);
    setProductForm({ name: '', category: 'الكنافة', price: '', stock: '', minStock: '5' });
    showToast('تمت إضافة المنتج إلى المتجر والمخزون.');
  };
  const updateStock = (id, value) => {
    const quantity = Math.max(0, Number(value) || 0);
    setProducts((previous) => previous.map((item) => item.id === id ? { ...item, stock: quantity } : item));
  };
  const updateProductField = (id, field, value) => {
    const nextValue = ['price', 'stock', 'minStock'].includes(field) ? Math.max(0, Number(value) || 0) : value;
    setProducts((previous) => previous.map((item) => item.id === id ? { ...item, [field]: nextValue } : item));
  };
  const deleteProduct = (item) => {
    if (!window.confirm(`هل تريد حذف «${item.name}» من المتجر؟`)) return;
    setProducts((previous) => previous.filter((product) => product.id !== item.id));
    showToast('تم حذف المنتج من القائمة.');
  };
  const exportCsv = () => {
    const headers = ['المنتج', 'القسم', 'السعر (ريال)', 'الكمية', 'حد التنبيه', 'قيمة المخزون'];
    const rows = products.map((item) => [item.name, item.category, item.price, item.stock, item.minStock, item.price * item.stock]);
    const csv = [headers, ...rows].map((row) => row.map((value) => `"${String(value ?? '').replaceAll('"', '""')}"`).join(',')).join('\r\n');
    const blob = new Blob(['\ufeff', csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob); const link = document.createElement('a');
    link.href = url; link.download = `sukkar-inventory-${new Date().toISOString().slice(0, 10)}.csv`; link.click(); URL.revokeObjectURL(url);
    showToast('تم تنزيل ملف CSV للمخزون.');
  };
  const exportExcel = () => {
    const rows = products.map((item) => ({ 'المنتج': item.name, 'القسم': item.category, 'السعر (ريال)': item.price, 'الكمية': item.stock, 'حد التنبيه': item.minStock, 'قيمة المخزون': item.price * item.stock }));
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(rows), 'المخزون');
    if (orders.length) XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(orders.map(({ id, date, subtotal: orderSubtotal, discount: orderDiscount, coupon: orderCoupon, total: orderTotal }) => ({ 'رقم الطلب': id, 'التاريخ': new Date(date).toLocaleString('ar-SA'), 'قبل الخصم': orderSubtotal, 'الخصم': orderDiscount, 'الكود': orderCoupon, 'الإجمالي': orderTotal }))), 'الطلبات');
    XLSX.writeFile(workbook, `sukkar-store-${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast('تم تنزيل ملف Excel للمخزون والطلبات.');
  };
  const stockMessage = () => {
    if (!ownerPhone) { goAdmin('settings'); showToast('أضف رقم المالك أولًا لفتح WhatsApp.'); return; }
    const details = lowStock.length ? lowStock.map((item) => `• ${item.name}: المتوفر ${item.stock} (حد التنبيه ${item.minStock})`).join('\n') : 'المخزون ضمن الحدود المحددة حاليًا.';
    const text = `تنبيه مخزون متجر سُكّر\n${details}\n\nتوصية المساعد: مراجعة الكميات المحددة وإعادة الطلب عند الحاجة.`;
    window.open(`https://wa.me/${localDigits(ownerPhone)}?text=${encodeURIComponent(text)}`, '_blank', 'noopener,noreferrer');
  };
  const contactOwner = () => {
    if (!ownerPhone) { goAdmin('settings'); showToast('أضف رقم المالك في لوحة المتجر لربط زر واتساب.'); return; }
    window.open(`https://wa.me/${localDigits(ownerPhone)}?text=${encodeURIComponent('مرحبًا، تواصلت معكم من متجر سُكّر للحلويات.')}`, '_blank', 'noopener,noreferrer');
  };
  const runStockCheck = () => {
    if (!lowStock.length) { showToast('فحص المخزون اكتمل — جميع الأصناف فوق حد التنبيه.'); return; }
    const count = lowStock.length;
    showToast(`مساعد المخزون: ${count} ${count === 1 ? 'صنف يحتاج' : 'أصناف تحتاج'} مراجعة أو إعادة طلب.`);
    if (notificationPermission === 'granted') new Notification('تنبيه مخزون سُكّر', { body: `توجد ${count} أصناف عند حد التنبيه أو أقل. افتح لوحة المتجر لمراجعتها.` });
  };
  const enableNotifications = async () => {
    if (typeof Notification === 'undefined') { setNotificationPermission('unsupported'); showToast('إشعارات المتصفح غير مدعومة على هذا الجهاز.'); return; }
    const permission = await Notification.requestPermission();
    setNotificationPermission(permission);
    showToast(permission === 'granted' ? 'فُعّلت إشعارات المتصفح لهذا الجهاز.' : 'لم يُمنح إذن الإشعارات؛ يمكنك متابعة التنبيهات داخل لوحة المتجر.');
  };
  const restoreDemo = () => {
    if (!window.confirm('سيُستبدل المخزون والطلبات وإعدادات رقم المالك ببيانات البداية على هذا المتصفح. هل تريد المتابعة؟')) return;
    setProducts(sampleProducts); setOrders([]); setOwnerPhone(''); setCart({});
    showToast('استُعيدت بيانات البداية التجريبية.');
  };

  return <>
    <div className="announcement"><span className="announcement-spark">✳</span> نخبز البهجة كل صباح — شحن مجاني للطلبات فوق ١٥٠ ر.س <button onClick={goShop}>تسوّق الآن <ArrowLeft size={13} /></button></div>
    <header className="site-header">
      <div className="header-inner">
        <button className="mobile-menu-button icon-button" onClick={() => setMobileMenu((value) => !value)} aria-label="فتح القائمة"><Menu size={21} /></button>
        <button className="brand-button" onClick={goShop}><Brand /></button>
        <nav className={`main-nav ${mobileMenu ? 'nav-open' : ''}`}>
          <button className={view === 'shop' ? 'nav-active' : ''} onClick={goShop}>المتجر</button>
          <button onClick={() => { setView('shop'); document.getElementById('collection')?.scrollIntoView({ behavior: 'smooth' }); setMobileMenu(false); }}>تشكيلتنا</button>
          <button className={view === 'about' ? 'nav-active' : ''} onClick={() => { setView('about'); setMobileMenu(false); window.scrollTo({ top: 0, behavior: 'smooth' }); }}>حكايتنا</button>
          <button className={view === 'admin' ? 'nav-active' : ''} onClick={() => goAdmin()}>إدارة المتجر <span className="demo-dot" /></button>
        </nav>
        <div className="header-actions">
          <button className="icon-button search-trigger" aria-label="البحث" onClick={() => { goShop(); document.getElementById('product-search')?.focus(); }}><Search size={20} /></button>
          <button className="icon-button cart-trigger" aria-label="السلة" onClick={() => setCartOpen(true)}><ShoppingBag size={20} /><span className="cart-count">{Object.values(cart).reduce((sum, value) => sum + value, 0)}</span></button>
        </div>
      </div>
    </header>

    {view === 'shop' && <main>
      <section className="hero page-wrap">
        <div className="hero-copy">
          <div className="eyebrow"><span className="eyebrow-line" /> طازجة من فرنك إلى لحظتك</div>
          <h1>للأيام الحلوة،<br /><em>طعمٌ يبقى.</em></h1>
          <p>حكايات صغيرة من السكر والزبدة والحبّ. صُنعت بعناية لتُشاركها مع من تحب.</p>
          <div className="hero-actions"><button className="button button-primary" onClick={() => document.getElementById('collection')?.scrollIntoView({ behavior: 'smooth' })}>اكتشف التشكيلة <ArrowLeft size={17} /></button><button className="text-link" onClick={() => setView('about')}>حكاية سُكّر <ArrowUpLeft size={16} /></button></div>
          <div className="hero-proof"><div className="proof-avatars"><span>ن</span><span>س</span><span>ل</span><span>+</span></div><span><b>أكثر من ٢٬٤٠٠</b><br />لحظة حلوة حول المملكة</span><span className="proof-stars">★★★★★ <small>٤.٩ / ٥</small></span></div>
        </div>
        <div className="hero-art">
          <div className="hero-orbit orbit-one" /><div className="hero-orbit orbit-two" />
          <div className="hero-photo"><img src={asset("/images/arabic-sweets.jpg")} alt="تشكيلة حلويات شرقية من سُكّر" /></div>
          <div className="hero-note note-top"><span className="note-icon"><Leaf size={17} /></span><span>مكونات<br /><b>بكل حبّ</b></span></div>
          <div className="hero-note note-bottom"><span className="note-heart"><Heart size={15} fill="currentColor" /></span><span>صُنع يدويًا<br /><b>يوميًا وبطزاجة</b></span></div>
          <div className="hero-seal"><span>من فرنك</span><span className="seal-star">✳</span><span>إلى قلبك</span></div>
        </div>
        <div className="hero-side-note">طعم البيت<br />بلمسة سُكّر</div>
      </section>

      <section className="benefits-strip"><div><span className="benefit-icon"><Leaf size={19} /></span><span><b>مكونات مختارة</b><small>جودة تذوقها من أول لقمة</small></span></div><div><span className="benefit-icon"><Package size={19} /></span><span><b>تغليف يليق بهديتك</b><small>تفاصيل صغيرة تصنع الفرق</small></span></div><div><span className="benefit-icon"><Heart size={19} /></span><span><b>مخبوزة بمحبة</b><small>طازجة كل يوم على دفعات</small></span></div><div><span className="benefit-icon"><MessageCircle size={19} /></span><span><b>نسعد بخدمتكم</b><small>تواصل مباشر وبكل ود</small></span></div></section>

      <section className="collection-section page-wrap" id="collection">
        <div className="section-heading"><div><div className="eyebrow"><span className="eyebrow-line" /> من قائمة سُكّر</div><h2>اختر لحظتك <span>الحلوة</span></h2><p>كل قطعة لها حكاية، وكل حكاية تستحق أن تُذاق.</p></div><button className="all-products-link" onClick={() => { setCategory('الكل'); document.getElementById('collection')?.scrollIntoView({ behavior: 'smooth' }); }}>كل المنتجات <ArrowLeft size={15} /></button></div>
        <div className="category-shelf">{categories.map((item) => <button key={item} onClick={() => setCategory(item)} className={`category-chip ${category === item ? 'category-selected' : ''}`}>{item === 'الكل' ? <Sparkles size={15} /> : <span className="category-dot" />}{item}</button>)}</div>
        <div className="shop-toolbar"><div className="result-count">{visibleProducts.length} منتجات <span>مختارة لك</span></div><label className="search-box"><Search size={16} /><input id="product-search" value={query} onChange={(event) => setQuery(event.target.value)} placeholder="عن ماذا تشتهي؟" /></label></div>
        {visibleProducts.length ? <div className="product-grid">{visibleProducts.map((item, index) => {
          const isLow = item.stock <= item.minStock;
          return <article className="product-card" key={item.id}>
            <div className={`product-photo product-photo-${index % 4}`}><img src={asset(item.image)} alt={item.name} loading="lazy" /><span className="product-tag">{index === 0 ? 'الأكثر طلبًا' : item.category}</span><button className="quick-heart" onClick={() => showToast('أُضيف إلى قائمة أمنياتك التجريبية.')} aria-label="أضف إلى المفضلة"><Heart size={17} /></button></div>
            <div className="product-info"><div className="product-title-row"><div><span className="product-category">{item.category}</span><h3>{item.name}</h3></div><span className="product-rating">★ ٤.٩</span></div><p>{item.description}</p><div className="product-card-bottom"><strong>{money(item.price)}</strong><button className="add-button" disabled={item.stock <= 0} onClick={() => addToCart(item)} aria-label={`أضف ${item.name} للسلة`}>{item.stock <= 0 ? 'نفد مؤقتًا' : <><Plus size={15} /> أضف للسلة</>}</button></div>{isLow && <span className="store-stock-note"><CircleAlert size={12} /> {item.stock <= 0 ? 'سيعود قريبًا' : 'كمية محدودة'}</span>}</div>
          </article>;
        })}</div> : <div className="empty-products"><Search size={28} /><h3>لم نجد ما تبحث عنه</h3><p>جرّب كلمة ثانية أو اختر قسمًا مختلفًا.</p><button onClick={() => { setQuery(''); setCategory('الكل'); }}>عرض كل المنتجات</button></div>}
      </section>

      <section className="promo-band page-wrap"><div className="promo-illustration"><span className="promo-sun">✳</span><span className="promo-pastry">♡</span></div><div className="promo-copy"><span className="eyebrow">لأن البداية الحلوة تستحق</span><h2>أول طلب؟ الحلا علينا.</h2><p>استخدم رمز الترحيب واحصل على خصم ١٥٪ على طلبك بقيمة ١٠٠ ريال وأكثر.</p></div><button className="coupon-display" onClick={() => { navigator.clipboard?.writeText('MARHABA15'); showToast('تم نسخ الرمز MARHABA15.'); }}>MARHABA15 <span>انسخ الرمز <ArrowDownToLine size={14} /></span></button></section>

      <section className="brand-story page-wrap"><div className="story-image"><img src={asset("/images/baklava.jpg")} alt="بقلاوة سُكّر المحضرة بعناية" loading="lazy" /><span>حلوى لكل حكاية</span></div><div className="story-copy"><div className="eyebrow"><span className="eyebrow-line" /> من مطبخنا إليكم</div><h2>السرّ في التفاصيل،<br /><em>والحلا في اللمة.</em></h2><p>بدأت سُكّر من وصفة عائلية وكوب قهوة يجمع الأحباب. واليوم، ما زلنا نصنع كل قطعة يدويًا بمكونات نختارها كما نختارها لبيوتنا.</p><button className="text-link" onClick={() => setView('about')}>اقرأوا حكايتنا كاملة <ArrowLeft size={16} /></button><div className="story-signature">بكل حبّ، <b>فريق سُكّر</b></div></div></section>

      <section className="newsletter page-wrap"><div className="newsletter-flower">✳</div><div><span className="eyebrow">رسالة صغيرة من عالم سُكّر</span><h2>نرسل لكم كل ما هو حلو.</h2><p>عروض موسمية ونكهات جديدة — بلا إزعاج.</p></div><form onSubmit={(event) => { event.preventDefault(); showToast('شكرًا لاشتراكك — ستصل أخبار سُكّر قريبًا.'); event.currentTarget.reset(); }}><input type="email" placeholder="بريدك الإلكتروني" required /><button className="button button-primary" type="submit">سجّلني <ArrowLeft size={15} /></button></form></section>
    </main>}

    {view === 'about' && <main className="about-page page-wrap"><div className="about-hero"><div className="eyebrow"><span className="eyebrow-line" /> حكاية بدأت من مطبخ صغير</div><h1>الحلا يجمعنا،<br /><em>وسُكّر تحكي قصتنا.</em></h1><p>نؤمن أن أجمل اللحظات لا تحتاج مناسبة؛ تحتاج فقط قطعة حلوى، وقلبًا قريبًا.</p><img src={asset("/images/arabic-sweets.jpg")} alt="مائدة حلويات سُكّر" /></div><div className="vision-grid"><article><span className="vision-icon"><Sparkles /></span><span className="eyebrow">إلى أين نمضي</span><h2>رؤيتنا</h2><p>أن تكون سُكّر الوجهة الأقرب لكل من يبحث عن لحظة حلوة، وأن تجمع جودة الحلويات المحلية مع تجربة تسوّق رقمية بسيطة وموثوقة.</p></article><article><span className="vision-icon"><Heart /></span><span className="eyebrow">ما نعدكم به</span><h2>رسالتنا</h2><p>نصنع حلويات طازجة بعناية ونقدّمها بمحبة، ونمكّن فريق المتجر من متابعة منتجاته ومخزونه واتخاذ قرارات إعادة الطلب بسهولة.</p></article></div><div className="about-cta"><div><h2>شيء حلو على بالك؟</h2><p>تشكيلتنا جاهزة لتجعل يومك ألطف.</p></div><button className="button button-primary" onClick={goShop}>تسوّق التشكيلة <ArrowLeft size={16} /></button></div></main>}

    {view === 'admin' && <main className="admin-page page-wrap">
      <div className="admin-heading"><div><div className="eyebrow"><span className="eyebrow-line" /> مساحة صاحب المتجر</div><h1>لوحة سُكّر <span className="demo-badge">نسخة تجريبية</span></h1><p>مرحبًا بك — نظرة واحدة تكفي لتعرف ما يحتاجه مخزونك اليوم.</p></div><button className="button button-soft" onClick={runStockCheck}><WandSparkles size={17} /> افحص المخزون الآن</button></div>
      <div className="admin-layout"><aside className="admin-sidebar"><div className="admin-profile"><span className="profile-avatar">س</span><span><b>إدارة سُكّر</b><small>مساحة تجريبية محلية</small></span><ChevronDown size={15} /></div><div className="sidebar-label">إدارة المتجر</div><button className={adminTab === 'overview' ? 'sidebar-active' : ''} onClick={() => setAdminTab('overview')}><LayoutDashboard size={17} /> نظرة عامة</button><button className={adminTab === 'products' ? 'sidebar-active' : ''} onClick={() => setAdminTab('products')}><Boxes size={17} /> المنتجات والمخزون <span className="sidebar-number">{products.length}</span></button><button className={adminTab === 'orders' ? 'sidebar-active' : ''} onClick={() => setAdminTab('orders')}><ClipboardList size={17} /> الطلبات <span className="sidebar-number">{orders.length}</span></button><button className={adminTab === 'settings' ? 'sidebar-active' : ''} onClick={() => setAdminTab('settings')}><Settings size={17} /> إعدادات المتجر</button><div className="sidebar-bottom"><div className="helper-mini"><Sparkles size={17} /><b>مساعد المخزون</b><p>تحليل محلي مجاني، دون API مدفوع.</p><button onClick={runStockCheck}>افحص الآن <ArrowLeft size={13} /></button></div><button className="back-to-shop" onClick={goShop}><ArrowLeft size={15} /> عودة إلى المتجر</button></div></aside>
        <div className="admin-content">
          {adminTab === 'overview' && <>
            <div className="admin-content-top"><div><h2>نظرة عامة</h2><p>هذا ملخص عمل متجرك التجريبي.</p></div><span className="today-pill"><span /> محلي على هذا المتصفح</span></div>
            <div className="stats-grid"><article className="stat-card"><span className="stat-icon stat-pink"><Package size={19} /></span><span className="stat-label">إجمالي المنتجات</span><strong>{products.length}</strong><small><TrendingUp size={13} /> أصناف في كتالوجك</small></article><article className="stat-card"><span className="stat-icon stat-green"><Boxes size={19} /></span><span className="stat-label">وحدات متوفرة</span><strong>{stockUnits}</strong><small>في جميع الأقسام</small></article><article className="stat-card"><span className="stat-icon stat-amber"><CircleAlert size={19} /></span><span className="stat-label">تحتاج مراجعة</span><strong>{lowStock.length}</strong><small>{lowStock.filter((item) => item.stock === 0).length} أصناف نفدت</small></article><article className="stat-card"><span className="stat-icon stat-lavender"><TrendingUp size={19} /></span><span className="stat-label">قيمة المخزون</span><strong className="stat-value">{money(inventoryValue)}</strong><small>قيمة تقديرية بالأسعار الحالية</small></article></div>
            <div className="admin-panels"><section className="panel stock-panel"><div className="panel-heading"><div><span className="panel-kicker"><Sparkles size={14} /> نظرة ذكية</span><h3>أصناف تستحق انتباهك</h3></div><button className="panel-link" onClick={() => setAdminTab('products')}>إدارة المخزون <ArrowLeft size={14} /></button></div><p className="assistant-disclaimer">اقتراحات محلية مجانية حسب حد التنبيه الذي تحدده — لا تستخدم خدمة ذكاء اصطناعي خارجية.</p>{lowStock.length ? <div className="alert-list">{lowStock.slice(0, 4).map((item) => <div className="stock-alert-row" key={item.id}><img src={asset(item.image)} alt="" /><span className="stock-alert-name"><b>{item.name}</b><small>{item.stock === 0 ? 'نفد من المخزون' : `المتوفر ${item.stock} — حد التنبيه ${item.minStock}`}</small></span><span className={`stock-status ${item.stock === 0 ? 'status-out' : ''}`}>{item.stock === 0 ? 'نفد' : 'منخفض'}</span></div>)}</div> : <div className="all-good"><CircleCheck size={21} /><span><b>مخزونك بخير</b><small>كل المنتجات فوق حد التنبيه.</small></span></div>}<button className="whatsapp-stock-button" onClick={stockMessage}><MessageCircle size={17} /> إرسال ملخص التنبيه عبر واتساب <ExternalLink size={14} /></button></section>
            <section className="panel performance-panel"><div className="panel-heading"><div><span className="panel-kicker"><TrendingUp size={14} /> حركة المتجر</span><h3>ملخص نشاطك</h3></div><span className="demo-small-badge">تجريبي</span></div><div className="mini-metric"><span>طلبات تجريبية</span><b>{orders.length}</b></div><div className="mini-metric"><span>مبيعات مسجلة</span><b>{money(orders.reduce((sum, order) => sum + order.total, 0))}</b></div><div className="mini-metric"><span>أكثر الأقسام تنوعًا</span><b>{Math.max(0, categories.length - 1)} أقسام</b></div><div className="performance-note"><span>✳</span><p>نشاط العرض للتجربة فقط — الطلبات لا تحصّل دفعات فعلية.</p></div></section></div>
            <div className="quick-actions"><button onClick={() => setAdminTab('products')}><Plus size={16} /> إضافة منتج</button><button onClick={exportExcel}><FileSpreadsheet size={16} /> تنزيل Excel</button><button onClick={exportCsv}><Download size={16} /> تنزيل CSV</button></div>
          </>}

          {adminTab === 'products' && <>
            <div className="admin-content-top"><div><h2>المنتجات والمخزون</h2><p>أضف أصنافك، حدّث الكميات، أو صدّر بيانات المخزون.</p></div><div className="export-actions"><button className="button button-outline" onClick={exportCsv}><Download size={15} /> CSV</button><button className="button button-primary" onClick={exportExcel}><FileSpreadsheet size={15} /> تصدير Excel</button></div></div>
            <form className="add-product-form" onSubmit={addProduct}><div className="form-heading"><span className="add-icon"><Plus size={17} /></span><span><b>إضافة منتج جديد</b><small>سيظهر في المتجر مباشرة بعد الحفظ.</small></span></div><div className="form-grid"><label>اسم المنتج<input required value={productForm.name} onChange={(event) => setProductForm({ ...productForm, name: event.target.value })} placeholder="مثال: كيك الزعفران" /></label><label>القسم<input list="sukkar-categories" value={productForm.category} onChange={(event) => setProductForm({ ...productForm, category: event.target.value })} placeholder="اختر قسمًا أو اكتب جديدًا" /><datalist id="sukkar-categories">{categories.filter((item) => item !== 'الكل').map((item) => <option key={item} value={item} />)}</datalist></label><label>السعر (ر.س)<input required type="number" min="1" value={productForm.price} onChange={(event) => setProductForm({ ...productForm, price: event.target.value })} placeholder="35" /></label><label>الكمية الأولية<input required type="number" min="0" value={productForm.stock} onChange={(event) => setProductForm({ ...productForm, stock: event.target.value })} placeholder="10" /></label><label>حد التنبيه<input required type="number" min="0" value={productForm.minStock} onChange={(event) => setProductForm({ ...productForm, minStock: event.target.value })} /></label><button className="button button-primary add-submit" type="submit"><Plus size={16} /> إضافة للمتجر</button></div></form>
            <div className="panel inventory-table-panel"><div className="panel-heading"><div><h3>قائمة المخزون</h3><p>{products.length} منتجات · الكمية تتحدث مع كل طلب تجريبي</p></div><span className="live-pill"><span /> يُحدّث محليًا</span></div><div className="table-scroll"><table className="inventory-table"><thead><tr><th>المنتج</th><th>القسم</th><th>السعر</th><th>الكمية</th><th>حد التنبيه</th><th>حالة المخزون</th><th aria-label="إجراء" /></tr></thead><tbody>{products.map((item) => { const editing = editingProductId === item.id; return <tr key={item.id}><td><div className="table-product"><img src={asset(item.image)} alt="" /><span>{editing ? <input aria-label="اسم المنتج" className="inline-edit-input" value={item.name} onChange={(event) => updateProductField(item.id, 'name', event.target.value)} /> : <b>{item.name}</b>}<small>{editing ? 'تعديل بيانات المنتج' : `تنبيه عند ${item.minStock} وحدات`}</small></span></div></td><td>{editing ? <input aria-label="القسم" className="inline-edit-input" value={item.category} onChange={(event) => updateProductField(item.id, 'category', event.target.value)} /> : item.category}</td><td>{editing ? <input aria-label="السعر" className="stock-input" type="number" min="0" value={item.price} onChange={(event) => updateProductField(item.id, 'price', event.target.value)} /> : money(item.price)}</td><td><input aria-label={`كمية ${item.name}`} className="stock-input" type="number" min="0" value={item.stock} onChange={(event) => updateStock(item.id, event.target.value)} /></td><td><input aria-label="حد التنبيه" className="stock-input" type="number" min="0" value={item.minStock} onChange={(event) => updateProductField(item.id, 'minStock', event.target.value)} /></td><td><span className={`stock-status ${item.stock === 0 ? 'status-out' : item.stock <= item.minStock ? '' : 'status-ok'}`}>{item.stock === 0 ? 'نفد' : item.stock <= item.minStock ? 'منخفض' : 'متوفر'}</span></td><td><button className="delete-product" title={editing ? 'إنهاء التعديل' : 'تعديل المنتج'} onClick={() => { setEditingProductId(editing ? null : item.id); if (editing) showToast('حُفظت تغييرات المنتج محليًا.'); }}>{editing ? <Check size={16} /> : <Pencil size={15} />}</button><button className="delete-product" title="حذف المنتج" onClick={() => deleteProduct(item)}><Trash2 size={16} /></button></td></tr>; })}</tbody></table></div></div>
          </>}

          {adminTab === 'orders' && <><div className="admin-content-top"><div><h2>الطلبات التجريبية</h2><p>كل طلب هنا للتجربة فقط ولا يتضمن تحصيلًا ماليًا.</p></div><button className="button button-outline" onClick={exportExcel}><FileSpreadsheet size={15} /> تصدير البيانات</button></div>{orders.length ? <div className="panel orders-panel"><div className="table-scroll"><table className="inventory-table"><thead><tr><th>رقم الطلب</th><th>التاريخ</th><th>المنتجات</th><th>الخصم</th><th>الإجمالي</th><th /></tr></thead><tbody>{orders.map((order) => <tr key={order.id}><td><b>{order.id}</b></td><td>{new Date(order.date).toLocaleDateString('ar-SA')}</td><td>{order.items.map((item) => `${item.name} × ${item.quantity}`).join('، ')}</td><td>{order.discount ? money(order.discount) : '—'}</td><td><b>{money(order.total)}</b></td><td><button className="panel-link" onClick={() => setInvoice(order)}>عرض الفاتورة</button></td></tr>)}</tbody></table></div></div> : <div className="empty-state"><span><ShoppingBasket size={28} /></span><h3>لا توجد طلبات بعد</h3><p>جرّب إضافة منتج إلى السلة وإتمام طلب تجريبي.</p><button className="button button-primary" onClick={goShop}>اذهب إلى المتجر <ArrowLeft size={16} /></button></div>}</>}

          {adminTab === 'settings' && <><div className="admin-content-top"><div><h2>إعدادات المتجر</h2><p>بياناتك محفوظة محليًا في هذا المتصفح فقط.</p></div></div><div className="settings-grid"><section className="panel settings-card"><span className="settings-icon"><MessageCircle size={20} /></span><h3>رقم مالك المتجر</h3><p>أدخله مع رمز الدولة لفتح WhatsApp برسالة جاهزة. مثال: +966 5XXXXXXXX</p><label className="settings-label">رقم WhatsApp<input dir="ltr" type="tel" value={ownerPhone} onChange={(event) => setOwnerPhone(event.target.value)} placeholder="+966 5X XXX XXXX" /></label><button className="button button-primary settings-button" onClick={() => { setOwnerPhone(ownerPhone.trim()); showToast('حُفظ رقم المالك على هذا المتصفح.'); }}><Check size={16} /> حفظ الرقم</button><div className="settings-note"><CircleAlert size={15} /> الرابط يفتح واتساب؛ لا يرسل رسائل تلقائية أو في الخلفية.</div></section><section className="panel settings-card"><span className="settings-icon settings-icon-gold"><Bell size={20} /></span><h3>إشعارات المخزون</h3><p>اسمح للمتصفح بعرض إشعار عند تشغيل فحص المخزون. يتطلب بقاء الموقع مفتوحًا.</p><div className="notification-status"><span className={`permission-dot permission-${notificationPermission}`} />{notificationPermission === 'granted' ? 'الإشعارات مفعّلة' : notificationPermission === 'unsupported' ? 'غير مدعومة في هذا المتصفح' : notificationPermission === 'denied' ? 'مرفوضة من إعدادات المتصفح' : 'لم يُطلب الإذن بعد'}</div><button className="button button-outline settings-button" onClick={enableNotifications} disabled={notificationPermission === 'granted'}><Bell size={16} /> {notificationPermission === 'granted' ? 'مفعّلة' : 'تفعيل إشعارات المتصفح'}</button><div className="settings-note"><Sparkles size={15} /> فحص محلي بسيط وفق حد إعادة الطلب لكل صنف.</div></section><section className="panel settings-card vision-card"><span className="settings-icon settings-icon-gold"><Heart size={20} /></span><h3>عن سُكّر</h3><p><b>الرؤية:</b> الوجهة الأقرب لكل من يبحث عن لحظة حلوة.</p><p><b>الرسالة:</b> حلويات طازجة بعناية، وإدارة مخزون أسهل.</p><button className="text-link" onClick={() => setView('about')}>اقرأ الرؤية والرسالة <ArrowLeft size={15} /></button></section><section className="panel settings-card reset-card"><span className="settings-icon reset-icon"><Trash2 size={19} /></span><h3>إعادة بيانات التجربة</h3><p>استعادة المنتجات الأولية وحذف الطلبات التجريبية وإعداد رقم المالك.</p><button className="reset-button" onClick={restoreDemo}>استعادة بيانات البداية</button></section></div><div className="demo-warning"><span>ⓘ</span><p><b>معلومة مهمة عن النسخة التجريبية:</b> لا يوجد خادم أو قاعدة بيانات أو إشعار خلفي. تحفظ البيانات محليًا على المتصفح الحالي؛ استخدم رقم المالك لفتح WhatsApp يدويًا، ولا تُستخدم هذه النسخة لتخزين طلبات عملاء حقيقية.</p></div></>}
        </div>
      </div>
    </main>}

    <footer className="site-footer"><div className="footer-top page-wrap"><div className="footer-brand-col"><button className="brand-button" onClick={goShop}><Brand /></button><p>حلويات تُصنع بمحبة،<br />للحظات تبقى في الذاكرة.</p><button className="footer-whatsapp" onClick={contactOwner}><MessageCircle size={15} /> تواصلوا معنا عبر واتساب <ArrowUpLeft size={14} /></button></div><div className="footer-links"><b>روابط سريعة</b><button onClick={goShop}>المتجر</button><button onClick={() => { setView('shop'); document.getElementById('collection')?.scrollIntoView({ behavior: 'smooth' }); }}>التشكيلة</button><button onClick={() => setView('about')}>حكايتنا</button><button onClick={() => goAdmin()}>إدارة المتجر</button></div><div className="footer-links"><b>خدمتكم أولويتنا</b><span>السبت – الخميس</span><span>٩ ص — ١٠ م</span><button onClick={contactOwner}>تواصل عبر واتساب</button><span>الريال السعودي · SAR</span></div><div className="footer-newsletter"><span className="footer-flower">✳</span><b>شيء حلو في بريدك</b><p>أخبار نكهاتنا الجديدة والعروض الموسمية.</p><form onSubmit={(event) => { event.preventDefault(); showToast('شكرًا لاشتراكك في أخبار سُكّر.'); event.currentTarget.reset(); }}><input type="email" placeholder="بريدك الإلكتروني" required /><button aria-label="اشترك"><ArrowLeft size={17} /></button></form></div></div><div className="footer-bottom page-wrap"><span>© {new Date().getFullYear()} سُكّر. صُنع بكل حبّ.</span><span>متجر تجريبي · الأسعار بالريال السعودي</span><button onClick={() => { setView('about'); window.scrollTo({ top: 0, behavior: 'smooth' }); }}>الرؤية والرسالة</button></div></footer>

    <button className="floating-whatsapp" onClick={contactOwner} aria-label="تواصل عبر واتساب"><MessageCircle size={22} /><span>نحن هنا</span></button>
    <button className="floating-admin" onClick={() => goAdmin()} aria-label="افتح لوحة إدارة المتجر"><LayoutDashboard size={20} /></button>

    {cartOpen && <div className="modal-backdrop" onMouseDown={(event) => { if (event.target === event.currentTarget) setCartOpen(false); }}><aside className="cart-drawer"><div className="drawer-heading"><div><span className="eyebrow">اختياراتك الحلوة</span><h2>سلة التسوّق <span>({cartItems.length})</span></h2></div><button className="icon-button" onClick={() => setCartOpen(false)} aria-label="إغلاق"><X size={20} /></button></div>{cartItems.length ? <><div className="cart-items">{cartItems.map((item) => <div className="cart-line" key={item.id}><img src={asset(item.image)} alt={item.name} /><div className="cart-item-copy"><b>{item.name}</b><small>{money(item.price)}</small><div className="quantity-control"><button onClick={() => setQuantity(item.id, item.quantity - 1)} aria-label="تقليل"><Minus size={13} /></button><span>{item.quantity}</span><button disabled={item.quantity >= item.stock} onClick={() => setQuantity(item.id, item.quantity + 1)} aria-label="زيادة"><Plus size={13} /></button></div></div><b className="line-total">{money(item.price * item.quantity)}</b></div>)}</div><div className="coupon-box"><label htmlFor="coupon-input"><BadgePercent size={16} /> عندك رمز خصم؟</label><div><input id="coupon-input" value={couponInput} onChange={(event) => setCouponInput(event.target.value)} placeholder="أدخل الرمز هنا" onKeyDown={(event) => event.key === 'Enter' && applyCoupon()} /><button onClick={applyCoupon}>تفعيل</button></div>{couponCode && <span className="coupon-success"><Check size={13} /> {couponCode} — خصم {Math.round(coupons[couponCode].rate * 100)}٪</span>}</div><div className="cart-totals"><div><span>المجموع الفرعي</span><b>{money(subtotal)}</b></div>{discount > 0 && <div className="discount-line"><span>الخصم ({couponCode})</span><b>− {money(discount)}</b></div>}<div className="cart-total"><span>الإجمالي</span><b>{money(total)}</b></div><small>الشحن يُحدد في المتجر الحقيقي — لا توجد مدفوعات بهذه النسخة.</small></div><button className="button button-primary checkout-button" onClick={checkout}>إتمام طلب تجريبي <ArrowLeft size={17} /></button></> : <div className="empty-cart"><span><ShoppingBag size={29} /></span><h3>سلتك تنتظر شيئًا حلوًا</h3><p>اختر من تشكيلتنا ما يليق بلحظتك.</p><button className="button button-primary" onClick={() => { setCartOpen(false); goShop(); }}>تصفّح الحلويات <ArrowLeft size={16} /></button></div>}<div className="drawer-bottom-note"><Heart size={14} /> شكرًا لدعم الحلوى المصنوعة محليًا</div></aside></div>}

    {invoice && <div className="modal-backdrop invoice-backdrop" onMouseDown={(event) => { if (event.target === event.currentTarget) setInvoice(null); }}><section className="invoice-modal"><div className="invoice-toolbar"><span><CircleCheck size={16} /> اكتمل الطلب التجريبي</span><button className="icon-button" onClick={() => setInvoice(null)} aria-label="إغلاق"><X size={20} /></button></div><div className="invoice-paper"><div className="invoice-header"><Brand compact /><div><b>فاتورة مبيعات</b><span>نسخة تجريبية — غير ضريبية</span></div></div><div className="invoice-meta"><div><span>رقم الفاتورة</span><b>{invoice.id}</b></div><div><span>التاريخ</span><b>{new Date(invoice.date).toLocaleString('ar-SA')}</b></div><div><span>العميل</span><b>{invoice.customer}</b></div></div><div className="invoice-divider" /><table><thead><tr><th>المنتج</th><th>العدد</th><th>السعر</th><th>الإجمالي</th></tr></thead><tbody>{invoice.items.map((item) => <tr key={item.id}><td>{item.name}</td><td>{item.quantity}</td><td>{money(item.price)}</td><td>{money(item.price * item.quantity)}</td></tr>)}</tbody></table><div className="invoice-summary"><div><span>المجموع الفرعي</span><b>{money(invoice.subtotal)}</b></div>{invoice.discount > 0 && <div><span>الخصم {invoice.coupon ? `(${invoice.coupon})` : ''}</span><b>− {money(invoice.discount)}</b></div>}<div className="invoice-grand-total"><span>الإجمالي المستحق</span><b>{money(invoice.total)}</b></div></div><div className="invoice-thanks">شكرًا لاختياركم سُكّر — جعلتم يومنا أحلى ✳<small>هذه فاتورة توضيحية لنموذج متجر تجريبي ولا تمثل مستندًا ضريبيًا.</small></div></div><div className="invoice-actions"><button className="button button-outline" onClick={() => setInvoice(null)}>متابعة التسوق</button><button className="button button-primary" onClick={() => window.print()}><Printer size={16} /> طباعة / حفظ PDF</button></div></section></div>}

    {toast && <div className="toast-message" role="status"><span><Check size={16} /></span>{toast}<button onClick={() => setToast('')} aria-label="إغلاق"><X size={15} /></button></div>}
  </>;
}

export default App;
