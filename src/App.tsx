import React, { useState, useMemo, useRef } from 'react';
import { Plus, Trash2, Calendar, DollarSign, Calculator, Info, Printer, FileSpreadsheet, Trash, Camera, Loader2, ArrowRight, CheckCircle2, ShieldCheck, Zap, Barcode as BarcodeIcon, Download, Copy, RefreshCw, ChevronLeft } from 'lucide-react';
import jalaali from 'jalaali-js';
import * as XLSX from 'xlsx';
import { motion, AnimatePresence } from 'motion/react';
import { jsPDF } from 'jspdf';
import { domToPng } from 'modern-screenshot';
import { GoogleGenAI } from '@google/genai';
import Barcode from 'react-barcode';

type Cheque = {
  id: string;
  amount: string;
  date: string;
};

// --- Helpers ---
const p2e = (s: string) => s ? s.toString().replace(/[۰-۹]/g, d => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d).toString()).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d).toString()) : '';

const copyToClipboard = (text: string) => {
  navigator.clipboard.writeText(text).then(() => {
    alert('کپی شد!');
  }).catch(err => {
    console.error('Failed to copy: ', err);
  });
};

const formatNumber = (num: string | number) => {
  if (num === undefined || num === null || num === '') return '';
  const val = typeof num === 'string' ? p2e(num).replace(/,/g, '') : num.toString();
  const n = parseInt(val, 10);
  if (isNaN(n)) return '';
  return n.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ",");
};

const parseNumber = (str: string) => {
  if (!str) return 0;
  const cleanStr = p2e(str).replace(/[,.\s]/g, '').trim();
  return parseInt(cleanStr, 10) || 0;
};

const isValidJalali = (dateStr: string) => {
  try {
    if (!dateStr) return false;
    const cleanStr = p2e(dateStr).trim();
    const parts = cleanStr.split('/');
    if (parts.length !== 3) return false;
    let y = parseInt(parts[0], 10);
    const m = parseInt(parts[1], 10);
    const d = parseInt(parts[2], 10);
    if (isNaN(y) || isNaN(m) || isNaN(d)) return false;
    if (y < 100) y += 1400;
    if (y < 1300 || y > 1500) return false;
    if (m < 1 || m > 12) return false;
    if (d < 1 || d > 31) return false;
    return jalaali.isValidJalaaliDate(y, m, d);
  } catch (e) {
    return false;
  }
};

const jalaliToDate = (dateStr: string) => {
  const cleanStr = p2e(dateStr).trim();
  const parts = cleanStr.split('/').map(Number);
  let y = parts[0];
  const m = parts[1];
  const d = parts[2];
  if (y < 100) y += 1400;
  const { gy, gm, gd } = jalaali.toGregorian(y, m, d);
  return new Date(gy, gm - 1, gd);
};

const dateToJalali = (date: Date) => {
  const { jy, jm, jd } = jalaali.toJalaali(date.getFullYear(), date.getMonth() + 1, date.getDate());
  return `${jy}/${jm.toString().padStart(2, '0')}/${jd.toString().padStart(2, '0')}`;
};

const getTodayJalali = () => dateToJalali(new Date());

const formatJalaliInput = (value: string) => {
  let val = p2e(value).replace(/[^\d/]/g, '');
  if (/^\d{8}$/.test(val)) {
    return val.slice(0, 4) + '/' + val.slice(4, 6) + '/' + val.slice(6, 8);
  }
  return val.slice(0, 10);
};

// --- Components ---

const Button = ({ children, onClick, variant = 'primary', className = '', disabled = false, icon: Icon }: any) => {
  const variants: any = {
    primary: 'bg-indigo-600 text-white hover:bg-indigo-700 shadow-sm',
    secondary: 'bg-white border border-slate-200 text-slate-700 hover:bg-slate-50',
    danger: 'bg-rose-50 text-rose-600 hover:bg-rose-100',
    ghost: 'text-slate-500 hover:text-indigo-600 hover:bg-indigo-50',
  };

  return (
    <button
      onClick={onClick}
      disabled={disabled}
      className={`flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl font-bold transition-all active:scale-95 disabled:opacity-50 disabled:pointer-events-none ${variants[variant]} ${className}`}
    >
      {Icon && <Icon className="w-4 h-4" />}
      {children}
    </button>
  );
};

const Card = ({ children, className = '' }: any) => (
  <div className={`bg-white border border-slate-100 rounded-3xl shadow-sm p-6 ${className}`}>
    {children}
  </div>
);

export default function App() {
  const [view, setView] = useState<'home' | 'calculator' | 'barcode'>('home');
  const [baseDate, setBaseDate] = useState(getTodayJalali());
  const [cheques, setCheques] = useState<Cheque[]>([{ id: '1', amount: '', date: '' }]);
  const [barcodeValue, setBarcodeValue] = useState('');
  const [barcodeFormat, setBarcodeFormat] = useState<'CODE128' | 'EAN13' | 'CODE39'>('CODE128');
  
  const isBarcodeValid = useMemo(() => {
    if (!barcodeValue) return false;
    if (barcodeFormat === 'EAN13') {
      // EAN13 must be exactly 12 or 13 digits
      return /^\d{12,13}$/.test(barcodeValue);
    }
    if (barcodeFormat === 'CODE39') {
      // CODE39 accepts A-Z, 0-9, and - . $ / + % SPACE
      return /^[A-Z0-9\-\.\$\/\+\%\s]+$/.test(barcodeValue);
    }
    return true;
  }, [barcodeValue, barcodeFormat]);

  const barcodeRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const [isLoadingOCR, setIsLoadingOCR] = useState(false);
  const [isGeneratingPDF, setIsGeneratingPDF] = useState(false);

  // --- Logic ---
  const { processedCheques, results, isBaseValid } = useMemo(() => {
    const baseValid = isValidJalali(baseDate);
    const baseD = baseValid ? jalaliToDate(baseDate) : null;
    let totalAmount = 0, totalValueDays = 0, validChequesCount = 0;

    const processed = cheques.map(cheque => {
      const amt = parseNumber(cheque.amount);
      const isDateValid = isValidJalali(cheque.date);
      let days = '-';
      if (baseD && isDateValid) {
        const chqD = jalaliToDate(cheque.date);
        const diffDays = Math.round((chqD.getTime() - baseD.getTime()) / (1000 * 60 * 60 * 24));
        days = diffDays.toString();
        if (amt > 0) {
          totalAmount += amt;
          totalValueDays += (amt * diffDays);
          validChequesCount++;
        }
      }
      return { ...cheque, isDateValid, days, parsedAmount: amt };
    });

    let res = null;
    if (validChequesCount > 0 && baseD && totalAmount > 0) {
      try {
        const averageDays = Math.round(totalValueDays / totalAmount);
        const rasDateObj = new Date(baseD.getTime() + averageDays * 24 * 60 * 60 * 1000);
        res = { 
          totalAmount, 
          averageDays, 
          rasDate: dateToJalali(rasDateObj),
          validChequesCount
        };
      } catch (e) {
        console.error("Calculation error", e);
      }
    }
    return { processedCheques: processed, results: res, isBaseValid: baseValid };
  }, [baseDate, cheques]);

  const forceUpdate = () => setCheques([...cheques]);

  const downloadPDF = async () => {
    const element = document.getElementById('pdf-content');
    if (!element) return;
    setIsGeneratingPDF(true);
    setTimeout(async () => {
      try {
        const dataUrl = await domToPng(element, { backgroundColor: '#ffffff', scale: 2 });
        const pdf = new jsPDF('p', 'mm', 'a4');
        const pdfWidth = pdf.internal.pageSize.getWidth();
        const img = new Image();
        img.src = dataUrl;
        img.onload = () => {
          const pdfHeight = (img.height * pdfWidth) / img.width;
          pdf.addImage(dataUrl, 'PNG', 0, 0, pdfWidth, pdfHeight);
          pdf.save('ras-giri.pdf');
          setIsGeneratingPDF(false);
        };
      } catch (err) {
        alert('خطا در تولید PDF');
        setIsGeneratingPDF(false);
      }
    }, 100);
  };

  const handleImageUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsLoadingOCR(true);
    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        const base64Data = (ev.target?.result as string).split(',')[1];
        const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
        const response = await ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: [
            { inlineData: { data: base64Data, mimeType: file.type } }, 
            { text: 'Extract the date and amount from this cheque image. The date should be in Jalali format (YYYY/MM/DD). The amount should be a number. Return the result as a JSON object with "date" and "amount" keys. If multiple cheques or values are found, prioritize the most prominent one. Return ONLY the JSON.' }
          ],
          config: { responseMimeType: 'application/json' }
        });
        const data = JSON.parse(response.text || '{}');
        if (data.amount || data.date) {
          setCheques([...cheques, { id: Date.now().toString(), amount: data.amount?.toString() || '', date: data.date || '' }]);
        }
      } catch (err) { alert('خطا در پردازش تصویر'); }
      finally { setIsLoadingOCR(false); }
    };
    reader.readAsDataURL(file);
  };

  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: 'array' });
        const json = XLSX.utils.sheet_to_json<any>(wb.Sheets[wb.SheetNames[0]] || {});
        const newCheques = json.map(r => ({
          id: Math.random().toString(36),
          amount: (r.amount || r['مبلغ'] || '').toString(),
          date: (r.date || r['تاریخ'] || '').toString()
        })).filter(c => c.amount || c.date);
        setCheques([...cheques, ...newCheques]);
      } catch (err) { alert('خطا در خواندن فایل'); }
    };
    reader.readAsArrayBuffer(file);
  };

  // --- Views ---

  if (view === 'home') {
    return (
      <div className="min-h-screen bg-slate-50 font-vazirmatn text-slate-900 selection:bg-indigo-100">
        <div className="max-w-4xl mx-auto px-6 py-20">
          <header className="mb-16 text-center">
            <div className="w-16 h-16 bg-indigo-600 rounded-2xl flex items-center justify-center mx-auto mb-6 shadow-lg shadow-indigo-200">
              <Zap className="w-8 h-8 text-white" />
            </div>
            <h1 className="text-4xl font-black mb-4 tracking-tight text-slate-900">فین‌تولز</h1>
            <p className="text-slate-500 text-lg">مجموعه ابزارهای مالی ساده، سریع و دقیق برای حسابداران</p>
          </header>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <motion.div 
              whileHover={{ y: -4 }}
              onClick={() => setView('calculator')}
              className="group bg-white p-8 rounded-[32px] border border-slate-100 shadow-sm hover:shadow-md transition-all cursor-pointer"
            >
              <div className="w-12 h-12 bg-indigo-50 text-indigo-600 rounded-xl flex items-center justify-center mb-6 group-hover:bg-indigo-600 group-hover:text-white transition-colors">
                <Calculator className="w-6 h-6" />
              </div>
              <h2 className="text-2xl font-bold mb-2">راس‌گیر هوشمند چک</h2>
              <p className="text-slate-500 leading-relaxed">محاسبه میانگین وزنی و تاریخ راس چک‌ها با پشتیبانی از OCR و اکسل.</p>
              <div className="mt-8 flex items-center gap-2 text-indigo-600 font-bold">
                شروع محاسبه <ArrowRight className="w-4 h-4 rotate-180" />
              </div>
            </motion.div>

            <motion.div 
              whileHover={{ y: -4 }}
              onClick={() => setView('barcode')}
              className="group bg-white p-8 rounded-[32px] border border-slate-100 shadow-sm hover:shadow-md transition-all cursor-pointer"
            >
              <div className="w-12 h-12 bg-blue-50 text-blue-600 rounded-xl flex items-center justify-center mb-6 group-hover:bg-blue-600 group-hover:text-white transition-colors">
                <BarcodeIcon className="w-6 h-6" />
              </div>
              <h2 className="text-2xl font-bold mb-2">تولید بارکد آنلاین</h2>
              <p className="text-slate-500 leading-relaxed">ساخت بارکدهای استاندارد در فرمت‌های مختلف برای محصولات و اسناد.</p>
              <div className="mt-8 flex items-center gap-2 text-blue-600 font-bold">
                ساخت بارکد <ArrowRight className="w-4 h-4 rotate-180" />
              </div>
            </motion.div>

            <div className="md:col-span-2 bg-slate-100/50 border border-dashed border-slate-200 rounded-[32px] p-8 text-center">
              <p className="text-slate-400 font-medium">ابزارهای بیشتر (مالیات، ارز، وام) به‌زودی اضافه خواهند شد...</p>
            </div>
          </div>

          <footer className="mt-24 text-center text-slate-400 text-sm font-medium">
            © ۱۴۰۳ — فین‌تولز | طراحی مینیمال برای کارایی حداکثری
          </footer>
        </div>
      </div>
    );
  }

  if (view === 'barcode') {
    return (
      <div className="min-h-screen bg-slate-50 font-vazirmatn py-12 px-6">
        <div className="max-w-3xl mx-auto">
          <Button variant="ghost" onClick={() => setView('home')} icon={ArrowRight} className="mb-8">بازگشت</Button>
          
          <div className="mb-12">
            <h1 className="text-3xl font-black text-slate-900 mb-2">ساخت بارکد</h1>
            <p className="text-slate-500">محتوا را وارد کنید و بارکد خود را دانلود کنید.</p>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
            <Card className="space-y-6">
              <div className="space-y-2">
                <label className="text-sm font-bold text-slate-600">محتوای بارکد</label>
                <input 
                  type="text" 
                  value={barcodeValue}
                  onChange={(e) => {
                    const val = e.target.value;
                    if (barcodeFormat === 'EAN13') {
                      if (/^\d*$/.test(val) && val.length <= 13) setBarcodeValue(val);
                    } else if (barcodeFormat === 'CODE39') {
                      setBarcodeValue(val.toUpperCase());
                    } else {
                      setBarcodeValue(val);
                    }
                  }}
                  className={`w-full px-4 py-3 bg-slate-50 border rounded-xl focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 outline-none transition-all font-mono ${!isBarcodeValid && barcodeValue ? 'border-rose-300 bg-rose-50' : 'border-slate-200'}`}
                />
                {!isBarcodeValid && barcodeValue && barcodeFormat === 'EAN13' && (
                  <p className="text-xs text-rose-500 font-bold mt-1">فرمت EAN13 باید ۱۲ یا ۱۳ رقم عدد باشد.</p>
                )}
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-slate-600">فرمت</label>
                <div className="flex gap-2">
                  {(['CODE128', 'EAN13', 'CODE39'] as const).map(f => (
                    <button 
                      key={f} 
                      onClick={() => setBarcodeFormat(f)}
                      className={`flex-1 py-2 rounded-lg text-xs font-bold transition-all ${barcodeFormat === f ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-500'}`}
                    >
                      {f}
                    </button>
                  ))}
                </div>
              </div>
              <Button onClick={() => {
                if (!barcodeRef.current) return;
                domToPng(barcodeRef.current, { backgroundColor: '#ffffff' }).then(url => {
                  const a = document.createElement('a'); a.href = url; a.download = 'barcode.png'; a.click();
                });
              }} className="w-full" icon={Download}>دانلود بارکد</Button>
            </Card>

            <Card className="flex flex-col items-center justify-center min-h-[200px]">
              <div ref={barcodeRef} className="p-4 bg-white">
                {isBarcodeValid ? (
                  <Barcode 
                    key={`${barcodeFormat}-${barcodeValue}`}
                    value={barcodeValue} 
                    format={barcodeFormat} 
                    width={1.5} 
                    height={80} 
                    font="Vazirmatn" 
                  />
                ) : (
                  <div className="text-slate-300 flex flex-col items-center gap-2">
                    <BarcodeIcon className="w-12 h-12 opacity-20" />
                    <p className="text-xs font-bold">منتظر ورود کد معتبر...</p>
                  </div>
                )}
              </div>
            </Card>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 font-vazirmatn py-12 px-6 print:bg-white print:p-0">
      <div id="pdf-content" className="max-w-4xl mx-auto">
        <Button variant="ghost" onClick={() => setView('home')} icon={ArrowRight} className="mb-8 print:hidden">بازگشت</Button>

        <header className="mb-12 flex flex-col md:flex-row md:items-end justify-between gap-6">
          <div>
            <h1 className="text-3xl font-black text-slate-900 mb-2">راس‌گیر چک</h1>
            <p className="text-slate-500">محاسبه دقیق میانگین وزنی تاریخ چک‌ها</p>
          </div>
          <div className="flex flex-wrap gap-2 print:hidden">
            <Button onClick={() => setCheques([...cheques, { id: Date.now().toString(), amount: '', date: '' }])} icon={Plus}>افزودن</Button>
            <Button variant="secondary" onClick={() => {
              setBaseDate('۱۴۰۳/۰۱/۰۱');
              setCheques([
                { id: 's1', amount: '۱۰۰۰۰۰۰', date: '۱۴۰۳/۰۲/۰۱' },
                { id: 's2', amount: '۲۰۰۰۰۰۰', date: '۱۴۰۳/۰۳/۰۱' }
              ]);
            }} icon={RefreshCw}>نمونه داده</Button>
            <Button variant="secondary" onClick={() => fileInputRef.current?.click()} icon={FileSpreadsheet}>اکسل</Button>
            <Button variant="secondary" onClick={() => imageInputRef.current?.click()} disabled={isLoadingOCR} icon={Camera}>
              {isLoadingOCR ? 'در حال پردازش...' : 'اسکن عکس'}
            </Button>
            <Button variant="danger" onClick={() => setCheques([{ id: '1', amount: '', date: '' }])} icon={Trash}>پاکسازی</Button>
            <Button variant="secondary" onClick={forceUpdate} icon={RefreshCw}>بروزرسانی</Button>
            {results && <Button variant="secondary" onClick={downloadPDF} icon={Printer}>PDF</Button>}
          </div>
          <input type="file" ref={fileInputRef} onChange={handleExcelUpload} className="hidden" />
          <input type="file" ref={imageInputRef} onChange={handleImageUpload} className="hidden" />
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
          <div className="lg:col-span-2 space-y-6">
            <Card className="p-0 overflow-hidden">
              <table className="w-full text-right">
                <thead className="bg-slate-50 border-b border-slate-100 text-slate-500 text-xs uppercase tracking-wider">
                  <tr>
                    <th className="p-4 font-bold">مبلغ (ریال)</th>
                    <th className="p-4 font-bold">تاریخ سررسید</th>
                    <th className="p-4 font-bold text-center">روز</th>
                    <th className="p-4 w-12 print:hidden"></th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-50">
                  {processedCheques.length === 0 ? (
                    <tr>
                      <td colSpan={4} className="p-12 text-center text-slate-400">
                        <div className="flex flex-col items-center gap-4">
                          <Calculator className="w-12 h-12 opacity-10" />
                          <p className="font-medium">هنوز چکی اضافه نشده است</p>
                          <Button onClick={() => setCheques([...cheques, { id: Date.now().toString(), amount: '', date: '' }])} icon={Plus} variant="secondary">افزودن اولین چک</Button>
                        </div>
                      </td>
                    </tr>
                  ) : processedCheques.map((c) => (
                    <tr key={c.id} className="hover:bg-slate-50/50 transition-colors">
                      <td className="p-2">
                        <input 
                          type="text" 
                          value={formatNumber(c.amount)} 
                          onChange={e => {
                            const val = p2e(e.target.value).replace(/\D/g, '');
                            setCheques(cheques.map(ch => ch.id === c.id ? { ...ch, amount: val } : ch));
                          }}
                          className="w-full px-3 py-2 bg-transparent border-none outline-none font-bold text-slate-700"
                          placeholder="0"
                        />
                      </td>
      <td className="p-2">
        <div className="relative">
          <input 
            type="text" 
            value={c.date} 
            onChange={e => setCheques(cheques.map(ch => ch.id === c.id ? { ...ch, date: formatJalaliInput(e.target.value) } : ch))}
            className={`w-full px-3 py-2 bg-transparent border-none outline-none font-medium transition-colors ${!c.isDateValid && c.date.length >= 6 ? 'text-rose-500' : 'text-slate-600'}`}
            placeholder="۱۴۰۳/۰۱/۰۱"
          />
          {c.date.length >= 6 && !c.isDateValid && (
            <div className="absolute -top-1 -right-1 w-2 h-2 bg-rose-500 rounded-full animate-pulse" title="تاریخ نامعتبر" />
          )}
        </div>
      </td>
                      <td className="p-4 text-center font-mono text-slate-400 text-sm">{c.days}</td>
                      <td className="p-2 print:hidden">
                        <button onClick={() => setCheques(cheques.filter(ch => ch.id !== c.id))} className="p-2 text-slate-300 hover:text-rose-500 transition-colors">
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  ))}
                  {processedCheques.length > 0 && (
                    <tr className="bg-slate-50/50 font-bold">
                      <td className="p-4 text-indigo-600">{formatNumber(results?.totalAmount || 0)}</td>
                      <td className="p-4 text-slate-400 text-sm">جمع کل</td>
                      <td className="p-4 text-center text-slate-400">{results?.validChequesCount || 0} چک</td>
                      <td className="p-4"></td>
                    </tr>
                  )}
                </tbody>
              </table>
            </Card>
          </div>

          <div className="space-y-6">
            <Card>
              <h3 className="text-sm font-bold text-slate-400 uppercase tracking-widest mb-4">تنظیمات</h3>
              <div className="space-y-2">
                <label className="text-xs font-bold text-slate-500">تاریخ مبدا محاسبه</label>
                <input 
                  type="text" 
                  value={baseDate} 
                  onChange={e => setBaseDate(formatJalaliInput(e.target.value))}
                  className={`w-full px-4 py-3 bg-slate-50 border rounded-xl outline-none focus:ring-2 transition-all font-bold ${!isBaseValid ? 'border-rose-300 ring-rose-500/10' : 'border-slate-100 focus:border-indigo-500 ring-indigo-500/10'}`}
                />
                {!isBaseValid && <p className="text-[10px] text-rose-500 font-bold mt-1">تاریخ مبدا نامعتبر است (مثال: ۱۴۰۳/۰۱/۰۱)</p>}
              </div>
            </Card>

            {results ? (
              <Card className="bg-indigo-600 text-white border-none shadow-lg shadow-indigo-200 sticky top-6">
                  <div className="flex justify-between items-start mb-6">
                    <h3 className="text-white/60 text-xs font-bold uppercase tracking-widest">نتیجه نهایی</h3>
                    <div className="flex gap-1">
                      {navigator.share && (
                        <button 
                          onClick={() => navigator.share({
                            title: 'گزارش راس‌گیری چک',
                            text: `تاریخ راس: ${results.rasDate}\nمیانگین: ${results.averageDays} روز\nجمع کل: ${formatNumber(results.totalAmount)}`
                          })}
                          className="p-2 hover:bg-white/10 rounded-lg transition-colors"
                        >
                          <Zap className="w-4 h-4" />
                        </button>
                      )}
                      <button 
                        onClick={() => copyToClipboard(`تاریخ راس: ${results.rasDate}\nمیانگین: ${results.averageDays} روز\nجمع کل: ${formatNumber(results.totalAmount)}`)}
                        className="p-2 hover:bg-white/10 rounded-lg transition-colors"
                        title="کپی متن گزارش"
                      >
                        <Copy className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                <div className="space-y-6">
                  <div>
                    <div className="text-white/60 text-xs mb-1">تاریخ راس</div>
                    <div className="text-4xl font-black">{results.rasDate}</div>
                  </div>
                  <div className="grid grid-cols-2 gap-4 pt-6 border-t border-white/10">
                    <div>
                      <div className="text-white/60 text-xs mb-1">میانگین روز</div>
                      <div className="text-xl font-bold">{results.averageDays} روز</div>
                    </div>
                    <div>
                      <div className="text-white/60 text-xs mb-1">تعداد چک</div>
                      <div className="text-xl font-bold">{results.validChequesCount} فقره</div>
                    </div>
                    <div className="col-span-2 pt-2">
                      <div className="text-white/60 text-xs mb-1">جمع کل مبالغ</div>
                      <div className="text-xl font-bold">{formatNumber(results.totalAmount)} ریال</div>
                    </div>
                  </div>
                </div>
              </Card>
            ) : (
              <Card className="bg-slate-100 border-dashed border-2 border-slate-200 flex flex-col items-center justify-center p-12 text-center text-slate-400">
                <Info className="w-8 h-8 mb-4 opacity-20" />
                <p className="text-sm font-bold">برای مشاهده نتیجه، حداقل یک چک با مبلغ و تاریخ معتبر وارد کنید.</p>
              </Card>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
